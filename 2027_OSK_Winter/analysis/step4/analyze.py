"""Analyze repeated GNS3 probe logs and export analytical and measured data."""

import argparse
import csv
import gzip
import json
import math
from collections import defaultdict
from pathlib import Path

import numpy as np
from scipy.io import savemat
from scipy.stats import t

from theory import FABRIC, all_cases, evaluate, risk_sensitivity, survivability_by_count

BIN_S = 0.5
ECHO_DEADLINE_S = 0.25
REQUIRED_ECHOES = 3
CONDITIONS = ("A_F02", "B_F02", "B_F04", "C_DIRECT")
PHASES = ("pre", "fault_transition", "fault_steady", "restore_transition", "post")
PHASE_FIELDS = ("udp_echo_goodput_Mbps", "probe_nonresponse_pct", "rtt_mean_ms",
                "arrival_spacing_jitter_ms", "tcp_retrans_pct")


def write_csv(path, rows):
    if not rows:
        raise ValueError(f"No rows for {path}")
    with path.open("w", newline="", encoding="utf-8") as stream:
        writer = csv.DictWriter(stream, fieldnames=list(rows[0]))
        writer.writeheader()
        writer.writerows(rows)


def read_campaign(raw):
    actions = {}
    qc_file = raw / "qc_exclusions.json"
    excluded = json.loads(qc_file.read_text())["exclusions"] if qc_file.exists() else {}
    for logfile in raw.glob("**/cohort-*/actions.jsonl"):
        for line in logfile.read_text(encoding="utf-8").splitlines():
            entry = json.loads(line)
            if entry["event"] == "trial":
                current = actions.setdefault(entry["token"], [])
            elif entry["event"] in ("inject_ack", "restore_ack"):
                current.append(entry)
    for path in sorted(raw.glob("**/cohort-*/*.jsonl.gz")):
        with gzip.open(path, "rt", encoding="utf-8") as stream:
            for line in stream:
                trial = json.loads(line)
                if trial["token"] in excluded:
                    continue
                trial["actions"] = actions[trial["token"]]
                yield trial


def decode(trial):
    send, echo = {}, {}
    tcp, firsts, lasts, clock_error = [], [], [], []
    for source, host in trial["hosts"].items():
        before, clock, after = host["anchor"]
        offset = (before + after) / 2 - clock
        clock_error.append((after - before) / 2e6)

        def align(ns):
            return (ns + offset) / 1e9

        for kind, *data in host["records"]:
            if kind == "start":
                firsts.append(align(data[0]))
            elif kind == "done":
                lasts.append(align(data[0]))
            elif kind == "send":
                index, seq, ns, size = data
                target = trial["flow_targets"][source][index]
                send[(int(source), target, seq)] = (align(ns), ns, size)
            elif kind == "echo":
                index, seq, ns, rx_ns = data
                target = trial["flow_targets"][source][index]
                echo.setdefault((int(source), target, seq), (align(ns), ns, rx_ns))
            elif kind == "tcp":
                ns, retrans, segments, state = data
                tcp.append((align(ns), retrans, segments, state))

    rows = []
    for (src, dst, seq), (sent, sent_ns, size) in sorted(send.items()):
        reply = echo.get((src, dst, seq))
        rtt = (reply[1] - sent_ns) / 1e9 if reply else None
        timely = rtt is not None and 0 <= rtt <= ECHO_DEADLINE_S
        rows.append({"pair": (src, dst), "seq": seq, "sent": sent, "sent_ns": sent_ns,
                     "send_ok": size == trial["udp_payload_bytes"], "reply": reply[0] if reply else None,
                     "peer_ns": reply[2] if reply else None, "rtt_ms": rtt * 1000 if timely else None,
                     "timely": timely})
    return rows, sorted(tcp), max(firsts), min(lasts), max(clock_error)


def tcp_delta(tcp, start, end):
    sample = [row for row in tcp if start <= row[0] < end]
    if len(sample) < 2:
        return None, None, None
    retrans = sample[-1][1] - sample[0][1]
    segments = sample[-1][2] - sample[0][2]
    return retrans, segments, 100 * retrans / segments if segments > 0 else None


def window(probes, tcp, start, end, payload):
    incoming = [row for row in probes if row["reply"] is not None and start <= row["reply"] < end]
    scheduled = [row for row in probes if start <= row["sent"] < end]
    rtts = [row["rtt_ms"] for row in scheduled if row["timely"]]
    variance, previous = [], {}
    for row in scheduled:
        if not row["timely"]:
            previous.pop(row["pair"], None)
            continue
        last = previous.get(row["pair"])
        if last and row["seq"] == last["seq"] + 1:
            variance.append(abs((row["peer_ns"] - last["peer_ns"]) -
                                (row["sent_ns"] - last["sent_ns"])) / 1e6)
        previous[row["pair"]] = row
    retrans, segments, rate = tcp_delta(tcp, start, end)
    return {
        "attempts": len(scheduled), "local_send_errors": sum(not row["send_ok"] for row in scheduled),
        "timely_echoes": len(rtts), "all_echo_arrivals": len(incoming),
        "udp_echo_goodput_Mbps": len(incoming) * payload * 8 / 1e6 / (end - start) if end > start else None,
        "probe_nonresponse_pct": 100 * (1 - len(rtts) / len(scheduled)) if scheduled else None,
        "rtt_mean_ms": float(np.mean(rtts)) if rtts else None,
        "arrival_spacing_jitter_ms": float(np.mean(variance)) if variance else None,
        "tcp_retrans_segments": retrans, "tcp_data_segments_out": segments, "tcp_retrans_pct": rate,
    }


def convergence(bgp, expected, start, end):
    for lo, hi, peers in bgp:
        if lo >= start and hi < end and set(peers) == expected:
            return hi - start
    return None


def restoration(probes, restored, end, pairs):
    confirmed, previous, counts = {}, {}, defaultdict(int)
    for row in probes:
        if row["sent"] < restored or row["sent"] >= end:
            continue
        pair = row["pair"]
        if pair in confirmed:
            continue
        if not row["timely"] or row["reply"] > end:
            counts[pair] = 0
        elif previous.get(pair) == row["seq"] - 1:
            counts[pair] += 1
        else:
            counts[pair] = 1
        previous[pair] = row["seq"]
        if counts[pair] >= REQUIRED_ECHOES:
            confirmed[pair] = row["reply"]
    return max(confirmed.values()) - restored if set(confirmed) == pairs else None


def expected_bgp(disabled):
    peers = set()
    for link, (spine, _, leaf, _, cidr) in FABRIC.items():
        if link not in disabled:
            prefix = cidr.removesuffix("0/30")
            peers.update((f"{spine}|{prefix}2", f"{leaf}|{prefix}1"))
    return peers


def active_links(trial, at):
    return len(FABRIC) + sum(
        (-1 if event["event"] == "inject_ack" else 1) for event in trial["actions"]
        if event["kind"] == "link" and event["elapsed_s"] + trial["action_clock_offset_s"] <= at
    )


def process(trial):
    probes, tcp, start, end, clock_error = decode(trial)
    requested, applied = trial["apply_start_s"], trial["apply_ack_s"]
    restore_start, restored = trial["restore_start_s"], trial["restore_ack_s"]
    safe_end = end - ECHO_DEADLINE_S
    healthy = expected_bgp([])
    fault = expected_bgp(trial["links"])
    assert start < requested < applied < restore_start < restored < safe_end
    bounds = {
        "pre": (start + 0.12, requested - 0.05),
        "fault_transition": (requested, min(applied + 1.5, restore_start - 1.0)),
        "fault_steady": (restore_start - 1.0, restore_start - ECHO_DEADLINE_S),
        "restore_transition": (restore_start, min(restored + 1.5, safe_end - 0.7)),
        "post": (safe_end - 0.7, safe_end),
    }
    identity = {"condition": trial["condition"], "case": trial["case"], "trial": trial["repetition"]}
    phase_rows = [{"result_type": "emulated", **identity, "phase": phase, "start_s": left, "end_s": right,
                   **window(probes, tcp, left, right, trial["udp_payload_bytes"])}
                  for phase, (left, right) in bounds.items()]
    left, right = bounds["fault_steady"]
    available = {row["pair"] for row in probes if left <= row["sent"] < right and row["timely"]}
    pairs = {(int(src), dst) for src, targets in trial["flow_targets"].items() for dst in targets}
    control = {
        "result_type": "emulated", **identity, "connected_pairs_steady": len(available),
        "steady_connectivity_ratio": len(available) / len(pairs),
        "bgp_failure_observed_s": convergence(trial["bgp"], fault, applied, restore_start),
        "bgp_restore_observed_s": convergence(trial["bgp"], healthy, restored, safe_end),
        "service_restore_observed_s": restoration(probes, restored, safe_end, pairs),
        "restore_visibility_s": safe_end - restored,
        "bgp_restore_visibility_s": max((hi - restored for lo, hi, _ in trial["bgp"]
                                         if lo >= restored and hi <= safe_end), default=0.0),
        "max_clock_bracket_half_ms": clock_error,
        "fault_hold_observed_s": restore_start - applied, "apply_ack_s": applied,
        "restore_ack_s": restored, "links_disabled": "|".join(trial["links"]),
    }
    buckets = []
    for step in range(-2, 16):
        left = applied + step * BIN_S
        right = left + BIN_S
        if left >= start and right <= safe_end:
            buckets.append({"time_s": (step + 0.5) * BIN_S,
                            "unsuspended_links": active_links(trial, (left + right) / 2),
                            **window(probes, tcp, left, right, trial["udp_payload_bytes"])})
    return control, phase_rows, buckets


def sample_stats(values):
    xs = [float(value) for value in values if value is not None and math.isfinite(value)]
    n = len(xs)
    if not n:
        return {"n": 0, "mean": None, "sd": None, "ci95_low": None, "ci95_high": None,
                "p95": None, "p99": None}
    mean = float(np.mean(xs))
    sd = float(np.std(xs, ddof=1)) if n > 1 else None
    error = float(t.ppf(0.975, n - 1) * sd / np.sqrt(n)) if sd is not None else None
    return {"n": n, "mean": mean, "sd": sd, "ci95_low": mean - error if error is not None else None,
            "ci95_high": mean + error if error is not None else None,
            "p95": float(np.percentile(xs, 95)), "p99": float(np.percentile(xs, 99))}


def group_stats(control, phases):
    result = []
    for condition in CONDITIONS:
        groups = {"event": [row for row in control if row["condition"] == condition]}
        groups |= {phase: [row for row in phases if row["condition"] == condition and row["phase"] == phase]
                   for phase in PHASES}
        for phase, selected in groups.items():
            fields = ("steady_connectivity_ratio", "bgp_failure_observed_s", "bgp_restore_observed_s",
                      "service_restore_observed_s") if phase == "event" else PHASE_FIELDS
            for field in fields:
                result.append({"condition": condition, "phase": phase, "metric": field,
                               "attempted_trials": len(selected), **sample_stats([x[field] for x in selected])})
    return result


def aggregate_time(time_rows):
    result = []
    for (condition, at), rows in sorted(time_rows.items()):
        data = {"condition": condition, "time_s": at, "trial_count": len(rows)}
        for field in ("unsuspended_links",) + PHASE_FIELDS[:-1]:
            values = [row[field] for row in rows if row[field] is not None]
            data[field] = float(np.mean(values)) if values else None
            data[field + "_n"] = len(values)
        result.append(data)
    return result


def comparison(control):
    rows = []
    for condition in CONDITIONS:
        selected = [row for row in control if row["condition"] == condition]
        if not selected:
            continue
        signatures = {row["links_disabled"] for row in selected}
        if len(signatures) != 1:
            raise ValueError(f"{condition} changed fail sets")
        signature = signatures.pop()
        model = evaluate(signature.split("|") if signature else [])
        observed = [row["connected_pairs_steady"] for row in selected]
        rows.append({"condition": condition, "trials": len(selected),
                     "analytical_pairs": model["direct_two_hop_pairs"], "observed_mean_pairs": float(np.mean(observed)),
                     "observed_min_pairs": min(observed), "observed_max_pairs": max(observed),
                     "capacity_Gbps": model["remaining_uplink_Gbps"],
                     "min_leaf_capacity_Gbps": model["min_leaf_uplink_Gbps"],
                     "isolated_leaves": model["isolated_leaves"],
                     "matched_trials": sum(pairs == model["direct_two_hop_pairs"] for pairs in observed)})
    return rows


def export(raw, output, extended=None):
    output.mkdir(parents=True, exist_ok=True)
    control, phases = [], []
    timeline = defaultdict(list)
    signatures = set()
    for trial in read_campaign(raw):
        key = trial["condition"], trial["repetition"]
        if key in signatures:
            raise ValueError(f"Duplicate trial: {key}")
        signatures.add(key)
        row, phase_values, buckets = process(trial)
        control.append(row)
        phases.extend(phase_values)
        for bucket in buckets:
            timeline[(row["condition"], bucket["time_s"])].append(bucket)
    datasets = [
        ("trials", control), ("phase_metrics", phases), ("statistics", group_stats(control, phases)),
        ("timeseries", aggregate_time(timeline)), ("comparison", comparison(control)),
        ("analytical_cases", all_cases()), ("analytical_link_subsets", survivability_by_count()),
        ("analytical_risk_sensitivity", risk_sensitivity()),
    ]
    if extended is not None:
        extended_trials = [process(trial)[0] for trial in read_campaign(extended)]
        event_fields = ("bgp_restore_observed_s", "service_restore_observed_s")
        extended_stats = []
        for key in sorted({row["condition"] for row in extended_trials}):
            group = [row for row in extended_trials if row["condition"] == key]
            for field in event_fields:
                extended_stats.append({"condition": key, "metric": field, "attempted_trials": len(group),
                                       **sample_stats([row[field] for row in group])})
        datasets += [("extended_recovery_trials", extended_trials), ("extended_recovery_statistics", extended_stats)]
    matlab = {}
    for name, rows in datasets:
        write_csv(output / f"{name}.csv", rows)
        matlab[name] = {}
        for key in rows[0]:
            vals = [row[key] for row in rows]
            if any(isinstance(val, str) for val in vals):
                matlab[name][key] = np.array(["" if val is None else str(val) for val in vals], dtype=object)
            else:
                matlab[name][key] = np.array([np.nan if val is None else val for val in vals], dtype=float)
    savemat(output / "step4_measurements.mat", matlab, long_field_names=True, do_compression=True, oned_as="column")
    return datasets


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--raw", type=Path, required=True)
    parser.add_argument("--output", type=Path, required=True)
    parser.add_argument("--extended", type=Path, help="Optional separately analyzed longer recovery cohort")
    args = parser.parse_args()
    for name, data in export(args.raw, args.output, args.extended):
        print(f"{name}: {len(data)} rows")


if __name__ == "__main__":
    main()
