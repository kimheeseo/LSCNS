"""Repeat continuous UDP/TCP failure measurements on the Step 2 QEMU guests."""

import argparse
import gzip
import json
import math
import random
import re
import shutil
import sys
import time
import traceback
from collections import Counter
from datetime import datetime, timezone
from pathlib import Path
from uuid import uuid4

ROOT = Path(__file__).resolve().parents[2]
sys.path[:0] = [str(ROOT / "gns3/step3"), str(ROOT / "gns3/step2"), str(ROOT / "failure_models")]
from lab_runtime import API, Console, create_project, parallel, write_json
from run_faults import Run, expected_peers
from plans import resolve
from topology import HOSTS, LEAVES, SPINES
from pcap import udp_flows
from traffic import iperf_flow

ROUTERS = SPINES + LEAVES
DESIGN = {
    "A_F02": ("A", "F02", None), "B_F02": ("B", "F02", None),
    "B_F04": ("B", "F04", None), "C_DIRECT": ("C", "F01", ["S1L1"]),
}
CAMPAIGNS = [["A_F02", "B_F02"], ["B_F04", "C_DIRECT"]]
PEERS = {1: [2, 3, 4], 2: [3, 4], 3: [4]}
PRE_SEC = 1.10
PROBE_SEC = 9.25
UDP_BYTES = 1024
TICK_SEC = 0.10


def host_ip(i):
    return f"192.168.{i}.10"


def connected(consoles):
    def read(name):
        answer = consoles[name].run("VTYSH_PAGER=cat vtysh -c 'show bgp ipv4 unicast summary json'")
        start = answer.find("{")
        if start < 0:
            raise RuntimeError(f"{name} did not return BGP JSON: {answer[-240:]}")
        data, _ = json.JSONDecoder().raw_decode(answer[start:])
        return {(name, peer) for peer, v in data.get("peers", {}).items()
                if v["state"] == "Established"}
    return set().union(*parallel(ROUTERS, read).values())


def bounded_wait_peers(consoles):
    deadline = time.monotonic() + 35
    wanted = expected_peers([])
    while connected(consoles) != wanted:
        if time.monotonic() > deadline:
            raise RuntimeError("Baseline eBGP sessions did not recover")
        time.sleep(0.25)


def start_server(console):
    result = console.run("mpo-probe serve > /tmp/mpo4-server.log 2>&1 & "
                         "sleep 0.1; cat /tmp/mpo4-server.log")
    if "ready" not in result.splitlines():
        raise RuntimeError(f"Probe listener could not start: {result}")


def setup_clients(consoles, token, ns_zero, probe_sec):
    def start(source):
        console = consoles[f"Host-{source}"]
        # Bracket the guest's monotonic reading using the control host's clock.
        before = time.monotonic_ns() - ns_zero
        raw = console.run("mpo-probe now")
        after = time.monotonic_ns() - ns_zero
        clock = int(raw.splitlines()[-1])
        endpoints = " ".join(map(host_ip, PEERS[source]))
        tcp = host_ip(3) if source == 1 else "-"
        console.run(f"mpo-probe client {round(probe_sec * 1000)} {tcp} {endpoints} "
                    f"> /tmp/{token}.csv 2>&1 & true")
        return [before, clock, after]
    return parallel(PEERS, start)


def collect_clients(consoles, token, anchors):
    def read(source):
        data = consoles[f"Host-{source}"].run(f"printf '\\nMPO_RECORDS\\n'; cat /tmp/{token}.csv")
        entries = []
        for line in data.partition("MPO_RECORDS")[2].splitlines():
            line = line.rsplit("mpo# ", 1)[-1].strip()
            if re.match(r"^(start|done|send|echo|tcp),", line):
                kind, *values = line.split(",")
                entries.append([kind, *map(int, values)])
        if not entries or entries[0][0] != "start" or entries[-1][0] != "done":
            raise RuntimeError(f"Host-{source} probe output is missing its bounds: {data[:240]!r} ... {data[-240:]!r}")
        consoles[f"Host-{source}"].run(f"rm /tmp/{token}.csv")
        return {"anchor": anchors[source], "records": entries}
    return parallel(PEERS, read)


def collect_snapshots(consoles, until, trial_start, snapshots):
    while time.monotonic() < until:
        started = time.monotonic() - trial_start
        peers = connected(consoles)
        snapshots.append([round(started, 6), round(time.monotonic() - trial_start, 6),
                          sorted("|".join(p) for p in peers)])
        time.sleep(max(0.0, started + trial_start + 0.36 - time.monotonic()))


def trial(api, prefix, nodes, links, consoles, output, condition, number, hold, probe_sec):
    case, scenario, targets = DESIGN[condition]
    plan = resolve(case, scenario, targets)
    token = f"mpo4_{condition}_{number}_{uuid4().hex[:6]}"
    bounded_wait_peers(consoles)
    selected = Run(api, prefix, nodes, links, consoles, output, plan, True)
    selected.file = output / "actions.jsonl"
    selected.log("trial", token=token, condition=condition, repetition=number, plan=plan)
    started_utc = datetime.now(timezone.utc).isoformat()
    zero_ns = time.monotonic_ns()
    zero = zero_ns / 1e9
    anchors = setup_clients(consoles, token, zero_ns, probe_sec)
    time.sleep(PRE_SEC)
    bgp = []
    apply_start = time.monotonic() - zero
    try:
        selected.apply()
        applied = time.monotonic() - zero
        collect_snapshots(consoles, zero + applied + hold, zero, bgp)
    finally:
        restore_start = time.monotonic() - zero
        selected.restore()
        restored = time.monotonic() - zero
    collect_snapshots(consoles, zero + probe_sec - 0.12, zero, bgp)
    # Each client's duration starts after its own guest-side launch.
    time.sleep(max(0.0, max(a[2] / 1e9 for a in anchors.values()) + probe_sec + 0.8
                   - (time.monotonic() - zero)))
    raw = collect_clients(consoles, token, anchors)
    return {"condition": condition, "case": case, "scenario": scenario, "token": token,
            "repetition": number, "links": plan["fabric_links"], "flow_targets": PEERS,
            "udp_payload_bytes": UDP_BYTES, "probe_interval_s": TICK_SEC, "hold_s": hold, "probe_duration_s": probe_sec,
            "started_utc": started_utc, "action_clock_offset_s": selected.zero - zero,
            "apply_start_s": apply_start, "apply_ack_s": applied, "restore_start_s": restore_start,
            "restore_ack_s": restored, "bgp": bgp, "hosts": raw}


def remaining_path_capture(api, prefix, nodes, links, consoles, output):
    """Observe known 12-stream traffic on the surviving uplink of B/F02."""
    directory = output / "remaining-path"
    directory.mkdir()
    plan = resolve("B", "F02")
    selected = Run(api, prefix, nodes, links, consoles, directory, plan, True)
    capture_url = f"{prefix}/links/{links['S2L1']}"
    bounded_wait_peers(consoles)
    try:
        selected.apply()
        deadline = time.monotonic() + 7
        wanted = expected_peers(plan["fabric_links"])
        while connected(consoles) != wanted:
            if time.monotonic() > deadline:
                raise RuntimeError("Expected single-spine reachability did not settle")
            time.sleep(0.25)
        response = api.call("POST", f"{capture_url}/start_capture", {"capture_file_name": "step4-S2L1.pcap"})
        try:
            result = iperf_flow(consoles, [(1, 3, 5201)], directory, duration=2, pace="16K",
                                streams=12, packet_size=512)
        finally:
            api.call("POST", f"{capture_url}/stop_capture")
        path = directory / "S2L1.pcap"
        shutil.copyfile(response["capture_file_path"], path)
        flows = udp_flows(path, host_ip(1), host_ip(3), 5201)
        expected = {item["local_port"] for item in result[5201]["start"]["connected"]}
        if set(flows) != expected or len(flows) != 12:
            raise RuntimeError("Single-uplink PCAP and iperf3 stream sets differ")
        write_json(directory / "paths.json", {
            "available_path_count": 1, "S1L1_flows": 0, "S2L1_flows": len(flows), "S2L1_udp_frames": flows,
            "S1L1_suspended": api.call("GET", f"{prefix}/links/{links['S1L1']}")["suspend"],
        })
        print("ECMP one-path control: 12/12 streams on S2L1", flush=True)
    finally:
        selected.restore()


def cohort(api, prefix, nodes, links, args, conditions, index):
    output = args.output / f"cohort-{index}"
    consoles = {}
    try:
        api.call("POST", f"{prefix}/nodes/start")
        consoles = parallel(nodes, lambda name: Console(nodes[name]).open())
        bounded_wait_peers(consoles)
        parallel(HOSTS, lambda name: start_server(consoles[name]))
        rng = random.Random(args.seed + index)
        counts = Counter()
        quotas = {key: getattr(args, "condition_counts", {}).get(key, args.repeats) for key in conditions}
        for offset in range(max(quotas.values())):
            repetition = args.start_number + offset
            order = [key for key in conditions if offset < quotas[key]]
            rng.shuffle(order)
            for condition in order:
                try:
                    result = trial(api, prefix, nodes, links, consoles, output, condition, repetition, args.hold, args.probe_seconds)
                    with gzip.open(output / f"{condition}.jsonl.gz", mode="at", encoding="utf-8") as stream:
                        stream.write(json.dumps(result, separators=(",", ":")) + "\n")
                    counts[condition] += 1
                    print(f"{condition} {counts[condition]}/{quotas[condition]}", flush=True)
                except Exception as error:
                    with (output / "failed.jsonl").open("a", encoding="utf-8") as stream:
                        stream.write(json.dumps({"condition": condition, "repetition": repetition,
                                                 "error": str(error), "traceback": traceback.format_exc()}) + "\n")
                    print(f"{condition} #{repetition} ERROR {error}", flush=True)
                    time.sleep(args.probe_seconds + 1.0)
        if args.path_control and "B_F02" in conditions:
            remaining_path_capture(api, prefix, nodes, links, consoles, output)
        return dict(counts)
    finally:
        for console in consoles.values():
            console.close()
        api.call("POST", f"{prefix}/nodes/stop")


def run(args):
    args.output.mkdir(parents=True, exist_ok=False)
    if args.conditions:
        groups = [list(args.conditions[index::args.workers]) for index in range(args.workers)]
        groups = [group for group in groups if group]
    else:
        groups = CAMPAIGNS if args.workers == 2 else [list(DESIGN)]
    write_json(args.output / "experiment.json", {
        "repeats": args.repeats, "seed": args.seed, "hold_s": args.hold, "workers": args.workers,
        "conditions": {name: DESIGN[name] for group in groups for name in group},
        "probe_duration_s": args.probe_seconds, "before_fault_s": PRE_SEC, "start_number": args.start_number,
        "condition_counts": getattr(args, "condition_counts", {}),
    })
    setups = {}
    for index, group in enumerate(groups, 1):
        directory = args.output / f"cohort-{index}"
        directory.mkdir()
        api = API(args.server)
        prefix, nodes, links = create_project(api, f"STEP4-{index}-{uuid4().hex[:8]}",
                                             args.images.resolve(), args.qemu.resolve(), directory)
        setups[index] = (api, prefix, nodes, links, args, group, index)
    received = parallel(setups, lambda index: cohort(*setups[index]))
    write_json(args.output / "capture_counts.json", received)
    counts = {key: value for group in received.values() for key, value in group.items()}
    if any(counts.get(key) != getattr(args, "condition_counts", {}).get(key, args.repeats)
           for group in groups for key in group):
        raise RuntimeError(f"One or more trials failed: completed {counts}")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--server", default="http://127.0.0.1:13080")
    parser.add_argument("--images", type=Path, required=True)
    parser.add_argument("--qemu", type=Path, required=True)
    parser.add_argument("--output", type=Path, required=True)
    parser.add_argument("--repeats", type=int, default=30)
    parser.add_argument("--workers", type=int, choices=(1, 2), default=2)
    parser.add_argument("--seed", type=int, default=20261129)
    parser.add_argument("--hold", type=float, default=3.75)
    parser.add_argument("--conditions", nargs="+", choices=DESIGN)
    parser.add_argument("--probe-seconds", type=float, default=PROBE_SEC)
    parser.add_argument("--start-number", type=int, default=1)
    parser.add_argument("--path-control", action="store_true", help="Also capture 12 streams on a single surviving path")
    args = parser.parse_args()
    if (args.repeats < 1 or args.start_number < 1 or not math.isfinite(args.hold)
            or not 3.5 <= args.hold <= 4.2 or not 9.0 <= args.probe_seconds <= 60):
        parser.error("Use repeats and start number >= 1, hold within 3.5–4.2 s, and observation within 9–60 s")
    if args.conditions and len(set(args.conditions)) != len(args.conditions):
        parser.error("Conditions must be distinct")
    run(args)


if __name__ == "__main__":
    main()
