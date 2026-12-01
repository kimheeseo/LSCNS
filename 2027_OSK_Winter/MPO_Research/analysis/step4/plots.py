"""Generate the Stage 4 scientific figures as SVG, PDF, and 320 dpi PNG."""

import argparse
import csv
import json
from collections import defaultdict
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np

from analyze import CONDITIONS
from theory import evaluate

ROOT = Path(__file__).resolve().parents[2]
LABELS = {
    "A_F02": "A · T1", "B_F02": "B · T1", "B_F04": "B · West tray", "C_DIRECT": "C · S1L1",
}
COLORS = dict(zip(CONDITIONS, ("#226d97", "#317956", "#aa4b39", "#744c91")))
MILESTONES = ["F" + str(i).zfill(2) for i in range(1, 11)]
FIGSIZE = (8.0, 4.1)
plt.rcParams.update({"font.size": 10, "axes.spines.top": False, "axes.spines.right": False,
                     "svg.fonttype": "none", "pdf.fonttype": 42, "axes.titleweight": "bold",
                     "legend.frameon": False})


def read(directory, name):
    with (directory / f"{name}.csv").open(encoding="utf-8", newline="") as stream:
        return list(csv.DictReader(stream))


def to_number(value):
    return float(value) if value not in ("", None) else np.nan


def save(fig, directory, name, foot):
    fig.text(0.015, 0.025, foot, size=8, color="#37474f")
    fig.tight_layout(rect=(0.01, 0.07, 0.99, 0.99))
    for suffix in ("svg", "pdf", "png"):
        extra = {"dpi": 320, "pil_kwargs": {"optimize": True}} if suffix == "png" else {}
        fig.savefig(directory / f"{name}.{suffix}", **extra)
    plt.close(fig)


def grid(ax, axis="y"):
    ax.grid(axis=axis, color="#c5d4dc", alpha=0.65, linewidth=0.6)
    ax.set_axisbelow(True)


def series_charts(directory, timeline, counts, trials):
    fields = [
        ("udp_echo_goodput_Mbps", "UDP echo goodput (Mb/s)", "01-time-throughput"),
        ("probe_nonresponse_pct", "UDP echo nonresponse (%)", "02-time-packet-loss"),
        ("rtt_mean_ms", "Timely echo RTT (ms)", "03-time-rtt"),
        ("unsuspended_links", "API-acknowledged unsuspended uplinks", "04-time-active-links"),
    ]
    for field, ylabel, name in fields:
        fig, ax = plt.subplots(figsize=FIGSIZE)
        for key in CONDITIONS:
            samples = sorted((x for x in timeline if x["condition"] == key), key=lambda x: float(x["time_s"]))
            if not samples:
                continue
            ax.plot([float(row["time_s"]) for row in samples], [to_number(row[field]) for row in samples],
                    color=COLORS[key], marker="o", linewidth=1.65, markersize=3,
                    label=f"{LABELS[key]} · n={counts[key]}")
        ax.axvline(0, color="#59656b", linestyle="--", linewidth=0.8)
        restoration = [float(r["restore_ack_s"]) - float(r["apply_ack_s"]) for r in trials]
        ax.axvline(np.median(restoration), color="#59656b", linestyle=":", linewidth=0.9)
        ax.set(xlabel="Time from final fault API acknowledgment (s)", ylabel=ylabel)
        grid(ax)
        ax.legend(loc="best", ncols=2, fontsize=8)
        save(fig, directory, name, "GNS3 / FRR QEMU · six 10 Hz echo flows · 0.5 s bins · dotted line: median restore acknowledgment.")


def convergence(directory, trials):
    fig, ax = plt.subplots(figsize=FIGSIZE)
    labels = set()
    for offset, metric, description, color in (
        (-0.14, "bgp_failure_observed_s", "Fault state", "#216889"),
        (0.14, "bgp_restore_observed_s", "Restored state", "#a65737"),
    ):
        for i, condition in enumerate(CONDITIONS):
            rows = [r for r in trials if r["condition"] == condition]
            values = [float(r[metric]) for r in rows if r[metric]]
            if not values:
                continue
            x = np.full(len(values), i + offset)
            ax.scatter(x, values, color=color, alpha=0.48, s=19,
                       label=description if description not in labels else None)
            labels.add(description)
            ax.scatter(i + offset, np.median(values), color=color, marker="_", s=170, linewidth=2)
            ax.annotate(f"{len(values)}/{len(rows)}", (i + offset, max(values)), xytext=(0, 5),
                        textcoords="offset points", ha="center", fontsize=7, color=color)
    ax.set_xticks(range(len(CONDITIONS)), [LABELS[c] for c in CONDITIONS])
    ax.set_ylabel("First matching BGP snapshot (s)")
    ax.set_xlabel("Live failure condition")
    ax.margins(y=0.15)
    grid(ax)
    ax.legend(fontsize=8)
    save(fig, directory, "05-failure-convergence", "Live snapshots · labeled n = observed / completed · missing restoration observations are right-censored.")


def scenario_charts(directory, analytical):
    for key, ylabel, name, factor in (
        ("network_connectivity_ratio", "Reachable server pairs (%)", "06-failure-connectivity", 100),
        ("remaining_uplink_Gbps", "Nominal residual uplinks (Tb/s)", "07-failure-capacity", 0.001),
    ):
        fig, ax = plt.subplots(figsize=FIGSIZE)
        for offset, case, color in zip((-0.24, 0, 0.24), "ABC", list(COLORS.values())[:2] + [COLORS["C_DIRECT"]]):
            for i, scenario in enumerate(MILESTONES):
                population = [float(row[key]) * factor for row in analytical
                              if row["case"] == case and row["scenario"] == scenario]
                if not population:
                    continue
                mean = np.mean(population)
                ax.bar(i + offset, mean, 0.22, color=color, alpha=0.82)
                ax.errorbar(i + offset, mean, yerr=[[max(0, mean - min(population))], [max(0, max(population) - mean)]],
                            color=color, capsize=2, linewidth=0.85)
            ax.bar([], [], color=color, label=f"Case {case}")
        ax.set_xticks(range(len(MILESTONES)), MILESTONES)
        ax.set(xlabel="Failure scenario family", ylabel=ylabel)
        grid(ax)
        ax.legend(ncols=3, fontsize=8)
        save(fig, directory, name, "Analytical enumeration · bar: mean · whiskers: min–max by family · empty: not applicable.")


def leaf_capacity(directory, trials):
    fig, ax = plt.subplots(figsize=FIGSIZE)
    positions = np.arange(4)
    ax.bar(positions - 0.32, [800] * len(positions), 0.15, color="#a6b7c2", label="Baseline")
    for i, condition in enumerate(CONDITIONS):
        example = next(row for row in trials if row["condition"] == condition)
        row = evaluate(example["links_disabled"].split("|"))
        ax.bar(positions - 0.16 + i * 0.16, [row[f"leaf_{j}_uplink_Gbps"] for j in range(1, 5)],
               0.15, color=COLORS[condition], label=LABELS[condition])
    ax.set_xticks(positions, [f"Leaf {i}" for i in range(1, 5)])
    ax.set_ylabel("Nominal residual uplink capacity (Gb/s)")
    grid(ax)
    ax.legend(fontsize=8, ncols=5)
    save(fig, directory, "08-leaf-capacity", "Analytical · directional 400 Gb/s per surviving Leaf-to-Spine uplink.")


def survive(directory, rows):
    fig, ax = plt.subplots(figsize=FIGSIZE)
    x = [int(r["failed_links"]) for r in rows]
    for field, label, color in (
        ("probability_all_pairs", "All server pairs reachable", "#216889"),
        ("mean_connectivity_ratio", "Mean reachable pair ratio", "#267856"),
        ("worst_connectivity_ratio", "Worst reachable pair ratio", "#ae5143"),
        ("mean_surviving_host_ratio", "Mean host survivability", "#73539a"),
    ):
        ax.plot(x, [100 * float(r[field]) for r in rows], "-o", markersize=3.5, label=label, color=color)
    ax.set(xlabel="Number of failed uplinks", ylabel="Conditional survivability / reachability (%)", xticks=x)
    ax.legend(fontsize=8)
    grid(ax)
    save(fig, directory, "09-link-count-survivability", "Analytical · all 256 uplink subsets by failure count · uniform weights within each count.")


def ecmp(directory, path):
    fig, ax = plt.subplots(figsize=FIGSIZE)
    one = json.loads(path.read_text())
    if one["available_path_count"] != 1 or not one["S1L1_suspended"]:
        raise ValueError("Invalid live one-path control")
    old = json.loads((ROOT / "results/step2/summary.json").read_text())["ecmp_capture_flows_by_link"]
    first = [one["S1L1_flows"], old["S1L1"]]
    second = [one["S2L1_flows"], old["S2L1"]]
    ax.bar(["1 path · B/T1 fault", "2 paths · healthy"], first, 0.48, label="Spine 1", color="#2b7293")
    ax.bar(["1 path · B/T1 fault", "2 paths · healthy"], second, 0.48, bottom=first, label="Spine 2", color="#398b69")
    for i, count in enumerate(first):
        if count:
            ax.text(i, count / 2, str(count), color="white", fontweight="bold", ha="center")
        ax.text(i, count + second[i] / 2, str(second[i]), color="white", fontweight="bold", ha="center")
    ax.set(ylabel="Distinct UDP flows (count)", xlabel="Available ECMP paths · Host 1 to Host 3", ylim=(0, 13.2))
    grid(ax)
    ax.legend(ncols=2)
    save(fig, directory, "10-ecmp-path-distribution", "Independent GNS3 PCAP samples, 12 distinct flows per case · one-path STEP 4, two-path STEP 2.")


def km_recovery(rows):
    """Right-censored Kaplan–Meier estimate of cumulative recovery."""
    records = [(float(row["service_restore_observed_s"]), True) if row["service_restore_observed_s"]
               else (float(row["restore_visibility_s"]), False) for row in rows]
    survival, risk = 1.0, len(records)
    xs, ys, censored = [0.0], [0.0], []
    for at in sorted({item[0] for item in records}):
        events = records.count((at, True))
        cutoffs = records.count((at, False))
        xs.append(at)
        survival *= 1 - events / risk
        ys.append(1 - survival)
        if cutoffs:
            censored.append((at, 1 - survival))
        risk -= events + cutoffs
    return xs, ys, censored


def recovery(directory, trials):
    fig, (left, right) = plt.subplots(1, 2, figsize=(8.8, 4.1))
    for i, condition in enumerate(CONDITIONS, 1):
        rows = [row for row in trials if row["condition"] == condition]
        observed = [float(r["service_restore_observed_s"]) for r in rows if r["service_restore_observed_s"]]
        if observed:
            left.boxplot([observed], positions=[i], widths=0.5, patch_artist=True,
                         boxprops={"facecolor": COLORS[condition], "alpha": 0.6})
        x, y, marks = km_recovery(rows)
        right.step(x, y, where="post", linewidth=1.65, color=COLORS[condition],
                   label=f"{LABELS[condition]} ({len(observed)}/{len(rows)})")
        if marks:
            right.scatter(*zip(*marks), marker="+", s=22, color=COLORS[condition])
    left.set_xticks(range(1, 5), [LABELS[c] for c in CONDITIONS], rotation=22)
    left.set(xlabel="Live failure condition", ylabel="Service recovery observation (s)", title="Observed recovery times")
    right.set(xlabel="Time from final restore acknowledgment (s)", ylabel="Cumulative recovery probability",
              title="Kaplan–Meier CDF", ylim=(-0.02, 1.05))
    right.legend(fontsize=7, loc="best")
    grid(left)
    grid(right)
    save(fig, directory, "11-recovery-box-cdf", "Recovery: 3 timely replies for each of six pairs. Boxes use observed events; + marks right censoring in the CDF.")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--results", type=Path, required=True)
    parser.add_argument("--figures", type=Path, required=True)
    parser.add_argument("--ecmp", type=Path, required=True)
    args = parser.parse_args()
    folder = args.figures
    folder.mkdir(parents=True, exist_ok=True)
    trials = read(args.results, "trials")
    analytical = read(args.results, "analytical_cases")
    counts = defaultdict(int)
    for row in trials:
        counts[row["condition"]] += 1
    series_charts(folder, read(args.results, "timeseries"), counts, trials)
    convergence(folder, trials)
    scenario_charts(folder, analytical)
    leaf_capacity(folder, trials)
    survive(folder, read(args.results, "analytical_link_subsets"))
    ecmp(folder, args.ecmp)
    recovery(folder, trials)


if __name__ == "__main__":
    main()
