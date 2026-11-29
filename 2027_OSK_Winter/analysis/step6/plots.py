"""Create paper figures directly from STEP 6 CSV output."""
import csv
from pathlib import Path
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt

ROOT = Path(__file__).resolve().parents[2]
DATA = ROOT / "results/step6"
OUT = ROOT / "figures/step6"
OUT.mkdir(parents=True, exist_ok=True)


def read(name):
    with (DATA / f"{name}.csv").open() as handle:
        return list(csv.DictReader(handle))


def save(name, xlabel, ylabel):
    plt.xlabel(xlabel)
    plt.ylabel(ylabel)
    plt.grid(alpha=0.25)
    plt.tight_layout()
    plt.savefig(OUT / f"{name}.pdf")
    plt.savefig(OUT / f"{name}.png", dpi=150)
    plt.close()


def main():
    rows = read("algorithm_comparison")
    large = [row for row in rows if row["size"] == "S07"]
    for filename, x, y, xlabel, ylabel in (
        ("01-cost-survivability", "cost", "worst_connectivity", "Assumed cost units", "Worst single-resource connectivity"),
        ("02-trunks-impact", "trunks", "max_failed_links", "Trunks", "Maximum failed uplinks"),
        ("05-srlg-connectivity", "srlgs", "worst_connectivity", "Single-resource scenarios", "Worst connectivity"),
    ):
        plt.figure(figsize=(7, 4))
        for row in large:
            plt.scatter(float(row[x]), float(row[y]), label=row["algorithm"])
        plt.legend(fontsize=7, ncol=2)
        save(filename, xlabel, ylabel)
    plt.figure(figsize=(7, 4))
    for algorithm in ("random", "greedy", "srlg", "soca", "ga", "nsga2"):
        subset = [r for r in rows if r["algorithm"] == algorithm]
        plt.plot([int(r["size"][1:]) for r in subset], [float(r["wall_s"]) for r in subset],
                 marker="o", label=algorithm)
    plt.yscale("log")
    plt.legend(fontsize=7)
    save("04-scale-time", "Size S01–S07", "Execution time (s), single run")
    density = read("optic_density")
    plt.figure(figsize=(7, 4))
    for optic in sorted({r["optic"] for r in density}):
        subset = [r for r in density if r["optic"] == optic]
        plt.plot([int(r["fibers"]) for r in subset], [float(r["worst_connectivity"]) for r in subset],
                 marker="o", label=optic)
    plt.legend()
    save("03-density-resilience", "Cable fibers", "Worst single-resource connectivity")
    plt.figure(figsize=(7, 4))
    for algorithm in ("soca", "ga", "nsga2"):
        subset = [r for r in read("iterations") if r["size"] == "S07" and r["algorithm"] == algorithm]
        plt.plot([int(r["iteration"]) for r in subset], [float(r["objective"]) for r in subset],
                 marker="o", label=algorithm)
    plt.legend()
    save("06-convergence", "Iteration", "Penalized objective")
    plt.figure(figsize=(7, 4))
    for r in read("pareto"):
        if r["size"] == "S07":
            plt.scatter(float(r["cost"]), float(r["risk"]), alpha=0.5)
    save("07-pareto", "Assumed cost units", "Mean pair-loss fraction in sampled population")
    plt.figure(figsize=(7, 4))
    subset = [r for r in rows if r["exact_gap_pct"] != ""]
    plt.bar([r["algorithm"] for r in subset], [float(r["exact_gap_pct"]) for r in subset])
    plt.xticks(rotation=30)
    save("08-optimality-gap", "S01 feasible four-trunk designs", "Gap to restricted exact optimum (%)")
    plt.figure(figsize=(7, 4))
    plt.bar([r["algorithm"] for r in large], [float(r["worst_connectivity"]) for r in large])
    plt.xticks(rotation=45, ha="right")
    save("09-algorithms", "Algorithm / S07 / 24F", "Worst single-resource connectivity")
    sensitivity = read("sensitivity_ablation")
    plt.figure(figsize=(7, 4))
    for shared in ("False", "True"):
        subset = [r for r in sensitivity if r["risk_weight"] == "0.6" and r["shared_entry"] == shared]
        plt.plot([float(r["spare_target"]) for r in subset],
                 [float(r["worst_connectivity"]) for r in subset],
                 marker="o", label=f"Shared entry = {shared}")
    plt.legend()
    save("10-ablation", "Reserved fiber-slot target", "Worst single-resource connectivity")
    plt.figure(figsize=(7, 4))
    for spare in ("0", "0.1", "0.2"):
        subset = [r for r in sensitivity if r["spare_target"] == spare and r["shared_entry"] == "False"]
        plt.plot([float(r["risk_weight"]) for r in subset], [float(r["objective"]) for r in subset],
                 marker="o", label=f"Spare target {spare}")
    plt.legend()
    save("11-sensitivity", "Risk weight", "Selected feasible objective")


if __name__ == "__main__":
    main()
