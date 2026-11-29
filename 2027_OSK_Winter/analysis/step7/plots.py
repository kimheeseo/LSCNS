"""Generate integrated paper figures and a portable research database."""
import csv
import gzip
import json
from pathlib import Path
import statistics

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np

ROOT=Path(__file__).resolve().parents[2]
DATA=ROOT/"results/step7"
OUT=ROOT/"figures/step7"
OUT.mkdir(parents=True,exist_ok=True)


def read(name):
    with (DATA/f"{name}.csv").open() as handle:
        return list(csv.DictReader(handle))


def save(name,x,y):
    plt.xlabel(x);plt.ylabel(y);plt.grid(alpha=.25);plt.tight_layout()
    plt.savefig(OUT/f"{name}.png",dpi=160)
    plt.savefig(OUT/f"{name}.pdf")
    plt.close()


def main():
    integrated=read("integrated_comparison")
    mc=read("monte_carlo")
    benchmark=read("opensource_benchmark")
    plt.figure(figsize=(7,4))
    for r in integrated:
        if r["size"]=="S07":
            plt.scatter(float(r["capex_krw"])/1e6,float(r["worst_single_connectivity"]))
            plt.annotate(r["case"],(float(r["capex_krw"])/1e6,float(r["worst_single_connectivity"])))
    save("01-cost-reliability","Assumed CAPEX (million KRW)","Worst single-resource connectivity")
    plt.figure(figsize=(7,4))
    for case in "ABCD":
        subset=[r for r in mc if r["size"]=="S07" and r["case"]==case]
        y=np.array([float(r["full_connectivity"]) for r in subset])
        lower=np.array([float(r["ci95_low"]) for r in subset])
        upper=np.array([float(r["ci95_high"]) for r in subset])
        x=np.arange(3)+("ABCD".index(case)-1.5)*.1
        plt.errorbar(x,y,yerr=[y-lower,upper-y],marker="o",label=case,capsize=3)
    plt.xticks(range(3),["Baseline","100× intensity","100× + common shock"])
    plt.legend()
    save("02-monte-carlo","Assumed failure regime","Full pair connectivity with Wilson 95% CI")
    plt.figure(figsize=(7,4))
    for case in "ABCD":
        subset=[r for r in read("convergence") if r["size"]=="S07" and r["case"]==case and r["scenario"]=="stress"]
        x=[int(r["samples"]) for r in subset]
        plt.plot(x,[float(r["full_connectivity"]) for r in subset],marker="o",label=case)
        plt.fill_between(x,[float(r["ci95_low"]) for r in subset],[float(r["ci95_high"]) for r in subset],alpha=.1)
    plt.legend();plt.xscale("log")
    save("03-convergence","Monte Carlo samples","Stress scenario full pair connectivity")
    plt.figure(figsize=(7,4))
    for case in "ABCD":
        subset=[r for r in read("sensitivity") if r["case"]==case and r["multiplier"]=="100"]
        plt.plot([8*float(r["repair_scale"]) for r in subset],
                 [float(r["full_connectivity"]) for r in subset],marker="o",label=case)
    plt.legend()
    save("04-repair-sensitivity","Assumed cable repair time (h), other MTTRs scaled","Full pair connectivity")
    summary_rows=[]
    methods=("SRLG","SOCA-swap","DEAP-GA","pymoo-NSGA2")
    for size in ("S01","S07"):
        for asymmetric in ("False","True"):
            for method in methods:
                subset=[r for r in benchmark if r["size"]==size and r["asymmetric"]==asymmetric and r["algorithm"]==method]
                objective=[float(r["objective"]) for r in subset]
                times=[float(r["wall_s"]) for r in subset]
                summary_rows.append(dict(size=size,asymmetric=asymmetric,algorithm=method,seeds=len(subset),
                    objective_mean=statistics.mean(objective),objective_std=statistics.stdev(objective),
                    time_median_s=statistics.median(times),time_min_s=min(times),time_max_s=max(times),
                    feasible_count=sum(r["feasible"]=="True" for r in subset),
                    length_mean_m=statistics.mean(float(r["length_m"]) for r in subset)))
    plt.figure(figsize=(8,4))
    for scenario in ("False","True"):
        subset=[r for r in summary_rows if r["size"]=="S07" and r["asymmetric"]==scenario]
        x=np.arange(4)+(-.17 if scenario=="False" else .17)
        plt.bar(x,[r["objective_mean"] for r in subset],width=.32,
                label="Symmetric" if scenario=="False" else "Asymmetric")
    plt.xticks(range(4),methods);plt.legend()
    save("05-opensource-objective","Same seeded corridor-assignment problem","Mean objective, 5 seeds, lower is better")
    plt.figure(figsize=(8,4))
    for scenario in ("False","True"):
        subset=[r for r in summary_rows if r["size"]=="S07" and r["asymmetric"]==scenario]
        x=np.arange(4)+(-.17 if scenario=="False" else .17)
        plt.bar(x,[r["time_median_s"] for r in subset],width=.32,
                label="Symmetric" if scenario=="False" else "Asymmetric")
    plt.xticks(range(4),methods);plt.yscale("log");plt.legend()
    save("06-opensource-time","Same seeded corridor-assignment problem","Median elapsed seconds, 5 seeds")
    plt.figure(figsize=(8,4))
    subset=[r for r in summary_rows if r["size"]=="S07" and r["asymmetric"]=="True"]
    base=subset[0]["objective_mean"]
    plt.bar(methods,[100*(base-r["objective_mean"])/base for r in subset])
    save("07-objective-improvement","S07 asymmetric illustrative geometry","Objective reduction from parity SRLG (%)")
    with gzip.open(DATA/"two_trunk_failures.csv.gz","rt") as handle:
        pairs=list(csv.DictReader(handle))
    plt.figure(figsize=(7,4))
    for case in "ABCD":
        values=np.sort([float(r["pair_ratio"]) for r in pairs if r["size"]=="S07" and r["case"]==case])
        plt.plot(values,np.arange(1,len(values)+1)/len(values),label=case)
    plt.legend()
    save("08-two-trunk-cdf","Surviving pair fraction","Empirical CDF, sampled two-trunk cuts")
    plt.figure(figsize=(8,4))
    for index,label in enumerate(("Parity SRLG","SOCA pair swaps")):
        ax=plt.subplot(1,2,index+1)
        bits=[i%2 for i in range(8)] if index==0 else [0]*4+[1]*4
        for i,route in enumerate(bits):
            ax.plot([i, i],[1,route*.55],color="#086c94" if route==0 else "#d38116")
            ax.scatter(i,1,color="#173c53");ax.text(i,1.05,f"S{i+1}",ha="center",fontsize=8)
        ax.axhline(0,color="#086c94");ax.axhline(.55,color="#d38116")
        ax.set_title(label);ax.set_ylim(-.1,1.25);ax.set_yticks([0,.55],["Corridor 0","Corridor 1"]);ax.set_xticks([])
    plt.tight_layout()
    plt.savefig(OUT/"09-routing-comparison.png",dpi=160);plt.savefig(OUT/"09-routing-comparison.pdf");plt.close()
    headers=list(summary_rows[0])
    with (DATA/"opensource_summary.csv").open("w",newline="") as handle:
        writer=csv.DictWriter(handle,fieldnames=headers);writer.writeheader();writer.writerows(summary_rows)
    database=dict(schema_version="1.0",result_type="simulation_stored",
        protocols=["400G-DR4","24F","S01/S04/S07"],cost_basis="assumed_KRW_RFQ",
        integrated=integrated,monte_carlo=mc,opensource_summary=summary_rows,
        config=json.loads((DATA/"config.json").read_text()),
        unverified=["physical fanout polarity","optical insertion loss","real 400Gb/s throughput"])
    (DATA/"database.json").write_text(json.dumps(database,ensure_ascii=False,indent=2)+"\n")


if __name__=="__main__":
    main()
