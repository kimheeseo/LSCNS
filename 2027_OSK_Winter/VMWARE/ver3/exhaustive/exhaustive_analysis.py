"""Exhaustive common-Spine reachability for a 2x4 fabric; not a traffic simulator."""
from itertools import combinations
from collections import Counter
from math import comb
from fractions import Fraction
from pathlib import Path
import csv
import matplotlib.pyplot as plt

OUT = Path("results")
OUT.mkdir(exist_ok=True)
LEAVES = tuple(range(1, 5))
SPINES = (1, 2)
LINKS = tuple((s, l) for s in SPINES for l in LEAVES)
PAIRS = tuple(combinations(LEAVES, 2))
K_VALUES = (1, 2, 4, 8)
C_GBPS = 400
F_PER_LINK = 12  # allocated fibers, including any spare; a model assumption
def link_name(e):
    return f"S{e[0]}-L{e[1]}"
def evaluate(failed):
    active = set(LINKS) - set(failed)
    reachable = {f"L{i}-L{j}": int(any((s,i) in active and (s,j) in active for s in SPINES))
                 for i,j in PAIRS}
    return reachable, sum(reachable.values())
def choose(n,k):
    return comb(n,k) if 0 <= k <= n else 0

# Measured GNS3 post-convergence representative pair reachability (not throughput).
TESTS = {
    "T1": (((1,1),), 6),
    "T2": (((1,1),(2,1)), 3),
    "T3": (((1,1),(1,2)), 6),
    "T4": (((1,1),(2,1),(1,2),(2,2)), 1),
    "T5": (((1,1),(1,2),(1,3),(1,4)), 6),
    "T6": (LINKS, 0),
}
rows, summary, distribution = [], [], []
for k in K_VALUES:
    freq = Counter()
    for idx, failed in enumerate(combinations(LINKS,k),1):
        pairs,n = evaluate(failed)
        freq[n] += 1
        label = ";".join(t for t,(f,_) in TESTS.items() if set(f)==set(failed))
        rows.append(dict(case_id=f"F{k*F_PER_LINK}-{idx:03d}",fiber_count_model=k*F_PER_LINK,
                         failed_links=k,failed_link_ids=";".join(map(link_name,failed)),
                         remaining_links=len(LINKS)-k,nominal_remaining_gbps=(len(LINKS)-k)*C_GBPS,
                         nominal_remaining_pct=100*(len(LINKS)-k)/len(LINKS),
                         reachable_pairs=n,total_pairs=len(PAIRS),pair_reachability_pct=100*n/len(PAIRS),
                         **pairs,gns3_test=label))
    total = comb(len(LINKS),k)
    assert sum(freq.values()) == total
    mean = Fraction(sum(n*c for n,c in freq.items()),total*len(PAIRS))
    # Inclusion-exclusion: preserve both links of a given pair on at least one Spine.
    closed = Fraction(2*choose(6,k)-choose(4,k),total)
    assert mean == closed
    summary.append(dict(fiber_count_model=k*F_PER_LINK,failed_links=k,combinations=total,
                        nominal_remaining_pct=100*(8-k)/8,min_pair_pct=100*min(freq)/6,
                        mean_pair_pct=float(100*mean),max_pair_pct=100*max(freq)/6,
                        all_pairs_cases=freq[6],all_pairs_case_pct=100*freq[6]/total,
                        mean_closed_form_pct=float(100*closed)))
    for n in range(7):
        distribution.append(dict(fiber_count_model=k*F_PER_LINK,reachable_pairs=n,
                                 pair_reachability_pct=100*n/6,case_count=freq[n],
                                 case_share_pct=100*freq[n]/total))
assert len(rows)==107
crosscheck=[]
for test,(failed,measured) in TESTS.items():
    reach,n=evaluate(failed)
    assert n==measured
    crosscheck.append(dict(test=test,failed_link_ids=";".join(map(link_name,failed)),
                          modeled_reachable_pairs=n,gns3_observed_reachable_pairs=measured,
                          error_percentage_points=100*(n-measured)/6))
def write_csv(name,data):
    with (OUT/name).open("w",newline="",encoding="utf-8") as f:
        w=csv.DictWriter(f,fieldnames=list(data[0]))
        w.writeheader(); w.writerows(data)
for name,data in [("cases_107.csv",rows),("summary.csv",summary),("distribution.csv",distribution),
                  ("gns3_crosscheck.csv",crosscheck)]:
    write_csv(name,data)
print("All cases:",len(rows),"; GNS3 representative cross-check:",len(crosscheck),"/6")
for r in summary:
    print(f"{r['fiber_count_model']}F: {r['combinations']} cases, "
          f"reachability min/mean/max = {r['min_pair_pct']:.2f}/{r['mean_pair_pct']:.2f}/{r['max_pair_pct']:.2f}%, "
          f"all pairs = {r['all_pairs_cases']}/{r['combinations']}")
print("All analytic mean and cross-check assertions passed.")

# Two panels: range and uniform-case distribution; scenario shares are not field failure probabilities.
fig, (ax, bx) = plt.subplots(1,2,figsize=(11,4.4),layout="constrained")
x=range(len(summary))
labels=[str(r["fiber_count_model"])+"F" for r in summary]
means=[r["mean_pair_pct"] for r in summary]
mins=[r["min_pair_pct"] for r in summary]
maxs=[r["max_pair_pct"] for r in summary]
ax.errorbar(x,means,yerr=[[m-a for m,a in zip(means,mins)],[b-m for b,m in zip(maxs,means)]],
            fmt="o",capsize=6,color="#17648b",label="Mean and min–max")
ax.plot(x,[r["nominal_remaining_pct"] for r in summary],"s--",color="#b65e27",label="Nominal uplink capacity")
ax.set(xticks=list(x),xticklabels=labels,ylim=(-5,105),ylabel="Percent (%)",title="Capacity vs common-Spine reachability")
ax.legend(loc="lower left",fontsize=8)
ax.grid(axis="y",alpha=.25)
bottom=[0.0]*4
colors=plt.get_cmap("viridis",7)
for n in range(7):
    vals=[d["case_share_pct"] for d in distribution if d["reachable_pairs"]==n]
    if any(vals):
        bx.bar(x,vals,bottom=bottom,color=colors(n),label=f"{n}/6 pairs")
        bottom=[a+b for a,b in zip(bottom,vals)]
bx.set(xticks=list(x),xticklabels=labels,ylim=(0,100),ylabel="Share of combinations (%)",title="Reachability distribution (107 cases)")
bx.legend(loc="upper center",bbox_to_anchor=(.5,-.12),ncol=3,fontsize=8)
fig.savefig(OUT/"reachability_107.svg",bbox_inches="tight")
plt.show()
