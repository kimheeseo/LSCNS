"""Exact unlabeled partitions and independent Ver3 historical regression."""
from collections import Counter
import csv
from fractions import Fraction
from itertools import combinations
from math import comb
from pathlib import Path

REF = Path(__file__).parent / "inputs" / "baseline"
LEAVES = tuple(range(1, 5))
SPINES = (1, 2)
LINKS = tuple(f"S{s}L{l}" for s in SPINES for l in LEAVES)
PAIRS = tuple(combinations(LEAVES, 2))
RATES = 400
LABELS = {1: {("S1L1",): "T1"}, 2: {("S1L1","S2L1"):"T2", ("S1L1","S1L2"):"T3"},
          4: {("S1L1","S1L2","S2L1","S2L2"):"T4", LINKS[:4]:"T5"}, 8:{LINKS:"T6"}}

def rows(path):
    with path.open(newline="", encoding="utf-8-sig") as f:
        return list(csv.DictReader(f))

def write(path, data):
    path.parent.mkdir(exist_ok=True, parents=True)
    if not data:
        raise ValueError(f"No records for {path}")
    with path.open("w", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, fieldnames=list(data[0]))
        w.writeheader()
        w.writerows(data)

def require(ok, message):
    if not ok:
        raise RuntimeError(message)

def verify(actual, expected_path, key_fields):
    expected=rows(expected_path)
    def index(data):
        idx = {tuple(str(row[k]) for k in key_fields): {k:str(v) for k,v in row.items()} for row in data}
        require(len(idx)==len(data), f"{expected_path.name}: duplicate keys in {key_fields}")
        return idx
    ai, ei = index(actual), index(expected)
    require(ai.keys()==ei.keys(),
            f"{expected_path.name}: missing={sorted(ei.keys()-ai.keys())[:3]}; extra={sorted(ai.keys()-ei.keys())[:3]}")
    for key, ref in ei.items():
        require(ai[key].keys()==ref.keys(), f"{expected_path.name}, row {key}: field names differ")
        delta = {col:(val, ai[key].get(col)) for col,val in ref.items() if ai[key].get(col)!=val}
        require(not delta, f"{expected_path.name}, row {key}: expected/actual {delta}")
    return len(ei)

def reachable_map(failed):
    failed=set(failed)
    return {f"L{i}-L{j}":int(any(not {f"S{s}L{i}", f"S{s}L{j}"} & failed for s in SPINES))
            for i,j in PAIRS}

def partitions(items=LINKS, allowed=(1,2,4,8)):
    """Unlabeled disjoint exhaustive partitions, choosing the first remaining item as anchor."""
    if not items:
        yield ()
        return
    for size in allowed:
        if 1<=size<=len(items):
            for group in combinations(items[1:], size-1):
                selected=set(group)
                for right in partitions(tuple(x for x in items[1:] if x not in selected), allowed):
                    yield ((items[0],)+group,)+right

def score_partition(partition):
    counts=[sum(reachable_map(group).values()) for group in partition]
    return min(counts), sum(counts)/len(counts)

def regression_ver3():
    records=[]; summary=[]; distro=[]
    for k in (1,2,4,8):
        freq=Counter()
        for idx, failed in enumerate(combinations(LINKS,k),1):
            pair=reachable_map(failed)
            n=sum(pair.values())
            freq[n]+=1
            records.append(dict(case_id=f"F{k*12}-{idx:03d}",fiber_count_model=k*12,
              failed_links=k,failed_link_ids=";".join(link.replace("L","-L") for link in failed),
              remaining_links=8-k,nominal_remaining_gbps=RATES*(8-k),nominal_remaining_pct=100*(8-k)/8,
              reachable_pairs=n,total_pairs=6,pair_reachability_pct=100*n/6,**pair,
              gns3_test=LABELS[k].get(failed,"")))
        total=comb(8,k)
        mean=Fraction(sum(n*c for n,c in freq.items()),total*6)
        closed=Fraction(2*comb(6,k)-comb(4,k),total)
        require(mean==closed, f"Ver3 expectation differs for k={k}")
        summary.append(dict(fiber_count_model=12*k,failed_links=k,combinations=total,
                        nominal_remaining_pct=100*(8-k)/8,min_pair_pct=100*min(freq)/6,
                        mean_pair_pct=float(100*mean),max_pair_pct=100*max(freq)/6,
                        all_pairs_cases=freq[6],all_pairs_case_pct=100*freq[6]/total,
                        mean_closed_form_pct=float(100*closed)))
        for n in range(7):
            distro.append(dict(fiber_count_model=12*k,reachable_pairs=n,pair_reachability_pct=100*n/6,
                          case_count=freq[n],case_share_pct=100*freq[n]/total))
    counts=[verify(records,REF/"ver3/cases_107.csv",("case_id",)),
            verify(summary,REF/"ver3/summary.csv",("fiber_count_model",)),
            verify(distro,REF/"ver3/distribution.csv",("fiber_count_model","reachable_pairs"))]
    observed={r["test"]:int(r["gns3_observed_reachable_pairs"]) for r in rows(REF/"ver3/gns3_crosscheck.csv")}
    experiments={r["gns3_test"]:r["reachable_pairs"] for r in records if r["gns3_test"]}
    require(experiments==observed, f"Ver3 archived GNS3 mismatch: {experiments}, {observed}")
    require(counts==[107,4,28] and len(observed)==6, f"unexpected Ver3 counts {counts}")
    return records

def run(out):
    out=Path(out)
    verified=regression_ver3()
    report=[]; hist={}
    for idx, part in enumerate(partitions(),1):
        size=tuple(sorted(len(g) for g in part))
        worst, mean=score_partition(part)
        hist.setdefault(size,Counter())[worst]+=1
        report.append(dict(partition_id=idx,trunk_fiber_profile="|".join(str(12*s) for s in size),
            assignments=" / ".join("|".join(g) for g in part),worst_pairs=worst,
            mean_pairs_unweighted=mean,worst_pct=100*worst/6,
            evidence="calculated_exhaustive_unlabeled_not_failure_probability"))
    counts={sizes:sum(freq.values()) for sizes,freq in hist.items()}
    require([counts[(k,)*(8//k)] for k in (1,2,4,8)]==[1,105,35,1],
            "Unexpected homogeneous partition counts")
    from math import factorial
    for sizes,count in counts.items():
        denom=1
        for s in sizes:
            denom*=factorial(s)
        for multiplicity in Counter(sizes).values():
            denom*=factorial(multiplicity)
        require(count==factorial(8)//denom, f"Partition-count formula mismatch: {sizes}")
    summary=[dict(trunk_fiber_profile="|".join(str(12*s) for s in sizes),partitions=sum(freq.values()),
            best_worst_pairs=max(freq),solutions_at_best=freq[max(freq)])
            for sizes,freq in sorted(hist.items())]
    write(out/"stage1_exact_partitions.csv",report)
    write(out/"stage1_partition_summary.csv",summary)
    write(out/"regression_ver3_107.csv",verified)
    print(f"[1] 8 링크 무라벨 분할 {len(report)}개; 동종 12/24/48/96F 1/105/35/1개.\n"
          "[1] Ver3 107건 전체 열·통계와 기록된 GNS3 대표 6건 일치. 경로 후보는 분할 수에 미포함.")
    return summary

if __name__=="__main__":
    run(Path(__file__).parent/"results")
