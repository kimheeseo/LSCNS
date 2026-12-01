"""Reproduce algorithm comparisons and replay their physical resources in GNS3 S01."""
import argparse
from collections import defaultdict
import json
import random
from pathlib import Path
import sys
from time import perf_counter

ROOT=Path(__file__).resolve().parents[1]
sys.path.insert(0,str(ROOT/"analysis/step7"))
from benchmark import GeometryProblem,evaluate_factory,soca_swap,deap_ga,pymoo_nsga
from optimize import csv_write,summary

METHODS=("leaf","spine","srlg","soca-swap","deap-ga","pymoo-nsga2")


def assignment(method,spines,leaves,asymmetric=False,seed=2027):
    if method in ("leaf","spine"):
        problem=GeometryProblem(spines,leaves,asymmetric)
        order,routes=problem.seed(method,random.Random(seed))
        result=problem.individual(order,routes)
    else:
        problem=GeometryProblem(spines,leaves,asymmetric)
        evaluate,_=evaluate_factory(problem)
        if method=="srlg":
            result=evaluate(tuple(i%2 for i in range(spines)))
        elif method=="soca-swap":
            result,_=soca_swap(problem,evaluate)
        elif method=="deap-ga":
            result,_=deap_ga(problem,evaluate,seed)
        elif method=="pymoo-nsga2":
            result,_=pymoo_nsga(problem,evaluate,seed)
        else:
            raise ValueError(method)
    return problem,result


def export(args):
    args.output.mkdir(parents=True,exist_ok=False)
    results=[]
    for method in args.algorithms:
        started=perf_counter()
        problem,result=assignment(method,args.spines,args.leaves,args.asymmetric,args.seed)
        elapsed=perf_counter()-started
        (args.output/f"{method}.json").write_text(json.dumps(result,indent=2)+"\n")
        results.append(summary(result,algorithm=method,result_type="analytical",
                               spines=args.spines,leaves=args.leaves,seed=args.seed,
                               asymmetric=args.asymmetric,wall_s=elapsed))
    csv_write(args.output/"comparison.csv",results)


def live(args):
    if sys.version_info >= (3,13):
        raise RuntimeError("The existing GNS3 console runner requires Python 3.10–3.12")
    if not args.images.is_absolute() or not args.qemu.is_absolute():
        raise ValueError("Use absolute image and QEMU paths on the GNS3 host")
    for path in (args.images/"vmlinuz",args.images/"guest.cpio",args.qemu):
        if not path.is_file():
            raise FileNotFoundError(path)
    sys.path.insert(0,str(ROOT/"gns3/step3"))
    from run_faults import cohort
    args.output.mkdir(parents=True,exist_ok=False)
    plans=[]
    expected={}
    for method in args.algorithms:
        problem,result=assignment(method,2,4,seed=args.seed)
        groups=defaultdict(set)
        groups["cable"].update(result["cables"][0]["links"])
        for cable in result["cables"]:
            for resource in cable["segments"]:
                if resource in ("BACKBONE-0","PANEL-0-0"):
                    groups["backbone" if resource.startswith("BACKBONE") else "panel"].update(cable["links"])
        (args.output/f"{method}-assignment.json").write_text(json.dumps(result,indent=2)+"\n")
        for fault in args.faults:
            down=sorted(groups[fault])
            for repeat in range(1,args.repeats+1):
                label=f"{method}-{fault}-{repeat}"
                expected[f"carrier/{label}"]=problem.model.measure(down)[0]
                plan=dict(case=method,scenario="SRLG",label=fault,targets=[fault],
                          fabric_links=down,access_links=[],nodes=[],seed=args.seed,optics={})
                plans.append((label,plan))
    args.name="MPO-Colab-Algorithm-Compare"
    args.hold,args.start_delay=9.,.25
    rows=cohort(args,True,plans,args.output/"carrier")
    csv_write(args.output/"summary.csv",rows)
    comparison=[]
    for row in rows:
        predicted=expected[row["run"]]
        observed=int(row["reachable_pairs_during"])
        restored=int(row["reachable_pairs_after"])
        comparison.append(dict(run=row["run"],result_type="emulated",graph_pairs=predicted,
                               gns3_pairs=observed,after_restore_pairs=restored,
                               matched=predicted==observed and restored==6,
                               disabled_links=row["fabric_links"]))
    csv_write(args.output/"graph_vs_gns3.csv",comparison)
    if not all(row["matched"] for row in comparison):
        raise RuntimeError("A GNS3 comparison disagrees with the graph prediction; inspect retained logs")


def main():
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument("mode",choices=("export","live"))
    parser.add_argument("--output",type=Path,required=True)
    parser.add_argument("--algorithms",nargs="+",choices=METHODS,default=list(METHODS))
    parser.add_argument("--spines",type=int,choices=(2,4,8),default=8)
    parser.add_argument("--leaves",type=int,choices=(4,8,16,32,64),default=64)
    parser.add_argument("--asymmetric",action="store_true")
    parser.add_argument("--seed",type=int,default=2027)
    parser.add_argument("--server",default="http://127.0.0.1:13080")
    parser.add_argument("--images",type=Path)
    parser.add_argument("--qemu",type=Path)
    parser.add_argument("--faults",nargs="+",choices=("cable","backbone","panel"),default=["cable","backbone","panel"])
    parser.add_argument("--repeats",type=int,default=1)
    args=parser.parse_args()
    if args.repeats<1:
        parser.error("--repeats must be positive")
    if args.mode=="live":
        if args.images is None or args.qemu is None:
            parser.error("live requires --images and --qemu")
        live(args)
    else:
        export(args)


if __name__=="__main__":
    main()
