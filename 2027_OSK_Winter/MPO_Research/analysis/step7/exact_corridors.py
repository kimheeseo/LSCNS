"""Enumerate the same restricted global-spine corridor space used in open-source comparisons."""
from itertools import product
import json
from benchmark import GeometryProblem,evaluate_factory,OUT


def main():
    rows=[]
    for spines,leaves in ((2,4),(8,64)):
        for asymmetric in (False,True):
            problem=GeometryProblem(spines,leaves,asymmetric)
            evaluate,calls=evaluate_factory(problem)
            feasible=[]
            for bits in product((0,1),repeat=spines):
                result=evaluate(bits)
                if result["feasible"]:
                    feasible.append((bits,result))
            bits,best=min(feasible,key=lambda item:item[1]["objective"])
            rows.append(dict(spines=spines,leaves=leaves,asymmetric=asymmetric,
                evaluated=calls[0],feasible=len(feasible),best_objective=best["objective"],
                best_routes=bits,scope="global binary corridor per spine, fixed 24F and spine order"))
    (OUT/"exact_corridors.json").write_text(json.dumps(rows,indent=2)+"\n")


if __name__=="__main__":
    main()
