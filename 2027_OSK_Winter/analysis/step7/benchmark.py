"""Compare SOCA refinements with actual DEAP and pymoo implementations."""
from functools import lru_cache
from itertools import combinations
import json
from pathlib import Path
import random
import sys
from time import perf_counter

import numpy as np
from deap import algorithms, base, creator, tools
from pymoo.algorithms.moo.nsga2 import NSGA2
from pymoo.core.problem import ElementwiseProblem
from pymoo.operators.crossover.pntx import TwoPointCrossover
from pymoo.operators.mutation.bitflip import BitflipMutation
from pymoo.optimize import minimize

sys.path.insert(0,str(Path(__file__).resolve().parents[1]/"step6"))
from optimize import Problem, csv_write, summary
ROOT=Path(__file__).resolve().parents[2]
OUT=ROOT/"results/step7"


class GeometryProblem(Problem):
    def __init__(self,spines,leaves,asymmetric=False):
        self.asymmetric=asymmetric
        super().__init__(spines,leaves)

    def cable(self,links,zone,route,index):
        cable=super().cable(links,zone,route,index)
        if self.asymmetric:
            # Example spine-bank locations: first half nearest corridor 0, second half 1.
            detour=max(0 if (int(self.model.links[key][0][1:])>self.spines//2)==bool(route)
                       else 30 for key in links)
            cable["length_m"]+=detour
        return cable


def evaluate_factory(problem):
    calls=[0]
    @lru_cache(maxsize=None)
    def evaluate(bits):
        calls[0]+=1
        order=sorted(problem.links,key=lambda k:problem.model.links[k])
        routes={key:int(bits[int(problem.model.links[key][0][1:])-1]) for key in order}
        return problem.evaluate(problem.pack(order,routes))
    return evaluate,calls


def soca_swap(problem,evaluate):
    bits=tuple(i%2 for i in range(problem.spines))
    best=evaluate(bits)
    history=[]
    # Pair swaps preserve equal load and global spine-to-corridor consistency.
    for iteration in range(problem.spines):
        candidates=[]
        for a,b in combinations(range(problem.spines),2):
            if bits[a]!=bits[b]:
                trial=list(bits);trial[a],trial[b]=trial[b],trial[a]
                trial=tuple(trial)
                candidates.append((evaluate(trial),trial))
        candidate,newbits=min(candidates,key=lambda item:item[0]["rank"])
        history.append(dict(iteration=iteration,objective=best["objective"]))
        if candidate["rank"]>=best["rank"]-1e-12:
            break
        best,bits=candidate,newbits
    return best,history


if not hasattr(creator,"Step7Fitness"):
    creator.create("Step7Fitness",base.Fitness,weights=(-1.,))
    creator.create("Step7Individual",list,fitness=creator.Step7Fitness)


def deap_ga(problem,evaluate,seed):
    random.seed(seed)
    toolbox=base.Toolbox()
    toolbox.register("bit",random.randrange,2)
    toolbox.register("individual",tools.initRepeat,creator.Step7Individual,toolbox.bit,n=problem.spines)
    toolbox.register("population",tools.initRepeat,list,toolbox.individual)
    toolbox.register("evaluate",lambda individual:(evaluate(tuple(individual))["rank"],))
    toolbox.register("mate",tools.cxTwoPoint)
    toolbox.register("mutate",tools.mutFlipBit,indpb=1/problem.spines)
    toolbox.register("select",tools.selTournament,tournsize=3)
    population=toolbox.population(n=20)
    population[0][:]=[i%2 for i in range(problem.spines)]
    hall=tools.HallOfFame(1)
    population,log=algorithms.eaSimple(population,toolbox,cxpb=.8,mutpb=.3,ngen=10,
                                     halloffame=hall,verbose=False)
    return evaluate(tuple(hall[0])),[]


def pymoo_nsga(problem,evaluate,seed):
    class RoutingProblem(ElementwiseProblem):
        def __init__(self):
            super().__init__(n_var=problem.spines,n_obj=5,n_ieq_constr=1,xl=0,xu=1,vtype=bool)
        def _evaluate(self,x,out,*args,**kwargs):
            result=evaluate(tuple(int(v) for v in x))
            out["F"]=result["components"]
            out["G"]=[len(result["violations"].split("|")) if result["violations"] else 0]
    rng=np.random.default_rng(seed)
    sampling=rng.integers(0,2,(20,problem.spines)).astype(bool)
    sampling[0]=[i%2 for i in range(problem.spines)]
    algorithm=NSGA2(pop_size=20,sampling=sampling,crossover=TwoPointCrossover(),
                    mutation=BitflipMutation(),eliminate_duplicates=False)
    result=minimize(RoutingProblem(),algorithm,("n_gen",10),seed=seed,verbose=False)
    candidates=[evaluate(tuple(int(v) for v in individual.X)) for individual in result.pop]
    return min(candidates,key=lambda r:r["rank"]),[]


def main():
    rows,histories=[],[]
    for size,spines,leaves in (("S01",2,4),("S07",8,64)):
        for asymmetric in (False,True):
            problem=GeometryProblem(spines,leaves,asymmetric)
            for seed in range(2027,2032):
                for method in ("SRLG","SOCA-swap","DEAP-GA","pymoo-NSGA2"):
                    evaluate,calls=evaluate_factory(problem)
                    start=perf_counter()
                    if method=="SRLG":
                        result=evaluate(tuple(i%2 for i in range(spines)))
                        history=[]
                    elif method=="SOCA-swap":
                        result,history=soca_swap(problem,evaluate)
                    elif method=="DEAP-GA":
                        result,history=deap_ga(problem,evaluate,seed)
                    else:
                        result,history=pymoo_nsga(problem,evaluate,seed)
                    elapsed=perf_counter()-start
                    rows.append(summary(result,size=size,asymmetric=asymmetric,seed=seed,
                                algorithm=method,wall_s=elapsed,unique_evaluations=calls[0]))
                    histories.extend(dict(size=size,asymmetric=asymmetric,seed=seed,
                                          algorithm=method,**point) for point in history)
            print(size,asymmetric,"complete",flush=True)
    csv_write(OUT/"opensource_benchmark.csv",rows)
    csv_write(OUT/"opensource_iterations.csv",histories)
    import deap,pymoo
    (OUT/"opensource_versions.json").write_text(json.dumps(dict(deap=deap.__version__,
        pymoo=pymoo.__version__,seed_range=[2027,2031],population=20,generations=10,
        space="one global binary corridor per spine; fixed 24F, fixed spine order",
        warm_start="same parity layout in every method",deap_source="https://github.com/DEAP/deap",
        pymoo_source="https://github.com/anyoptimization/pymoo"),indent=2)+"\n")


if __name__=="__main__":
    main()
