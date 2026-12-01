"""STEP 8: joint trunk-size/corridor comparison with configurable physical constraints.

The optical and tray calculations are analytical, not hardware measurements.
Run with the STEP 7 Python environment. Existing STEP 7 results are untouched.
"""
import argparse
import json
import math
import random
import sys
from itertools import combinations, product
from pathlib import Path
from time import perf_counter

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "step7"))
from benchmark import GeometryProblem, evaluate_factory, soca_swap, deap_ga, pymoo_nsga
from optimize import Problem, DIAMETERS, csv_write

METHODS = ("leaf", "spine", "srlg", "near-greedy", "soca-swap", "deap-ga", "pymoo-nsga2", "exact-balanced")
SIZES = (12, 24, 48, 96, 144)


class PhysicalProblem(GeometryProblem):
    def __init__(self, args, fibers):
        self.args = args
        self.asymmetric = args.asymmetric
        self.diameter_mm = args.diameters.get(fibers, DIAMETERS[fibers])
        Problem.__init__(self, args.spines, args.leaves, fibers=fibers, spare=args.spare)

    def evaluate(self, cables):
        result = super().evaluate(cables)
        a = self.args
        tray_area = {}
        for cable in cables:
            area = math.pi * self.diameter_mm ** 2 / 4
            for segment in cable["segments"]:
                if segment.startswith("PANEL-"):
                    continue
                tray_area[segment] = tray_area.get(segment, 0) + area
            route = cable["route"]
            pairs = a.connector_pairs_a if route == 0 else a.connector_pairs_b
            channel_m = cable["length_m"] + a.patch_m
            physical_loss = (a.atten_db_km * channel_m / 1000 +
                             pairs * a.connector_db + a.splice_count * a.splice_db)
            cable.update(diameter_mm=self.diameter_mm, channel_length_m=channel_m, connector_pairs=pairs,
                         optical_loss_db=physical_loss,
                         optical_margin_db=a.budget_db - physical_loss,
                         margin_after_reserve_db=a.budget_db - physical_loss - a.reserve_db)
        tray_detail = {}
        for segment, area in tray_area.items():
            capacity = (a.backbone_a_mm2 if segment == "BACKBONE-0" else
                        a.backbone_b_mm2 if segment == "BACKBONE-1" else a.branch_mm2)
            tray_detail[segment] = {"used_mm2": area, "available_mm2": capacity,
                                    "fill": area / capacity, "limit": a.max_fill}
        occupancy = max(v["fill"] for v in tray_detail.values())
        max_loss = max(c["optical_loss_db"] for c in cables)
        max_channel = max(c["channel_length_m"] for c in cables)
        violations = set(filter(None, result["violations"].split("|")))
        for name, passed in (
            ("tray_fill", occupancy <= a.max_fill + 1e-12),
            ("optical_budget", max_loss + a.reserve_db <= a.budget_db + 1e-12),
            ("reach", max_channel <= self.optic.reach_m),
            ("bend_radius", a.available_bend_mm >= a.bend_factor * self.diameter_mm),
            ("cable_fault_limit", a.max_links_per_fault == 0 or max(len(c["links"]) for c in cables) <= a.max_links_per_fault),
        ):
            if passed:
                violations.discard(name)
            else:
                violations.add(name)
        components = list(result["components"])
        components[2] = occupancy
        objective = sum(w * x for w, x in zip(self.weights, components))
        result.update(components=components, objective=objective,
                      rank=objective + 10 * len(violations), feasible=not violations,
                      violations="|".join(sorted(violations)), tray_fill=occupancy,
                      max_loss_db=max_loss, loss_budget_db=a.budget_db,
                      optical_margin_db=a.budget_db - max_loss,
                      margin_after_reserve_db=a.budget_db - max_loss - a.reserve_db,
                      max_channel_m=max_channel, tray_detail=tray_detail,
                      fibers_per_trunk=self.fibers, installed_fibers=result["trunks"] * self.fibers,
                      active_fibers=len(self.links) * self.optic.active,
                      assigned_slots=len(self.links) * self.optic.slots,
                      diameter_mm=self.diameter_mm,
                      max_links_per_cable=max(len(c["links"]) for c in cables),
                      max_cable_fault_gbps=max(len(c["links"]) for c in cables)*self.optic.rate)
        return result


def choose(problem, method, seed):
    evaluate, calls = evaluate_factory(problem)
    parity = tuple(i % 2 for i in range(problem.spines))
    if method in ("leaf", "spine"):
        order, routes = problem.seed(method, random.Random(seed))
        return problem.evaluate(problem.pack(order, routes)), 1
    if method == "srlg":
        result = evaluate(parity)
    elif method == "near-greedy":
        bits = tuple(int(i >= problem.spines // 2) for i in range(problem.spines)) if problem.asymmetric else parity
        result = evaluate(bits)
    elif method == "exact-balanced":
        # Exhaustive reference for this restricted binary, balanced corridor space.
        result = min((evaluate(tuple(int(i in selected) for i in range(problem.spines)))
                      for selected in combinations(range(problem.spines), problem.spines // 2)),
                     key=lambda r: (not r["feasible"], r["rank"]))
    elif method == "soca-swap":
        result, _ = soca_swap(problem, evaluate)
    elif method == "deap-ga":
        result, _ = deap_ga(problem, evaluate, seed)
    elif method == "pymoo-nsga2":
        result, _ = pymoo_nsga(problem, evaluate, seed)
    else:
        raise ValueError(method)
    return result, calls[0]


def row(r, method, seed, seconds, evaluations):
    keys = ("feasible", "violations", "objective", "fibers_per_trunk", "trunks",
            "installed_fibers", "active_fibers", "assigned_slots", "length_m", "cost",
            "tray_fill", "unused_ratio", "spare_ratio", "max_channel_m", "max_loss_db",
            "loss_budget_db", "optical_margin_db", "margin_after_reserve_db",
            "worst_connectivity", "min_residual_ratio", "risk", "diameter_mm",
            "max_links_per_cable", "max_cable_fault_gbps")
    return dict(algorithm=method, seed=seed, wall_s=seconds, unique_evaluations=evaluations,
                **{k: r[k] for k in keys})


def run(args):
    args.output.mkdir(parents=True, exist_ok=False)
    (args.output / "inputs.json").write_text(json.dumps(vars(args), default=str, indent=2))
    all_rows, best_rows = [], []
    for method in args.methods:
        candidates = []
        for fibers in args.fibers:
            # With reserved spare, some nominal sizes cannot carry a full MPO-12 port.
            if math.floor((fibers // 12 * 12) * (1 - args.spare) / 12) < 1:
                continue
            problem = PhysicalProblem(args, fibers)
            start = perf_counter()
            result, evaluations = choose(problem, method, args.seed)
            r = row(result, method, args.seed, perf_counter() - start, evaluations)
            all_rows.append(r)
            candidates.append((result, r))
            (args.output / f"{method}-{fibers}F.json").write_text(json.dumps(result, indent=2))
        best, best_row = min(candidates, key=lambda item: (not item[0]["feasible"], item[0]["rank"]))
        best_rows.append(dict(best_row, total_wall_s=sum(r["wall_s"] for _, r in candidates),
                              total_unique_evaluations=sum(r["unique_evaluations"] for _, r in candidates)))
        (args.output / f"{method}-best.json").write_text(json.dumps(best, indent=2))
    csv_write(args.output / "all_candidates.csv", all_rows)
    csv_write(args.output / "best_by_method.csv", best_rows)
    # Only nondominated returned feasible candidates, not the complete NSGA-II population.
    feasible = [r for r in all_rows if r["feasible"]]
    axes = ("cost", "length_m", "tray_fill", "risk", "max_loss_db", "trunks")
    def dominates(x, y):
        return all(x[k] <= y[k] for k in axes) and any(x[k] < y[k] for k in axes)
    pareto = [r for r in feasible if not any(dominates(s, r) for s in feasible)]
    if pareto:
        csv_write(args.output / "candidate_pareto.csv", pareto)
    else:
        (args.output / "candidate_pareto.csv").write_text(",".join(all_rows[0]) + "\n")
    return all_rows, best_rows


def parse_diameters(value):
    """Comma-separated F:OD_mm overrides; omitted sizes retain synthetic defaults."""
    try:
        result = {} if not value.strip() else {int(k): float(v) for k, v in (item.split(":") for item in value.split(","))}
        if any(k not in SIZES or not math.isfinite(v) or v <= 0 for k, v in result.items()):
            raise ValueError("invalid diameter")
        return result
    except ValueError as exc:
        raise argparse.ArgumentTypeError("expected 12:3,24:5 etc. with positive diameters") from exc


def parser():
    p = argparse.ArgumentParser(description=__doc__)
    p.add_argument("--spines", type=int, choices=(2,4,8), default=4)
    p.add_argument("--leaves", type=int, choices=(4,8,16,32,64), default=8)
    p.add_argument("--fibers", nargs="+", type=int, choices=SIZES, default=list(SIZES))
    p.add_argument("--methods", nargs="+", choices=METHODS, default=list(METHODS))
    p.add_argument("--asymmetric", action="store_true")
    p.add_argument("--seed", type=int, default=2027)
    p.add_argument("--spare", type=float, default=0)
    p.add_argument("--diameters", type=parse_diameters, default={})
    p.add_argument("--available-bend-mm", type=float, default=300)
    p.add_argument("--bend-factor", type=float, default=20)
    p.add_argument("--max-links-per-fault", type=int, default=0, help="0 disables cable cut impact limit")
    p.add_argument("--backbone-a-mm2", type=float, default=30000)
    p.add_argument("--backbone-b-mm2", type=float, default=30000)
    p.add_argument("--branch-mm2", type=float, default=5000)
    p.add_argument("--max-fill", type=float, default=.4)
    p.add_argument("--atten-db-km", type=float, default=.4)
    p.add_argument("--connector-db", type=float, default=.35)
    p.add_argument("--connector-pairs-a", type=int, default=4)
    p.add_argument("--connector-pairs-b", type=int, default=4)
    p.add_argument("--splice-db", type=float, default=.1)
    p.add_argument("--splice-count", type=int, default=0)
    p.add_argument("--patch-m", type=float, default=0)
    p.add_argument("--reserve-db", type=float, default=.5)
    p.add_argument("--budget-db", type=float, default=3)
    p.add_argument("--output", type=Path, required=True)
    return p


def main():
    p = parser()
    a = p.parse_args()
    positive = (a.backbone_a_mm2, a.backbone_b_mm2, a.branch_mm2, a.budget_db, a.available_bend_mm, a.bend_factor)
    nonnegative = (a.atten_db_km, a.connector_db, a.connector_pairs_a, a.connector_pairs_b,
                   a.splice_db, a.splice_count, a.patch_m, a.reserve_db, a.max_links_per_fault)
    if (not all(math.isfinite(v) and v > 0 for v in positive) or
        not all(math.isfinite(v) and v >= 0 for v in nonnegative) or
        not 0 < a.max_fill <= 1 or not 0 <= a.spare < 1):
        p.error("invalid physical inputs")
    if not any(math.floor(f * (1-a.spare)/12) >= 1 for f in a.fibers):
        p.error("no trunk size can carry one MPO-12 port after spare reservation")
    run(a)


if __name__ == "__main__":
    main()
