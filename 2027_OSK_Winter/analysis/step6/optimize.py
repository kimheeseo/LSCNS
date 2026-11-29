"""SRLG-aware cable assignment with exact small-instance and heuristic comparisons."""
import argparse
from collections import Counter, defaultdict
from itertools import combinations, product
import csv
import json
import math
from pathlib import Path
import random
import sys
from time import perf_counter

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "step5"))
from model import DIAMETERS, OPTICS, SIZES, Resilience, fabric, trunk_recipe

ROOT = Path(__file__).resolve().parents[2]
WEIGHTS = (0.15, 0.1, 0.1, 0.05, 0.6)


class Problem:
    def __init__(self, spines, leaves, optic="400-DR4", fibers=24, spare=0,
                 shared=False, weights=WEIGHTS):
        self.optic = next(item for item in OPTICS if item.name == optic)
        self.model = Resilience(fabric(spines, leaves, self.optic.rate, "fixed_links"))
        self.links = list(self.model.links)
        self.spines, self.leaves = spines, leaves
        self.fibers, self.spare, self.shared = fibers, spare, shared
        self.weights = weights
        self.connector, self.presented, _ = trunk_recipe(self.optic, fibers)
        self.capacity = math.floor(self.presented * (1 - spare) / self.optic.slots)
        if self.capacity < 1:
            raise ValueError("No link fits with the selected spare target")
        self.critical = list(combinations(self.model.leaves[:max(2, leaves // 4)], 2))
        self.cache = {}

    def zone(self, key):
        return (int(self.model.links[key][1][1:]) - 1) // 8

    def pack(self, order, routes):
        groups = defaultdict(list)
        for key in order:
            groups[self.zone(key), routes[key]].append(key)
        cables = []
        for (zone, route), links in sorted(groups.items()):
            for offset in range(0, len(links), self.capacity):
                cables.append(self.cable(links[offset:offset + self.capacity], zone, route, len(cables)))
        return cables

    def cable(self, links, zone, route, index):
        # Illustrative two-corridor geometry, with a separate branch and panel per zone.
        length = 30 + 5 * route + 4 * zone + max(int(self.model.links[k][1][1:]) % 8 for k in links)
        segments = [f"BACKBONE-{route}", f"TRAY-{zone}-{route}", f"PANEL-{zone}-{route}"]
        if self.shared:
            segments.append("COMMON-ENTRY")
        return dict(id=f"T{index + 1}", links=links, route=route, zone=zone,
                    length_m=length, segments=segments, fibers=self.fibers,
                    connector_per_end=self.connector, optic=self.optic.name)

    def evaluate(self, cables):
        groups = {f"CABLE-{c['id']}": list(c["links"]) for c in cables}
        for cable in cables:
            for segment in cable["segments"]:
                groups.setdefault(segment, []).extend(cable["links"])
        total_pairs = math.comb(self.leaves, 2)
        scores = []
        critical_min = 1.0
        isolated = False
        for name, down in groups.items():
            down = set(down)
            pairs, surviving = self.model.measure(down)
            remaining = Counter(leaf for key, (_, leaf) in self.model.links.items() if key not in down)
            if name.startswith("CABLE-") and len(remaining) < self.leaves:
                isolated = True
            masks = {leaf: set() for leaf in self.model.leaves}
            for key, (spine, leaf) in self.model.links.items():
                if key not in down:
                    masks[leaf].add(spine)
            service = sum(min(1, len(masks[a] & masks[b]) * self.optic.rate / 100)
                          for a, b in self.critical) / len(self.critical)
            critical_min = min(critical_min, service)
            scores.append(dict(resource=name, failed_links=len(down), pairs=pairs,
                               connectivity=pairs / total_pairs,
                               residual_gbps=surviving * self.optic.rate,
                               critical_probe_service=service))
        length = sum(c["length_m"] for c in cables)
        tray_load = Counter()
        for cable in cables:
            area = math.pi * DIAMETERS[self.fibers] ** 2 / 4
            for segment in cable["segments"]:
                if not segment.startswith("PANEL-"):
                    tray_load[segment] += area
        occupancy = max(area / (30000 if segment.startswith(("BACKBONE-", "COMMON-")) else 5000)
                        for segment, area in tray_load.items())
        # Cost is an illustrative normalized engineering price, with no currency.
        cost = sum(15 + c["length_m"] * (0.2 + self.fibers * 0.01) for c in cables)
        cost += 2 * len(self.links) * (self.optic.rate / 400) * 10
        cost += 20 * len({s for c in cables for s in c["segments"] if s.startswith("PANEL-")})
        installed = len(cables) * self.fibers
        unused = 1 - len(self.links) * self.optic.active / installed
        usable_spare = 1 - len(self.links) * self.optic.slots / (len(cables) * self.presented)
        worst = min(s["connectivity"] for s in scores)
        residual_ratio = min(s["residual_gbps"] for s in scores) / (len(self.links) * self.optic.rate)
        risk = sum(1 - s["connectivity"] for s in scores) / len(scores)
        # Fixed references, independent of candidate population and algorithm.
        normalized = [cost / (len(self.links) * 100), length / (len(self.links) * 100),
                      occupancy, unused, (risk + 1 - worst) / 2]
        loss = 4 * 0.35 + 0.0004 * max(c["length_m"] for c in cables)
        budget = 1.9 if self.optic.name == "400-SR8" else 3.0
        violations = []
        checks = {
            "link_coverage": sorted(k for c in cables for k in c["links"]) == sorted(self.links),
            "fiber_capacity": all(len(c["links"]) * self.optic.slots <= self.presented for c in cables),
            "spare": usable_spare + 1e-9 >= self.spare,
            "reach": max(c["length_m"] for c in cables) <= self.optic.reach_m,
            "optical_budget": loss <= budget,
            "switch_ports": self.spines <= 64 and self.leaves <= 64,
            "bend_radius": 300 >= 20 * DIAMETERS[self.fibers],
            "tray_fill": occupancy <= 0.4,
            "single_cable_isolation": not isolated,
            "srlg_capacity": residual_ratio >= 0.5,
            "critical_service": critical_min == 1,
        }
        violations = [key for key, passed in checks.items() if not passed]
        objective = sum(a * b for a, b in zip(self.weights, normalized))
        return dict(cables=cables, failures=scores, feasible=not violations,
                    violations="|".join(violations), objective=objective,
                    rank=objective + 10 * len(violations), cost=cost, length_m=length,
                    tray_fill=occupancy, unused_ratio=unused, spare_ratio=usable_spare,
                    risk=risk, worst_connectivity=worst, min_residual_ratio=residual_ratio,
                    min_residual_gbps=residual_ratio * len(self.links) * self.optic.rate,
                    critical_service=critical_min, trunks=len(cables), srlgs=len(groups),
                    mean_failed_links=sum(s["failed_links"] for s in scores) / len(scores),
                    max_failed_links=max(s["failed_links"] for s in scores),
                    max_loss_db=loss, loss_budget_db=budget, components=normalized)

    def individual(self, order, routes):
        key = tuple(order), tuple(routes[k] for k in self.links)
        if key not in self.cache:
            self.cache[key] = self.evaluate(self.pack(order, routes))
        return self.cache[key]

    def seed(self, algorithm, rng):
        order = list(self.links)
        routes = {key: 0 for key in order}
        if algorithm == "random":
            rng.shuffle(order)
            routes = {key: rng.randrange(2) for key in order}
        elif algorithm == "leaf":
            order.sort(key=lambda k: self.model.links[k][1])
        elif algorithm in ("spine", "soca", "srlg"):
            order.sort(key=lambda k: self.model.links[k])
        if algorithm in ("soca", "srlg"):
            routes = {key: (int(self.model.links[key][0][1:]) - 1) % 2 for key in order}
        if algorithm == "greedy":
            loads = Counter()
            for key in order:
                route = min(range(2), key=lambda r: (loads[self.zone(key), r], r))
                routes[key] = route
                loads[self.zone(key), route] += 1
        return order, routes


def dominates(a, b):
    if a["feasible"] != b["feasible"]:
        return a["feasible"]
    if not a["feasible"]:
        return a["rank"] < b["rank"]
    av, bv = a["components"], b["components"]
    return all(x <= y for x, y in zip(av, bv)) and any(x < y for x, y in zip(av, bv))


def fronts(population):
    remaining = list(range(len(population)))
    result = []
    while remaining:
        front = [i for i in remaining if not any(dominates(population[j][2], population[i][2])
                                                 for j in remaining if j != i)]
        result.append(front)
        selected = set(front)
        remaining = [i for i in remaining if i not in selected]
    return result


def crowding(population, indices):
    distance = dict.fromkeys(indices, 0.0)
    for axis in range(5):
        ordered = sorted(indices, key=lambda i: population[i][2]["components"][axis])
        distance[ordered[0]] = distance[ordered[-1]] = float("inf")
        low, high = (population[i][2]["components"][axis] for i in (ordered[0], ordered[-1]))
        if high > low:
            for a, b, c in zip(ordered, ordered[1:], ordered[2:]):
                distance[b] += (population[c][2]["components"][axis] -
                                population[a][2]["components"][axis]) / (high - low)
    return distance


def evolution(problem, algorithm, rng, generations=8, population_size=12):
    population = []
    for index in range(population_size):
        order, routes = problem.seed("soca" if index == 0 else "random", rng)
        population.append((order, routes, problem.individual(order, routes)))
    history = []
    for generation in range(generations):
        children = []
        for _ in range(population_size):
            a, b = rng.sample(population, 2)
            cut = rng.randrange(len(problem.links))
            prefix = a[0][:cut]
            order = prefix + [key for key in b[0] if key not in set(prefix)]
            routes = {key: rng.choice((a[1][key], b[1][key])) for key in order}
            if rng.random() < 0.7:
                left, right = rng.sample(range(len(order)), 2)
                order[left], order[right] = order[right], order[left]
            if rng.random() < 0.5:
                key = rng.choice(order)
                routes[key] = 1 - routes[key]
            children.append((order, routes, problem.individual(order, routes)))
        pool = population + children
        if algorithm == "ga":
            population = sorted(pool, key=lambda v: v[2]["rank"])[:population_size]
        else:
            selected = []
            for front in fronts(pool):
                distances = crowding(pool, front)
                selected.extend(sorted(front, key=lambda i: distances[i], reverse=True)[:population_size - len(selected)])
                if len(selected) == population_size:
                    break
            population = [pool[i] for i in selected]
        history.append(dict(iteration=generation, objective=min(v[2]["rank"] for v in population)))
    return min(population, key=lambda v: v[2]["rank"])[2], [v[2] for v in population], history


def solve(problem, algorithm, seed=2027):
    problem.cache.clear()
    started = perf_counter()
    rng = random.Random(seed)
    history, pareto = [], []
    if algorithm in ("ga", "nsga2"):
        best, pareto, history = evolution(problem, algorithm, rng)
    else:
        order, routes = problem.seed(algorithm, rng)
        best = problem.individual(order, routes)
        if algorithm == "soca":
            # Evaluate whole-zone route flips to lower length and shared occupancy.
            for zone in range(math.ceil(problem.leaves / 8)):
                candidate = dict(routes)
                for key in candidate:
                    if problem.zone(key) == zone:
                        candidate[key] = 1 - candidate[key]
                result = problem.individual(order, candidate)
                if result["rank"] < best["rank"]:
                    best, routes = result, candidate
                history.append(dict(iteration=zone, objective=best["rank"]))
    return best, pareto, history, perf_counter() - started


def pairings(links):
    if not links:
        yield []
        return
    first = links[0]
    for index in range(1, len(links)):
        second = links[index]
        for tail in pairings(links[1:index] + links[index + 1:]):
            yield [[first, second], *tail]


def exact_small(problem):
    """CP-SAT selection over every four-trunk 24F S01 pairing and binary route assignment."""
    from ortools.sat.python import cp_model
    started = perf_counter()
    if len(problem.links) != 8 or problem.capacity != 2:
        raise ValueError("Exact reference supports S01, four 24F DR4 trunks, zero reserved spare")
    feasible = []
    evaluated = 0
    for groups in pairings(problem.links):
        for routes in product(range(2), repeat=4):
            cables = [problem.cable(keys, 0, route, i) for i, (keys, route) in enumerate(zip(groups, routes))]
            result = problem.evaluate(cables)
            evaluated += 1
            if result["feasible"]:
                feasible.append(result)
    model = cp_model.CpModel()
    choices = [model.new_bool_var(f"design_{i}") for i in range(len(feasible))]
    model.add_exactly_one(choices)
    model.minimize(sum(round(r["objective"] * 1e9) * x for r, x in zip(feasible, choices)))
    solver = cp_model.CpSolver()
    solver.parameters.num_search_workers = 1
    status = solver.solve(model)
    if status != cp_model.OPTIMAL:
        raise RuntimeError(solver.status_name(status))
    best = next(r for r, x in zip(feasible, choices) if solver.value(x))
    assert abs(best["objective"] - min(r["objective"] for r in feasible)) <= 1e-9
    return best, dict(evaluated=evaluated, feasible=len(feasible), status=solver.status_name(status),
                      objective=best["objective"], wall_s=perf_counter() - started,
                      scope="S01 / four 24F DR4 trunks / two route corridors",
                      integer_scale=1000000000)


def csv_write(path, rows):
    with path.open("w", encoding="utf-8", newline="") as handle:
        writer = csv.DictWriter(handle, fieldnames=list(rows[0]))
        writer.writeheader()
        writer.writerows(rows)


def summary(result, **extra):
    return {**extra, **{k: v for k, v in result.items() if k not in
                       ("cables", "failures", "components", "rank")}}


def run(output):
    output.mkdir(parents=True, exist_ok=True)
    rows, iterations, pareto_rows, choices, sensitivities = [], [], [], [], []
    algorithms = ("random", "sequential", "leaf", "spine", "greedy", "srlg", "soca", "ga", "nsga2")
    exact, exact_info = exact_small(Problem(2, 4))
    (output / "exact_reference.json").write_text(json.dumps(exact_info, indent=2) + "\n")
    for index, (spines, leaves) in enumerate(SIZES, 1):
        problem = Problem(spines, leaves)
        for algorithm in algorithms:
            result, population, history, elapsed = solve(problem, algorithm)
            gap = ""
            if index == 1 and result["feasible"] and result["trunks"] == 4:
                gap = 100 * (result["objective"] - exact["objective"]) / exact["objective"]
            rows.append(summary(result, size=f"S{index:02}", algorithm=algorithm,
                                wall_s=elapsed, exact_gap_pct=gap))
            iterations.extend(dict(size=f"S{index:02}", algorithm=algorithm, **point) for point in history)
            if index == 7 and algorithm == "soca":
                (output / "case_d_s07.json").write_text(json.dumps(result, indent=2) + "\n")
                csv_write(output / "case_d_s07_failures.csv", result["failures"])
                connections = []
                for cable in result["cables"]:
                    for key in cable["links"]:
                        spine, leaf = problem.model.links[key]
                        connections.append(dict(link=key, spine=spine, spine_port=int(leaf[1:]),
                                                leaf=leaf, leaf_port=int(spine[1:]), trunk=cable["id"],
                                                fibers=cable["fibers"], optic=cable["optic"],
                                                length_m=cable["length_m"],
                                                resources="|".join(cable["segments"])))
                csv_write(output / "case_d_s07_connections.csv", connections)
            if index == 1 and algorithm == "soca":
                (output / "case_d_s01.json").write_text(json.dumps(result, indent=2) + "\n")
            if population:
                nondominated = fronts([(None, None, r) for r in population])[0]
                pareto_rows.extend(summary(population[i], size=f"S{index:02}", algorithm=algorithm)
                                   for i in nondominated)
        print(f"S{index:02} completed", flush=True)
    rows.append(summary(exact, size="S01", algorithm="cp_sat", wall_s=exact_info["wall_s"], exact_gap_pct=0))
    for optic, fibers in product(("400-DR4", "800-DR8", "1600-DR8"), (24, 96, 144)):
        problem = Problem(8, 64, optic, fibers)
        result, _, _, elapsed = solve(problem, "soca")
        choices.append(summary(result, optic=optic, fibers=fibers, wall_s=elapsed))
    for risk_weight, spare, shared in product((0.2, 0.6, 0.9), (0, 0.1, 0.2), (False, True)):
        weights = tuple((1-risk_weight) * v / 0.4 for v in WEIGHTS[:4]) + (risk_weight,)
        problem = Problem(8, 64, fibers=96, spare=spare, shared=shared, weights=weights)
        candidate_results = []
        for algorithm in ("greedy", "spine", "soca"):
            result, _, _, _ = solve(problem, algorithm)
            candidate_results.append((result, algorithm))
        result, selected = min(candidate_results, key=lambda item: item[0]["rank"])
        sensitivities.append(summary(result, risk_weight=risk_weight, spare_target=spare,
                                     shared_entry=shared, selected=selected))
    for index, (spines, leaves) in enumerate(SIZES, 1):
        problem = Problem(spines, leaves)
        cables = [problem.cable([key], problem.zone(key), 0, i) for i, key in enumerate(problem.links)]
        result = problem.evaluate(cables)
        rows.append(summary(result, size=f"S{index:02}", algorithm="individual_C", wall_s=0, exact_gap_pct=""))
    csv_write(output / "algorithm_comparison.csv", rows)
    csv_write(output / "iterations.csv", iterations)
    csv_write(output / "pareto.csv", pareto_rows)
    csv_write(output / "optic_density.csv", choices)
    csv_write(output / "sensitivity_ablation.csv", sensitivities)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--output", type=Path, default=ROOT / "results/step6")
    run(parser.parse_args().output)
