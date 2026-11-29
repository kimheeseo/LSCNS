"""Integrated cost, physical cable and correlated-resource Monte Carlo analysis."""
from collections import Counter, defaultdict
import csv
import json
from itertools import combinations, product
from math import comb, pi, sqrt
from pathlib import Path
import sys

import numpy as np

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "step6"))
from optimize import Problem, solve, csv_write

ROOT = Path(__file__).resolve().parents[2]
OUTPUT = ROOT / "results/step7"
N = 10000
SEED = 20271129
# Illustrative KRW rates, replace with vendor RFQ before procurement.
PRICES = dict(fiber_per_fiber_m=30, manufacture_per_m=1000, connector_per_base_unit=15000,
              optic_each=500000, panel_each=300000, tray_per_m=30000,
              install_per_m=5000, maintenance_fraction=.02, repair_each=300000,
              outage_per_hour=10000000)
SIZES = {"S01": (2, 4), "S04": (4, 16), "S07": (8, 64)}


def design(spines, leaves, case):
    problem = Problem(spines, leaves)
    algorithm = {"A": "leaf", "B": "spine", "D": "soca"}.get(case)
    if algorithm:
        result = solve(problem, algorithm)[0]
    else:
        result = problem.evaluate([problem.cable([key], problem.zone(key), 0, index)
                                   for index, key in enumerate(problem.links)])
    return problem, result


def resources(cables):
    groups = {f"CABLE-{c['id']}": set(c["links"]) for c in cables}
    for cable in cables:
        for segment in cable["segments"]:
            groups.setdefault(segment, set()).update(cable["links"])
    return groups


def availability_rate(name, cable_lookup):
    """Illustrative event intensity/year and repair hours for a steady-state sample."""
    if name.startswith("CABLE-"):
        cable = cable_lookup[name[6:]]
        return .005 + .2 * cable["length_m"] / 1000, 8.
    if name.startswith("PANEL-"):
        return .01, 4.
    return .02, 12.


def wilson(success, count):
    z = 1.959963984540054
    p = success / count
    den = 1 + z*z/count
    center = (p + z*z/(2*count))/den
    half = z * sqrt(p*(1-p)/count + z*z/(4*count*count))/den
    return center-half, center+half


def evaluate_masks(problem, disabled):
    n = len(disabled)
    masks = np.zeros((n, problem.leaves), dtype=np.uint16)
    for column, key in enumerate(problem.links):
        spine, leaf = problem.model.links[key]
        masks[:, int(leaf[1:])-1] |= (~disabled[:, column]).astype(np.uint16) << (int(spine[1:])-1)
    pairs = np.zeros(n, dtype=np.int32)
    critical = np.zeros(n, dtype=np.int32)
    important_count = max(2, problem.leaves // 4)
    for a, b in combinations(range(problem.leaves), 2):
        connected = (masks[:, a] & masks[:, b]) != 0
        pairs += connected
        if a < important_count and b < important_count:
            critical += connected
    surviving = len(problem.links) - disabled.sum(axis=1)
    return pairs, surviving, critical / comb(important_count, 2)


def simulate(problem, result, multiplier=1, repair_scale=1, shared_shock=False, seed=SEED):
    rng = np.random.default_rng(seed)
    groups = resources(result["cables"])
    lookup = {c["id"]: c for c in result["cables"]}
    names = list(groups)
    probabilities = []
    for name in names:
        intensity, hours = availability_rate(name, lookup)
        product = intensity * multiplier * hours * repair_scale / 8760
        probabilities.append(product / (1 + product))
    events = rng.random((N, len(names))) < probabilities
    columns = {key: i for i, key in enumerate(problem.links)}
    disabled = np.zeros((N, len(columns)), dtype=bool)
    for j, name in enumerate(names):
        for key in groups[name]:
            disabled[:, columns[key]] |= events[:, j]
    # This is one shared physical hazard, not a separate failure draw per carried link.
    shock_probability = .005 if shared_shock else 0
    shock = np.random.default_rng(seed + 1).random(N) < shock_probability
    disabled[shock, :] = True
    pairs, surviving, critical = evaluate_masks(problem, disabled)
    total = comb(problem.leaves, 2)
    fully_connected = pairs == total
    low, high = wilson(int(fully_connected.sum()), N)
    row = dict(trials=N, seed=seed, multiplier=multiplier, repair_scale=repair_scale,
               shared_shock=shared_shock, full_connectivity=float(fully_connected.mean()),
               ci95_low=low, ci95_high=high, mean_pair_ratio=float(pairs.mean()/total),
               min_observed_pair_ratio=float(pairs.min()/total),
               mean_residual_gbps=float(surviving.mean()*problem.optic.rate),
               min_observed_residual_gbps=int(surviving.min()*problem.optic.rate),
               critical_probe_mean=float(critical.mean()),
               any_resource_failure_samples=int(np.count_nonzero(events.any(axis=1) | shock)),
               outage_hours_year=float((1-fully_connected.mean())*8760))
    raw = dict(pairs=pairs, surviving_links=surviving, critical_probe=critical,
               resource_events=np.packbits(events, axis=1), shared_shock=shock,
               resource_names=np.array(names), event_probabilities=np.array(probabilities))
    convergence = []
    for count in (100, 500, 1000, 2000, 5000, 10000):
        success = int(fully_connected[:count].sum())
        lower, upper = wilson(success, count)
        convergence.append(dict(samples=count, full_connectivity=success/count,
                                ci95_low=lower, ci95_high=upper))
    return row, raw, convergence


def bill(problem, result, simulation):
    cables = result["cables"]
    length = result["length_m"]
    connector_count = 2 * len(cables) * (problem.presented // problem.optic.base)
    panel_count = len({s for c in cables for s in c["segments"] if s.startswith("PANEL-")})
    zones = (problem.leaves+7)//8
    corridors = {c["route"] for c in cables}
    tray_length = sum(30+5*r for r in corridors) + len(corridors)*sum(4*z+7 for z in range(zones))
    values = dict(fiber=length*problem.fibers*PRICES["fiber_per_fiber_m"],
                  manufacture=length*PRICES["manufacture_per_m"],
                  connector=connector_count*PRICES["connector_per_base_unit"],
                  optic=2*len(problem.links)*PRICES["optic_each"],
                  panel=panel_count*PRICES["panel_each"],
                  tray=tray_length*PRICES["tray_per_m"],
                  installation=length*PRICES["install_per_m"])
    capex = sum(values.values())
    groups = resources(cables)
    lookup = {c["id"]:c for c in cables}
    expected_events = sum(availability_rate(name, lookup)[0] for name in groups)
    values.update(maintenance_year=capex*PRICES["maintenance_fraction"],
                  repair_year=expected_events*PRICES["repair_each"],
                  expected_service_loss_year=simulation["outage_hours_year"]*PRICES["outage_per_hour"])
    return values, capex, tray_length


def main():
    OUTPUT.mkdir(parents=True, exist_ok=True)
    integrated, mc_rows, convergence_rows, cost_rows, failure_rows, sensitivity_rows = [], [], [], [], [], []
    for size, (spines, leaves) in SIZES.items():
        for case in "ABCD":
            problem, result = design(spines, leaves, case)
            for scenario, multiplier, shared in (("baseline",1,False),("stress",100,False),("common_shock",100,True)):
                mc, raw, convergence = simulate(problem, result, multiplier, shared_shock=shared)
                mc_rows.append(dict(size=size,case=case,scenario=scenario,**mc))
                convergence_rows.extend(dict(size=size,case=case,scenario=scenario,**point) for point in convergence)
                np.savez_compressed(OUTPUT/"raw"/f"{size}-{case}-{scenario}.npz",**raw)
                if scenario=="baseline":
                    baseline=mc
            costs, capex, tray_length = bill(problem,result,baseline)
            cost_rows.extend(dict(size=size,case=case,item=item,krw=value,basis="assumed_RFQ") for item,value in costs.items())
            # 24F external diameter and mass remain assumptions pending a cable SKU.
            installed_fibers = len(result["cables"])*problem.fibers
            integrated.append(dict(size=size,case=case,links=len(problem.links),rate_gbps=problem.optic.rate,
                trunks=len(result["cables"]),installed_fibers=installed_fibers,
                active_fibers=len(problem.links)*problem.optic.active,
                unused_ratio=result["unused_ratio"],reserved_spare_ratio=result["spare_ratio"],
                length_m=result["length_m"],diameter_mm=5.,cross_section_mm2=pi*25/4,
                fiber_density_per_mm2=problem.fibers/(pi*25/4),
                cable_mass_kg=result["length_m"]*.03,mass_basis="assumed 30 kg/km",
                min_bend_loaded_mm=100,tray_fill=result["tray_fill"],tray_length_m=tray_length,
                capex_krw=capex,opex_year_krw=costs["maintenance_year"]+costs["repair_year"],
                expected_service_loss_year_krw=costs["expected_service_loss_year"],
                expected_loss_ci95_low_krw=(1-baseline["ci95_high"])*8760*PRICES["outage_per_hour"],
                expected_loss_ci95_high_krw=(1-baseline["ci95_low"])*8760*PRICES["outage_per_hour"],
                worst_single_connectivity=result["worst_connectivity"],
                min_single_residual_gbps=result["min_residual_gbps"],critical_probe_min=result["critical_service"],
                mc_baseline_full=baseline["full_connectivity"],mc_ci_low=baseline["ci95_low"],mc_ci_high=baseline["ci95_high"]))
            cables=result["cables"]
            combinations_count=comb(len(cables),2)
            rng=np.random.default_rng(SEED)
            if combinations_count <= 10000:
                chosen=list(combinations(range(len(cables)),2))
                scope="all_pairs"
            else:
                selected=set()
                while len(selected)<10000:
                    selected.add(tuple(sorted(rng.choice(len(cables),2,replace=False).tolist())))
                chosen=sorted(selected)
                scope="10000_unique_pairs"
            for a,b in chosen:
                pairs,surviving=problem.model.measure(set(cables[a]["links"])|set(cables[b]["links"]))
                failure_rows.append(dict(size=size,case=case,trunk_a=cables[a]["id"],trunk_b=cables[b]["id"],
                    pair_ratio=pairs/comb(leaves,2),residual_gbps=surviving*problem.optic.rate,scope=scope))
            if size=="S07":
                for multiplier,repair_scale in product((1,10,100),(.25,1,3)):
                    mc,_,_=simulate(problem,result,multiplier,repair_scale)
                    sensitivity_rows.append(dict(case=case,**mc))
            print(size,case,"complete",flush=True)
    csv_write(OUTPUT/"integrated_comparison.csv",integrated)
    csv_write(OUTPUT/"monte_carlo.csv",mc_rows)
    csv_write(OUTPUT/"convergence.csv",convergence_rows)
    csv_write(OUTPUT/"cost_components.csv",cost_rows)
    # Deterministic raw pair comparisons are compressed to keep the repository manageable.
    import gzip
    with gzip.open(OUTPUT/"two_trunk_failures.csv.gz","wt",newline="") as handle:
        writer=csv.DictWriter(handle,fieldnames=list(failure_rows[0]))
        writer.writeheader();writer.writerows(failure_rows)
    csv_write(OUTPUT/"sensitivity.csv",sensitivity_rows)
    economic=[]
    for row in integrated:
        for capex_scale,outage_scale in product((.5,1,2),(.1,1,10)):
            economic.append(dict(size=row["size"],case=row["case"],capex_scale=capex_scale,
                outage_loss_scale=outage_scale,total_5y_krw=row["capex_krw"]*capex_scale+
                5*(row["opex_year_krw"]*capex_scale+row["expected_service_loss_year_krw"]*outage_scale)))
    csv_write(OUTPUT/"cost_sensitivity.csv",economic)
    (OUTPUT/"config.json").write_text(json.dumps(dict(samples=N,seed=SEED,sizes=SIZES,prices=PRICES,
        probability_model="q=(lambda*MTTR/8760)/(1+lambda*MTTR/8760)",
        shared_shock_probability=.005,cost_basis="illustrative_KRW_RFQ",mass_24f_kg_per_km=30),indent=2)+"\n")


if __name__=="__main__":
    main()
