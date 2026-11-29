"""Generate reproducible STEP 5 tables or export one fabric and its cable plan."""
import argparse
import csv
from dataclasses import asdict
from itertools import groupby, product
import json
from math import ceil, comb
from pathlib import Path


from model import (DIAMETERS, OPTICS, RATES, SIZES, Resilience, fabric,
                   peak_tray_pct, tray_groups, trunk_plan, trunk_recipe, two_trunk_cases)


ROOT = Path(__file__).resolve().parents[2]


def write_csv(path, rows):
    with path.open("w", encoding="utf-8", newline="") as handle:
        writer = csv.DictWriter(handle, fieldnames=list(rows[0]))
        writer.writeheader()
        writer.writerows(rows)


def read_csv(path):
    with path.open(encoding="utf-8", newline="") as handle:
        return list(csv.DictReader(handle))


def size_options():
    return [(f"S{i:02}", spines, leaves) for i, (spines, leaves) in enumerate(SIZES, 1)]


def speed_rows():
    for (size, spines, leaves), rate, mode in product(size_options(), RATES, ("fixed_links", "fixed_target")):
        target = spines * leaves * 400
        model = Resilience(fabric(spines, leaves, rate, mode))
        count = len(model.links)
        spine_ports = [model.graph.degree(spine) for spine in model.spine_mask]
        spine_outages = [model.measure([key for key, (s, _) in model.links.items() if s == spine])[0]
                         for spine in model.spine_mask]
        yield dict(size=size, rate_gbps=rate, mode=mode, spines=spines, leaves=leaves,
                   links=count, optic_modules=2 * count, leaf_uplink_ports=count // leaves,
                   min_spine_ports=min(spine_ports), max_spine_ports=max(spine_ports),
                   baseline_target_gbps=target, scalar_target_min_links=ceil(target / rate),
                   nominal_gbps=count * rate, delta_to_target_gbps=(count * rate) - target,
                   pairs_normal=model.measure()[0], pairs_worst_single_spine=min(spine_outages),
                   pairs_total=comb(leaves, 2))


def outage_stats(model, cases, rate, scope):
    scores = [model.measure(down) for down in cases]
    total = comb(len(model.leaves), 2)
    return dict(scope=scope, evaluated_cases=len(scores),
                pair_min=min(pairs for pairs, _ in scores),
                pair_mean=round(sum(pairs for pairs, _ in scores) / len(scores), 6),
                pair_total=total,
                full_pair_cases=sum(pairs == total for pairs, _ in scores),
                min_residual_gbps=min(links for _, links in scores) * rate,
                max_links_lost=len(model.links) - min(links for _, links in scores))


def comparison_rows():
    for (size, spines, leaves), optic in product(size_options(), OPTICS):
        model = Resilience(fabric(spines, leaves, optic.rate, "fixed_links"))
        equipment = dict(size=size, optic=optic.name, spines=spines, leaves=leaves,
                         switches=spines + leaves, links=len(model.links),
                         optic_modules=2 * len(model.links), nominal_gbps=len(model.links) * optic.rate)
        for fibers, layout in product(DIAMETERS, ("A", "B")):
            cables = trunk_plan(model, optic, fibers, layout)
            if not cables:
                continue
            count = len(cables)
            active = len(model.links) * optic.active
            common = dict(size=size, optic=optic.name, fibers=fibers, layout=layout)
            yield "bom", dict(**equipment, fibers=fibers, layout=layout, trunks=count,
                              active_fibers=active, installed_fibers=count * fibers,
                              unused_fibers=count * fibers - active,
                              parked_fibers=sum(fibers - cable["presented_fibers"] for cable in cables),
                              utilization_pct=round(100 * active / (count * fibers), 4),
                              trays=len(tray_groups(cables)), peak_tray_pct=peak_tray_pct(cables, fibers))
            cable_pairs = two_trunk_cases(cables)
            outages = [
                ("single_trunk_all", [cable["links"] for cable in cables]),
                ("single_tray_all", list(tray_groups(cables).values())),
                ("two_trunks_all" if len(cable_pairs) == comb(count, 2) else "two_trunks_sample", cable_pairs),
            ]
            for scope, cases in outages:
                if cases:
                    yield "failure", dict(**common, **outage_stats(model, cases, optic.rate, scope))


def cross_validation(live_path):
    model = Resilience(fabric(2, 4, 400, "fixed_links"))
    trial_groups = {condition: list(rows) for condition, rows in groupby(
        sorted(read_csv(ROOT / "results/step4/trials.csv"), key=lambda row: row["condition"]),
        key=lambda row: row["condition"])}
    conditions = {"carrier/A-T1": "A_F02", "carrier/B-T1": "B_F02",
                  "carrier/B-WEST": "B_F04", "carrier/C-C-S1L1": "C_DIRECT"}
    columns = []
    live_rows = read_csv(live_path)
    if {row["run"] for row in live_rows} != conditions.keys() or len(live_rows) != len(conditions):
        raise ValueError("Incomplete or duplicate S01 live cohort")
    for live in live_rows:
        down = live["fabric_links"].split("|")
        pairs, links = model.measure(down)
        reference = model.reference_pairs(down)
        trials = trial_groups[conditions[live["run"]]]
        matched = sum(set(row["links_disabled"].split("|")) == set(down)
                      and int(row["connected_pairs_steady"]) == pairs for row in trials)
        observed_fault = int(live["reachable_pairs_during"])
        observed_restored = int(live["reachable_pairs_after"])
        if not (pairs == reference == observed_fault and observed_restored == model.measure()[0]
                and len(trials) == matched == 30):
            raise ValueError(f"S01 cross-validation failed: {live['run']}")
        columns.append(dict(run=live["run"], disabled_links=live["fabric_links"],
                            graph_pairs=pairs, networkx_reference_pairs=reference,
                            live_gns3_pairs=observed_fault, live_after_restore_pairs=observed_restored,
                            step4_trials=len(trials), step4_matched=matched,
                            nominal_residual_gbps=links * 400))
    return columns


def build_tables(output, live):
    output.mkdir(parents=True, exist_ok=True)
    results = {"bom": [], "failure": []}
    for category, row in comparison_rows():
        results[category].append(row)
    write_csv(output / "speed_capacity.csv", list(speed_rows()))
    write_csv(output / "optical_interfaces.csv", [asdict(optic) for optic in OPTICS])
    recipes = []
    for optic, (fibers, diameter) in product(OPTICS, DIAMETERS.items()):
        connector, presented, ports = trunk_recipe(optic, fibers)
        recipes.append(dict(optic=optic.name, cable_fibers=fibers, connector_per_end=connector,
                            presented_fibers=presented, max_links_per_cable=ports,
                            supported=bool(ports), diameter_mm=diameter))
    write_csv(output / "trunk_profiles.csv", recipes)
    write_csv(output / "fiber_tray_bom.csv", results["bom"])
    write_csv(output / "failure_resilience.csv", results["failure"])
    write_csv(output / "cross_validation.csv", cross_validation(live))


def export_topology(args):
    _, spines, leaves = next(option for option in size_options() if option[0] == args.size)
    optic = next(optic for optic in OPTICS if optic.name == args.optic)
    graph = fabric(spines, leaves, optic.rate, args.mode)
    cables = trunk_plan(Resilience(graph), optic, args.fibers, args.layout)
    if not cables:
        raise ValueError("The selected trunk cannot carry the selected optic under the modeled connector recipe")
    for index in range(1, args.super_spines + 1):
        node = f"SS{index}"
        graph.add_node(node, tier="super-spine")
        for spine in range(1, spines + 1):
            graph.add_edge(node, f"S{spine}", key=f"SS{index}S{spine}", rate_gbps=optic.rate)
    payload = dict(size=args.size, optic=optic.name, rate_gbps=optic.rate, mode=args.mode,
                   nodes=[{"id": node, "tier": tier} for node, tier in graph.nodes(data="tier")],
                   links=[{"id": key, "from": u, "to": v, **data}
                          for u, v, key, data in graph.edges(keys=True, data=True)],
                   cables=cables, cable_fibers=args.fibers, layout=args.layout,
                   cable_scope="leaf-spine")
    args.output.parent.mkdir(parents=True, exist_ok=True)
    args.output.write_text(json.dumps(payload, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    commands = parser.add_subparsers(dest="command", required=True)
    tables = commands.add_parser("tables")
    tables.add_argument("--output", type=Path, default=ROOT / "results/step5")
    tables.add_argument("--live", type=Path, default=ROOT / "results/step5/live_gns3/summary.csv")
    topology = commands.add_parser("topology")
    topology.add_argument("--size", choices=[size for size, _, _ in size_options()], required=True)
    topology.add_argument("--optic", choices=[optic.name for optic in OPTICS], default="400-DR4")
    topology.add_argument("--fibers", choices=DIAMETERS, type=int, default=24)
    topology.add_argument("--layout", choices=("A", "B"), default="B")
    topology.add_argument("--mode", choices=("fixed_links", "fixed_target"), default="fixed_links")
    topology.add_argument("--super-spines", type=int, choices=range(33), default=0)
    topology.add_argument("--output", type=Path, required=True)
    args = parser.parse_args()
    if args.command == "tables":
        build_tables(args.output, args.live)
    else:
        export_topology(args)


if __name__ == "__main__":
    main()
