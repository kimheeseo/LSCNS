"""Enumerate deterministic failures and solve a directed demand-allocation LP."""

import itertools
import sys
from functools import lru_cache
from pathlib import Path

import numpy as np
from scipy.optimize import linprog

ROOT = Path(__file__).resolve().parents[2]
sys.path[:0] = [str(ROOT), str(ROOT / "failure_models")]
from topology import CAPACITY_GBPS, FABRIC, common_spines, metrics
from plans import resolve, srlg_database

LEAF_IDS = range(1, 5)
DEMAND_GBPS = 240.0
PAIRS = list(itertools.permutations(LEAF_IDS, 2))
WEIGHTS = np.array([2 if {src, dst} == {1, 3} else 1 for src, dst in PAIRS])
ARCS = [(link, direction) for link in FABRIC for direction in ("up", "down")]
LINK_COUNT = len(FABRIC)


@lru_cache(maxsize=256)
def allocation(disabled):
    """Maximize demand-weighted service, then minimize peak directed load."""
    paths = [(i, (f"S{s}L{src}", "up"), (f"S{s}L{dst}", "down"))
             for i, (src, dst) in enumerate(PAIRS) for s in common_spines(src, dst, disabled)]
    if not paths:
        return 0.0, 0.0, 0.0
    demands = np.array([[path[0] == i for path in paths] for i in range(len(PAIRS))], dtype=float)
    arcs = np.array([[arc in path[1:] for path in paths] for arc in ARCS], dtype=float)
    weights = WEIGHTS @ demands / DEMAND_GBPS
    limits = [DEMAND_GBPS] * len(PAIRS) + [CAPACITY_GBPS] * len(ARCS)
    served = linprog(-weights, A_ub=np.vstack((demands, arcs)), b_ub=limits, method="highs")
    if not served.success:
        raise RuntimeError(served.message)
    # Among weighted optima, choose the minimum-capacity-fraction allocation.
    demand_rows = np.column_stack((demands, np.zeros(len(PAIRS))))
    arc_rows = np.column_stack((arcs, np.full(len(ARCS), -CAPACITY_GBPS)))
    opt_row = np.append(-weights, 0.0)
    smoothed = linprog([0] * len(paths) + [1],
                       A_ub=np.vstack((demand_rows, arc_rows, opt_row)),
                       b_ub=[DEMAND_GBPS] * len(PAIRS) + [0.0] * len(ARCS) + [served.fun + 1e-8],
                       bounds=[(0, None)] * len(paths) + [(0, 1)], method="highs")
    if not smoothed.success:
        raise RuntimeError(smoothed.message)
    return float(-served.fun / WEIGHTS.sum()), float(smoothed.x[-1]), float(sum(smoothed.x[:-1]))


def evaluate(failed):
    all_failed = set(failed)
    disabled = tuple(sorted(all_failed & FABRIC.keys()))
    row = metrics(disabled)
    demand, peak, delivered = allocation(disabled)
    survivor_count = sum(any(common_spines(a, b, disabled) for b in LEAF_IDS if a != b) for a in LEAF_IDS)
    for leaf in LEAF_IDS:
        row[f"leaf_{leaf}_uplink_Gbps"] = CAPACITY_GBPS * sum(f"S{s}L{leaf}" not in disabled for s in (1, 2))
    return {**row, "logical_links_failed": len(all_failed), "isolated_servers": 4 - survivor_count,
            "network_connectivity_ratio": row["direct_two_hop_pairs"] / 6,
            "network_survivability_ratio": survivor_count / 4,
            "residual_capacity_ratio": row["remaining_uplink_Gbps"] / (LINK_COUNT * CAPACITY_GBPS),
            "traffic_demand_satisfaction_ratio": delivered / (DEMAND_GBPS * len(PAIRS)),
            "weighted_service_ratio": demand, "peak_directed_link_utilization": peak}


def deterministic(case):
    """All modeled locations and unique logical outcomes for F09."""
    database = srlg_database(case)
    yield "BASE", "none", []
    for scenario, prefix in (("F01", "LINK:"), ("F02", "CABLE:"), ("F04", "TRAY:"),
                              ("F05", "PANEL:"), ("F06", "SWITCH:Spine"),
                              ("F07", "SWITCH:Leaf"), ("F08", "TRANSCEIVER:")):
        if scenario == "F02" and case == "C":
            continue
        for key in database:
            if key.startswith(prefix):
                yield scenario, key, database[key]
    if case != "C":
        for first, second in itertools.combinations(sorted(k for k in database if k.startswith("CABLE:")), 2):
            yield "F03", f"{first}+{second}", sorted(set(database[first]) | set(database[second]))
    for count in range(2, LINK_COUNT + 1):
        for subset in itertools.combinations(sorted(FABRIC), count):
            yield "F09", "+".join(subset), list(subset)
    for link in FABRIC:
        for loss in (0.9, 1.1, 2.1):
            plan = resolve(case, "F10", [link], extra_db=loss)
            yield "F10", f"{link}+{loss:.1f}dB", plan["fabric_links"]


def all_cases():
    return [
        {"result_type": "analytical", "case": case, "scenario": event, "resource": resource,
         "failed_ids": "|".join(sorted(failed)), **evaluate(failed)}
        for case in "ABC" for event, resource, failed in deterministic(case)
    ]


def survivability_by_count():
    values = []
    for count in range(LINK_COUNT + 1):
        states = [evaluate(subset) for subset in itertools.combinations(sorted(FABRIC), count)]
        values.append({
            "failed_links": count, "subset_count": len(states),
            "probability_all_pairs": float(np.mean([s["direct_two_hop_pairs"] == 6 for s in states])),
            "mean_connectivity_ratio": float(np.mean([s["network_connectivity_ratio"] for s in states])),
            "worst_connectivity_ratio": min(s["network_connectivity_ratio"] for s in states),
            "mean_surviving_host_ratio": float(np.mean([s["network_survivability_ratio"] for s in states])),
        })
    return values


def risk_sensitivity():
    rows = []
    for case in "ABC":
        # Mutually exclusive one-event mixture. Segment IDs alias trays in this lab.
        risks = [evaluate(failed) for key, failed in srlg_database(case).items()
                 if key.startswith(("CABLE:", "TRAY:", "PANEL:"))]
        for probability in (0.0001, 0.001, 0.01, 0.05, 0.10):
            rows.append({
                "case": case, "assumed_probability_any_fault": probability, "equiprobable_resources": len(risks),
                "all_pairs_time_probability": 1 - probability * np.mean([s["direct_two_hop_pairs"] != 6 for s in risks]),
                "expected_connectivity_ratio": 1 - probability * np.mean([1 - s["network_connectivity_ratio"] for s in risks]),
                "expected_lost_nominal_Gbps": probability * np.mean([LINK_COUNT * CAPACITY_GBPS - s["remaining_uplink_Gbps"] for s in risks]),
                "expected_weighted_service_loss": probability * np.mean([1 - s["weighted_service_ratio"] for s in risks]),
            })
    return rows
