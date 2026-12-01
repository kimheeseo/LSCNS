"""Canonical topology and assumed passive OS2 cabling for the Step 1 lab."""

from collections import defaultdict
from itertools import combinations

SPINES = [f"Spine-{i}" for i in (1, 2)]
LEAVES = [f"Leaf-{i}" for i in range(1, 5)]
HOSTS = [f"Host-{i}" for i in range(1, 5)]
CAPACITY_GBPS = 400
FABRIC = {
    f"S{s}L{l}": (f"Spine-{s}", l - 1, f"Leaf-{l}", s - 1, f"10.{s}.{l}.0/30")
    for s in (1, 2) for l in range(1, 5)
}
ACCESS = {f"ACCESS{i}": (f"Leaf-{i}", 2, f"Host-{i}", 0, f"192.168.{i}.0/24")
          for i in range(1, 5)}
PLACEMENT = {
    "A": {f"T{i}": [f"S1L{i}", f"S2L{i}"] for i in range(1, 5)},
    "B": {"T1": ["S1L1", "S1L2"], "T2": ["S2L1", "S2L2"],
          "T3": ["S1L3", "S1L4"], "T4": ["S2L3", "S2L4"]},
}
# Segment dimensions describe the assumed study floor, not on-site measurements.
SEGMENTS = {
    "WEST": {"tray": "TRAY-W", "length_m": 30},
    "W1": {"tray": "TRAY-W1", "length_m": 20},
    "W2": {"tray": "TRAY-W2", "length_m": 20},
    "E1": {"tray": "TRAY-E1", "length_m": 65},
    "E2": {"tray": "TRAY-E2", "length_m": 65},
}
SLOTS = {
    "T1": (["WEST", "W1"], ["PP-SW", "PP-LW"]),
    "T2": (["WEST", "W2"], ["PP-SW", "PP-LW"]),
    "T3": (["E1"], ["PP-SE1", "PP-LE1"]),
    "T4": (["E2"], ["PP-SE2", "PP-LE2"]),
}
ACTIVE_POSITIONS = (1, 2, 3, 4, 9, 10, 11, 12)
COLORS = ("#065dbb", "#08774f", "#95580b", "#7650ab",
          "#00717c", "#a53b77", "#42427d", "#4c611e")


def cable_data(case):
    if case not in ("A", "B", "C"):
        raise ValueError("Step 1 implements cases A, B and C")
    placements = [(key, key, links) for key, links in PLACEMENT.get(case, {}).items()]
    if case == "C":
        placements = [(f"C-{link}", slot, [link])
                      for slot, links in PLACEMENT["B"].items() for link in links]
    cables = []
    for index, (key, slot, links) in enumerate(placements):
        direct = case == "C"
        segments, panels = SLOTS[slot]
        trays = [SEGMENTS[segment]["tray"] for segment in segments]
        cables.append({
            "id": key, "links": links, "segments": segments,
            "trays": trays, "panels": [] if direct else panels, "color": COLORS[index],
            "fiber_type": "OS2 SMF", "fiber_count": 12 if direct else 24,
            "active_fibers": 8 * len(links), "inactive_fibers": 4 * len(links),
            "length_m": sum(SEGMENTS[segment]["length_m"] for segment in segments),
            "outer_diameter_mm_assumed": 3.0 if direct else 5.0,
            "connector": "MPO-12 APC" if direct else "MPO-24 APC, 2 rows",
            "polarity": "end-to-end p -> 13-p" if direct else "straight by row; B fan-out reverses per row",
            "fan_out_a": "" if direct else f"{key}-FO-A",
            "fan_out_b": "" if direct else f"{key}-FO-B",
            "fan_out_leg_m": 0 if direct else 3,
        })
    return cables


def fiber_data(cables):
    for cable in cables:
        for bank, link in enumerate(cable["links"], 1):
            spine, sp, leaf, lp, _ = FABRIC[link]
            for left in range(1, 13):
                right = 13 - left
                active = left in ACTIVE_POSITIONS
                direction = "Spine→Leaf" if left <= 4 else "Leaf→Spine" if left >= 9 else ""
                yield {
                    "fiber_id": f'{cable["id"]}-F{(bank - 1) * 12 + left:02}',
                    "cable_id": cable["id"], "logical_link_id": link, "active": active,
                    "trunk_a_position": f"R{bank}P{left}" if len(cable["links"]) == 2 else left,
                    "trunk_b_position": f"R{bank}P{left}" if len(cable["links"]) == 2 else right,
                    "spine_txvr": f"{spine}:P{sp + 1}", "spine_mpo_position": left,
                    "leaf_txvr": f"{leaf}:P{lp + 1}", "leaf_mpo_position": right,
                    "direction": direction, "lane": min(left, right) if active else "",
                }


def risk_data(cables):
    groups = defaultdict(set)
    for cable in cables:
        resources = [("CABLE", cable["id"])]
        resources += [("SEGMENT", key) for key in cable["segments"]]
        resources += [("TRAY", key) for key in cable["trays"]]
        resources += [("PANEL", key) for key in cable["panels"]]
        for kind, key in resources:
            groups[f"{kind}:{key}"].update(cable["links"])
    return {key: sorted(links) for key, links in sorted(groups.items())}


def common_spines(first, second, failed=()):
    return [s for s in (1, 2) if {f"S{s}L{first}", f"S{s}L{second}"}.isdisjoint(failed)]


def metrics(failed):
    failed = set(failed)
    available = {i: {s for s in (1, 2) if f"S{s}L{i}" not in failed}
                 for i in range(1, 5)}
    pairs = list(combinations(available, 2))
    # Graph connectivity can include a transit Leaf. The lab's two-hop path
    # metric does not assume that a Leaf forwards traffic between spines.
    spines_connected = any(len(spines) == 2 for spines in available.values())
    direct = sum(bool(common_spines(i, j, failed)) for i, j in pairs)
    reachable = sum(bool(available[i] & available[j]) or
                    bool(spines_connected and available[i] and available[j]) for i, j in pairs)
    return {
        "failed_links": len(failed),
        "remaining_uplink_Gbps": CAPACITY_GBPS * (len(FABRIC) - len(failed)),
        "min_leaf_uplink_Gbps": CAPACITY_GBPS * min(map(len, available.values())),
        "isolated_leaves": sum(not links for links in available.values()),
        "graph_reachable_pairs": reachable, "direct_two_hop_pairs": direct,
    }
