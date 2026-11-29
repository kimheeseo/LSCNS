"""Generate Clos fabrics and evaluate nominal capacity and common-spine reachability."""
from collections import Counter, defaultdict
from dataclasses import dataclass
from itertools import combinations
from math import ceil, comb, pi
import random

import networkx as nx


SIZES = [(2, 4), (2, 8), (4, 8), (4, 16), (8, 16), (8, 32), (8, 64)]
RATES = (100, 200, 400, 800, 1600)
DIAMETERS = {12: 3, 16: 4, 24: 5, 32: 6, 48: 7.5, 72: 9.5, 96: 11.5, 144: 14.12}
TRAY_AREA_MM2 = 100 * 50


@dataclass(frozen=True)
class Optic:
    name: str
    rate: int
    fiber: str
    active: int
    slots: int
    base: int
    port: str
    reach_m: int
    evidence: str
    source: str


CISCO = "https://www.cisco.com/c/en/us/products/collateral/interfaces-modules/"
CISCO_800 = CISCO + "transceiver-modules/osfp-800g-transceiver-modules-ds.html"
OPTICS = (
    Optic("400-DR4", 400, "OS2", 8, 12, 12, "MPO-12 APC", 500, "vendor datasheet",
          CISCO + "400g-qsfp-transceiver-modules-ds.html"),
    Optic("400-FR4", 400, "OS2", 2, 2, 12, "LC UPC duplex", 2000, "vendor datasheet",
          CISCO + "400g-qsfp-transceiver-modules-ds.html"),
    Optic("400-SR8", 400, "OM4", 16, 16, 16, "MPO-16 APC", 100, "vendor datasheet",
          CISCO + "transceiver-modules/datasheet-c78-743172.html"),
    Optic("800-DR8", 800, "OS2", 16, 24, 12, "2 × MPO-12 APC", 500, "vendor datasheet", CISCO_800),
    Optic("800-2FR4", 800, "OS2", 4, 4, 12, "2 × LC UPC duplex", 2000,
          "vendor 2 × 400G FR4 implementation", CISCO_800),
    Optic("800-DR4-200", 800, "OS2", 8, 12, 12, "MPO-12 APC", 500, "vendor catalog",
          "https://tlightoptics.com/productinfo/1408607.html"),
    Optic("1600-DR8", 1600, "OS2", 16, 24, 12, "2 × MPO-12 APC", 500, "vendor catalog, inquiry",
          "https://www.coherent.com/ftcf2519e1pcm.html"),
)


def fabric(spines, leaves, rate, mode):
    graph = nx.MultiGraph(mode=mode, rate_gbps=rate)
    graph.add_nodes_from((f"S{i}", {"tier": "spine"}) for i in range(1, spines + 1))
    graph.add_nodes_from((f"L{i}", {"tier": "leaf"}) for i in range(1, leaves + 1))
    per_leaf = spines if mode == "fixed_links" else max(2, ceil(spines * 400 / rate))
    for leaf in range(1, leaves + 1):
        if per_leaf < spines:
            others = [2 + (leaf - 1 + offset) % (spines - 1) for offset in range(per_leaf - 1)]
            spine_ports = [1, *others]
        else:
            spine_ports = [1 + port % spines for port in range(per_leaf)]
        copies = Counter()
        for spine in spine_ports:
            copies[spine] += 1
            suffix = f"-P{copies[spine]}" if copies[spine] > 1 else ""
            link = f"S{spine}L{leaf}{suffix}"
            graph.add_edge(f"S{spine}", f"L{leaf}", key=link, rate_gbps=rate)
    return graph


class Resilience:
    def __init__(self, graph):
        self.graph = graph
        spines = [node for node, tier in graph.nodes(data="tier") if tier == "spine"]
        self.leaves = [node for node, tier in graph.nodes(data="tier") if tier == "leaf"]
        self.spine_mask = {spine: 1 << i for i, spine in enumerate(spines)}
        self.links = {key: (spine, leaf) for spine in spines
                      for leaf in graph[spine] for key in graph[spine][leaf]}

    def measure(self, down=()):
        removed = set(down)
        masks = dict.fromkeys(self.leaves, 0)
        for key, (spine, leaf) in self.links.items():
            if key not in removed:
                masks[leaf] |= self.spine_mask[spine]
        counts = Counter(masks.values())
        pairs = sum(comb(n, 2) for mask, n in counts.items() if mask)
        pairs += sum(counts[a] * counts[b] for a, b in combinations(counts, 2) if a & b)
        return pairs, len(self.links) - len(removed)

    def reference_pairs(self, down=()):
        graph = self.graph.copy()
        for key in down:
            graph.remove_edge(*self.links[key], key=key)
        return sum(nx.has_path(graph.subgraph([a, b, *self.spine_mask]), a, b)
                   for a, b in combinations(self.leaves, 2))


def trunk_recipe(optic, fibers):
    groups = fibers // optic.base
    connector = f"{groups} × MPO-{optic.base}" if groups else ""
    if fibers == 24 and optic.base == 12:
        connector = "1 × MPO-24 (2 × 12 rows)"
    return connector, groups * optic.base, (groups * optic.base) // optic.slots


def trunk_plan(model, optic, fibers, layout, zone_size=8):
    connector, presented, per_cable = trunk_recipe(optic, fibers)
    if not per_cable:
        return []
    groups = defaultdict(list)
    for key, (spine, leaf) in model.links.items():
        zone = (int(leaf[1:]) - 1) // zone_size + 1
        group = leaf if layout == "A" else spine
        groups[zone, group].append(key)
    cables = []
    for (zone, group), links in sorted(groups.items()):
        for start in range(0, len(links), per_cable):
            cables.append({"id": f"{layout}-Z{zone}-{group}-{start // per_cable + 1}",
                           "tray": f"Z{zone}", "connector_per_end": connector,
                           "presented_fibers": presented, "links": links[start:start + per_cable]})
    return cables


def tray_groups(cables):
    trays = defaultdict(list)
    for cable in cables:
        trays[cable["tray"]].extend(cable["links"])
    return trays


def peak_tray_pct(cables, fibers):
    peak = max(Counter(cable["tray"] for cable in cables).values(), default=0)
    area = pi * DIAMETERS[fibers] ** 2 / 4
    return round(100 * peak * area / TRAY_AREA_MM2, 4)


def two_trunk_cases(cables, ceiling=64):
    count = len(cables)
    if comb(count, 2) <= ceiling:
        indices = list(combinations(range(count), 2))
    else:
        rng = random.Random(2027)
        selected = set()
        while len(selected) < ceiling:
            selected.add(tuple(sorted(rng.sample(range(count), 2))))
        indices = sorted(selected)
    return [cables[a]["links"] + cables[b]["links"] for a, b in indices]
