"""Resolve physical fault targets against the project's canonical topology."""

import argparse
import json
import random
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
from lab import LINKS, write_json
from topology import FABRIC, LEAVES, SPINES, cable_data, risk_data
from optical import Lane

HERE = Path(__file__).resolve().parent
SCENARIOS = json.loads((HERE / "scenarios.json").read_text(encoding="utf-8"))


def srlg_database(case):
    cables = cable_data(case)
    result = risk_data(cables)
    for link, (spine, spine_port, leaf, leaf_port, _) in FABRIC.items():
        result[f"LINK:{link}"] = [link]
        result[f"TRANSCEIVER:{spine}:eth{spine_port}"] = [link]
        result[f"TRANSCEIVER:{leaf}:eth{leaf_port}"] = [link]
    for node in SPINES + LEAVES:
        result[f"SWITCH:{node}"] = sorted(key for key, spec in LINKS.items() if node in (spec[0], spec[2]))
    return dict(sorted(result.items()))


def resolve_srlgs(case, keys):
    resources = srlg_database(case)
    failed = set()
    switches = set()
    if not keys or len(keys) != len(set(keys)):
        raise ValueError("Select one or more distinct SRLG keys")
    for key in keys:
        if key not in resources:
            raise ValueError(f"Unknown SRLG key {key} in Case {case}")
        failed.update(resources[key])
        if key.startswith("SWITCH:"):
            switches.add(key.split(":", 1)[1])
    return {"case": case, "scenario": "SRLG", "label": "복합 SRLG", "targets": list(keys),
            "fabric_links": sorted(failed & FABRIC.keys()), "access_links": sorted(failed - FABRIC.keys()),
            "nodes": sorted(switches), "seed": None, "optics": {}}


def resolve(case, scenario, targets=None, seed=None, count=None,
            extra_db=None, connector_db=0.50, splice_count=0, bend_db=0.0):
    spec = SCENARIOS[scenario]
    targets = list(spec["targets"] if targets is None else targets)
    kind = spec["kind"]
    resources = srlg_database(case)
    failed, nodes, optics = set(), [], {}
    if len(targets) != len(set(targets)):
        raise ValueError("Duplicate targets")
    if kind == "random":
        count = spec["count"] if count is None else count
        seed = spec["seed"] if seed is None else seed
        if targets or not 2 <= count <= len(FABRIC):
            raise ValueError("F09 selects 2–8 unique fabric links from a seed")
        targets = sorted(random.Random(seed).sample(sorted(FABRIC), count))
        failed.update(targets)
    elif kind == "optical":
        if not targets or any(link not in FABRIC for link in targets):
            raise ValueError("F10 requires known fabric links")
        by_link = {link: cable for cable in cable_data(case) for link in cable["links"]}
        for link in targets:
            cable = by_link[link]
            lane = Lane(cable["length_m"] + 2 * cable["fan_out_leg_m"], 2 if case == "C" else 4,
                        connector_db=connector_db, splice_count=splice_count, bend_db=bend_db,
                        extra_db=spec["extra_db"] if extra_db is None else extra_db)
            optics[link] = lane.evaluate()
            if not optics[link]["passing"]:
                failed.add(link)
    else:
        expected = 2 if scenario == "F03" else 1
        if len(targets) != expected:
            raise ValueError(f"{scenario} requires {expected} target(s)")
        prefix = {"link": "LINK", "trunk": "CABLE", "tray": "TRAY", "panel": "PANEL",
                  "switch": "SWITCH", "transceiver": "TRANSCEIVER"}[kind]
        for target in targets:
            key = f"{prefix}:{target}"
            if key not in resources:
                raise ValueError(f"Unknown target {target} in Case {case}")
            if (scenario == "F06" and target not in SPINES) or (scenario == "F07" and target not in LEAVES):
                raise ValueError("Wrong switch tier for scenario")
            if scenario in ("F02", "F03") and case == "C":
                raise ValueError("Case C has direct cables and no shared MPO trunks")
            failed.update(resources[key])
        if kind == "switch":
            nodes = targets
    return {"case": case, "scenario": scenario, "label": spec["label"], "targets": targets,
            "fabric_links": sorted(failed & FABRIC.keys()), "access_links": sorted(failed - FABRIC.keys()),
            "nodes": nodes, "seed": seed if kind == "random" else None, "optics": optics}


def export(output):
    database = {case: srlg_database(case) for case in "ABC"}
    previews = {}
    for case in "ABC":
        previews[case] = {}
        for scenario in SCENARIOS:
            if case == "C" and scenario in ("F02", "F03", "F05"):
                continue
            previews[case][scenario] = resolve(case, scenario)
        previews[case]["F10-control"] = {
            **resolve(case, "F10", extra_db=0.9), "label": "광손실 한도 이내",
        }
    write_json(output / "srlg.json", database)
    write_json(output / "preview.json", previews)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--output", type=Path, default=HERE)
    args = parser.parse_args()
    args.output.mkdir(parents=True, exist_ok=True)
    export(args.output)


if __name__ == "__main__":
    main()
