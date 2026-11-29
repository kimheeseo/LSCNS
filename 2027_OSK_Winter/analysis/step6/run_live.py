"""Inject Case D resources, using its exported link membership in the S01 GNS3 lab."""
import argparse
from collections import defaultdict
import json
from pathlib import Path
import sys

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT / "gns3/step3"))
from run_faults import cohort, write_csv


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--server", default="http://127.0.0.1:13080")
    parser.add_argument("--images", type=Path, required=True)
    parser.add_argument("--qemu", type=Path, required=True)
    parser.add_argument("--output", type=Path, required=True)
    args = parser.parse_args()
    args.name, args.hold, args.start_delay = "MPO-Step6-D", 9.0, 0.25
    args.output.mkdir(parents=True)
    data = json.loads((ROOT / "results/step6/case_d_s01.json").read_text())
    groups = defaultdict(set)
    groups["CABLE-T1"].update(data["cables"][0]["links"])
    for cable in data["cables"]:
        for resource in cable["segments"]:
            if resource.startswith(("BACKBONE-", "PANEL-")):
                groups[resource].update(cable["links"])
    plans = []
    for resource, links in groups.items():
        plan = dict(case="D", scenario="SRLG", label=resource, targets=[resource],
                    fabric_links=sorted(links), access_links=[], nodes=[], seed=None, optics={})
        plans.append((resource, plan))
    rows = cohort(args, True, plans, args.output / "carrier")
    write_csv(args.output / "summary.csv", rows)


if __name__ == "__main__":
    main()
