"""Replay the S01 cross-validation cohort on an existing GNS3 server."""
import argparse
from pathlib import Path
import sys

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT / "gns3/step3"))
from run_faults import cohort, resolve, write_csv


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--server", default="http://127.0.0.1:13080")
    parser.add_argument("--images", type=Path, required=True)
    parser.add_argument("--qemu", type=Path, required=True)
    parser.add_argument("--output", type=Path, required=True)
    args = parser.parse_args()
    args.name = "MPO-Step5-S01"
    args.hold = 9.0
    args.start_delay = 0.25
    args.output.mkdir(parents=True)
    plans = [
        ("A-T1", resolve("A", "F02")),
        ("B-T1", resolve("B", "F02")),
        ("B-WEST", resolve("B", "F04")),
        ("C-C-S1L1", resolve("C", "F01", ["S1L1"])),
    ]
    rows = cohort(args, True, plans, args.output / "carrier")
    write_csv(args.output / "summary.csv", rows)


if __name__ == "__main__":
    main()
