"""Identify capture failures and runs exposed to a preceding incomplete probe."""

import argparse
import gzip
import json
from collections import Counter
from datetime import datetime, timedelta
from pathlib import Path


def audit(root, limit=30):
    records, reasons = [], {}
    for cohort in sorted(path for path in root.glob("**/cohort-*") if path.is_dir()):
        configuration = json.loads((cohort.parent / "experiment.json").read_text())
        duration = configuration["probe_duration_s"]
        failures_file = cohort / "failed.jsonl"
        failures = ({(r["condition"], r["repetition"]): r["error"] for r in
                     map(json.loads, failures_file.read_text().splitlines())} if failures_file.exists() else {})
        stored = {}
        for file in cohort.glob("*.jsonl.gz"):
            with gzip.open(file, "rt", encoding="utf-8") as stream:
                for line in stream:
                    row = json.loads(line)
                    stored[row["token"]] = row
        actions_file = cohort / "actions.jsonl"
        if not actions_file.exists():
            continue
        plans = [row for row in map(json.loads, actions_file.read_text().splitlines()) if row["event"] == "trial"]
        clear_after = None
        for plan in plans:
            token = plan["token"]
            identity = plan["condition"], plan["repetition"]
            now = datetime.fromisoformat(plan["utc"])
            if identity in failures:
                # A failed control-plane capture may leave guest probes active until their timers expire.
                clear_after = now + timedelta(seconds=duration + 0.8)
                reasons[token] = {"condition": identity[0], "repetition": identity[1],
                                  "reason": "capture_failed", "detail": failures[identity]}
            elif token in stored:
                records.append((identity, token))
                if clear_after is not None and now < clear_after:
                    reasons[token] = {"condition": identity[0], "repetition": identity[1],
                                      "reason": "preceding_failed_probe_overlap",
                                      "detail": f"Started before clearance at {clear_after.isoformat()}"}
    counts = Counter()
    for (condition, trial), token in sorted(records):
        if token in reasons:
            continue
        if counts[condition] == limit:
            reasons[token] = {"condition": condition, "repetition": trial,
                              "reason": "spare_trial_after_quota", "detail": "First valid trials retained in order"}
        else:
            counts[condition] += 1
    return {"counts": dict(counts), "exclusions": reasons}


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("root", type=Path)
    parser.add_argument("--limit", type=int, default=30)
    args = parser.parse_args()
    result = audit(args.root, args.limit)
    (args.root / "qc_exclusions.json").write_text(json.dumps(result, indent=2) + "\n", encoding="utf-8")
    print(json.dumps(result["counts"], sort_keys=True))


if __name__ == "__main__":
    main()
