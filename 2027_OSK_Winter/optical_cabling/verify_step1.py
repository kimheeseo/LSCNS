"""Trace modeled MPO end-to-end polarity and calculate DR4 channel loss."""

import argparse
import csv
import json
from pathlib import Path

HERE = Path(__file__).resolve().parent
MODEL = HERE / "model.json"
LIMIT_DB = 3.0
MAX_REACH_M = 500
ATTENUATION_DB_PER_KM = 0.40
TX = set(range(1, 5))
RX = set(range(9, 13))


def trace_position(position, bank, direct):
    """Return the ordered connector positions from Spine to Leaf."""
    if direct:
        return position, 13 - position
    a_side = (bank, position)
    b_side = a_side  # row-preserving trunk and adapters
    return position, a_side, b_side, 13 - b_side[1]


def verify(model):
    channel_rows, lane_rows = [], []
    for case, inventory in model["cases"].items():
        wires = {(wire["cable_id"], wire["logical_link_id"], wire["spine_mpo_position"]): wire
                 for wire in inventory["fibers"]}
        seen = set()
        for cable in inventory["cables"]:
            pairs = 2 if case == "C" else 4
            length = cable["length_m"] + 2 * cable["fan_out_leg_m"]
            for bank, link in enumerate(cable["links"], 1):
                fiber_loss = length / 1000 * ATTENUATION_DB_PER_KM
                for scenario, loss_per_pair in (("design", 0.50), ("stress", 0.75)):
                    loss = pairs * loss_per_pair + fiber_loss
                    channel_rows.append({
                        "case": case, "cable": cable["id"], "link": link, "scenario": scenario,
                        "length_m": length, "mated_pairs": pairs, "loss_per_pair_db": loss_per_pair,
                        "fiber_loss_db": f"{fiber_loss:.4f}", "channel_loss_db": f"{loss:.4f}",
                        "margin_db": f"{LIMIT_DB - loss:.4f}",
                        "status": "PASS" if length <= MAX_REACH_M and loss <= LIMIT_DB else "FAIL",
                    })
                for position in range(1, 13):
                    trace = trace_position(position, bank, case == "C")
                    leaf = trace[-1]
                    wire = wires[(cable["id"], link, position)]
                    seen.add(wire["fiber_id"])
                    active = position in TX | RX
                    direction = "Spine→Leaf" if position in TX else "Leaf→Spine" if position in RX else ""
                    internal = [f"R{row}P{pin}" for row, pin in trace[1:-1]]
                    matches = (
                        leaf == wire["leaf_mpo_position"] and active == wire["active"]
                        and wire["direction"] == direction
                        and ((position in TX) == (leaf in RX))
                        and ((position in RX) == (leaf in TX))
                        and ((wire["trunk_a_position"], wire["trunk_b_position"]) ==
                             (tuple(internal) if internal else (position, leaf)))
                        and wire["lane"] == (min(position, leaf) if active else "")
                    )
                    if not matches:
                        raise ValueError(f"Incorrect polarity for {case}/{link}/{position}: {wire}")
                    if active:
                        lane_rows.append({
                            "case": case, "cable": cable["id"], "link": link,
                            "direction": direction, "spine_pin": position,
                            "internal_pins": "|".join(internal), "leaf_pin": leaf, "status": "PASS",
                        })
        if len(seen) != len(inventory["fibers"]) or len(wires) != len(inventory["fibers"]):
            raise ValueError(f"Duplicate or orphan fiber in Case {case}")
    return channel_rows, lane_rows


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--output", type=Path, default=HERE.parent / "data" / "theoretical")
    args = parser.parse_args()
    args.output.mkdir(parents=True, exist_ok=True)
    rows = verify(json.loads(MODEL.read_text(encoding="utf-8")))
    for name, values in zip(("dr4_channel_budget.csv", "mpo_active_polarity.csv"), rows):
        with (args.output / name).open("w", newline="", encoding="utf-8") as output:
            writer = csv.DictWriter(output, fieldnames=list(values[0]))
            writer.writeheader()
            writer.writerows(values)
    print(f"Polarity: {len(rows[1])} active paths passed across A/B/C")
    print("Budget: evaluated", len(rows[0]), "link/scenario rows")


if __name__ == "__main__":
    main()
