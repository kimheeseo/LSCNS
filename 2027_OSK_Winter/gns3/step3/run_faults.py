"""Inject and restore faults in a newly created GNS3 QEMU lab."""

import argparse
import itertools
import json
import math
import re
import sys
import time
from datetime import datetime, timezone
from pathlib import Path
from uuid import uuid4

ROOT = Path(__file__).resolve().parents[2]
sys.path[:0] = [str(ROOT / "gns3/step2"), str(ROOT / "failure_models")]
from lab_runtime import API, Console, create_project, parallel, write_json
from lab import write_csv
from measure import ROUTERS, check_peers
from plans import SCENARIOS, resolve, resolve_srlgs
from topology import FABRIC, HOSTS, common_spines

PAIR_GROUPS = {i: range(i + 1, 5) for i in (1, 2, 3)}
EXPECTED_PEERS = {
    key: {(spine, subnet.replace(".0/30", ".2")), (leaf, subnet.replace(".0/30", ".1"))}
    for key, (spine, _, leaf, _, subnet) in FABRIC.items()
}


def active_peers(snapshot):
    return {(name, peer) for name, router in snapshot.items()
            for peer, state in router["peers"].items() if state == "Established"}


def expected_peers(disabled):
    return set().union(*(neighbors for key, neighbors in EXPECTED_PEERS.items() if key not in disabled))


def expected_pairs(disabled):
    return [f"{a}-{b}" for a, b in itertools.combinations(range(1, 5), 2)
            if common_spines(a, b, disabled)]


class Run:
    def __init__(self, api, prefix, nodes, links, consoles, output, plan, carrier):
        self.api, self.prefix, self.nodes, self.links = api, prefix, nodes, links
        self.consoles, self.output, self.plan, self.carrier = consoles, output, plan, carrier
        self.zero = time.monotonic()
        self.touched = []
        self.file = output / "events.jsonl"

    def now(self):
        return round(time.monotonic() - self.zero, 6)

    def log(self, event, **fields):
        data = {"event": event, "elapsed_s": self.now(), "utc": datetime.now(timezone.utc).isoformat(), **fields}
        with self.file.open("a", encoding="utf-8") as stream:
            stream.write(json.dumps(data, ensure_ascii=False) + "\n")
        return data["elapsed_s"]

    def set_resource(self, kind, key, active):
        if kind == "switch":
            if active:
                console = self.consoles.pop(key, None)
                if console:
                    console.close()
            path = f'{self.prefix}/nodes/{self.nodes[key]["node_id"]}'
            response = self.api.call("POST", f'{path}/{"stop" if active else "start"}')
            expected = "stopped" if active else "started"
            deadline = time.monotonic() + 10
            # GNS3's controller updates node status from compute notifications.
            while response["status"] != expected:
                if time.monotonic() >= deadline:
                    raise RuntimeError(f"{key}: GNS3 expected {expected}, got {response['status']}")
                time.sleep(0.15)
                response = self.api.call("GET", path)
        else:
            response = self.api.call("PUT", f"{self.prefix}/links/{self.links[key]}", {"suspend": active})
            if response["suspend"] is not active:
                raise RuntimeError(f"{key}: suspend readback did not match {active}")
        return {"status": response["status"]} if kind == "switch" else {"suspend": response["suspend"]}

    def apply(self):
        actions = [("switch", key) for key in self.plan["nodes"]]
        actions += [("link", key) for key in self.plan["fabric_links"] if self.direct_link_action(key)]
        for kind, key in actions:
            self.touched.append((kind, key))
            self.log("inject_request", kind=kind, target=key)
            state = self.set_resource(kind, key, True)
            self.log("inject_ack", kind=kind, target=key, **state)

    def restore(self):
        errors = []
        for kind, key in reversed(self.touched):
            try:
                self.log("restore_request", kind=kind, target=key)
                state = self.set_resource(kind, key, False)
                self.log("restore_ack", kind=kind, target=key, **state)
            except Exception as error:
                self.log("restore_error", kind=kind, target=key, error=str(error))
                errors.append(f"{key}: {error}")
        if errors:
            raise RuntimeError("; ".join(errors))
        for kind, key in self.touched:
            if kind == "switch":
                self.consoles[key] = Console(self.nodes[key]).open()
        self.touched.clear()

    def routers(self, phase):
        def collect(name):
            text = self.consoles[name].run(
                "/sbin/ip -j link show; printf '\\nMPO_SPLIT\\n'; "
                "VTYSH_PAGER=cat vtysh -c 'show bgp ipv4 unicast summary json'"
            )
            interfaces, peers = [json.loads(segment) for segment in text.split("MPO_SPLIT")]
            return {"seen_s": self.now(),
                    "interfaces": {item["ifname"]: {"admin_up": "UP" in item["flags"],
                                                   "carrier_up": "LOWER_UP" in item["flags"]}
                                   for item in interfaces if item["ifname"].startswith("eth")},
                    "peers": {peer: status["state"] for peer, status in peers.get("peers", {}).items()}}
        snapshot = parallel([name for name in ROUTERS if name in self.consoles], collect)
        at = self.log("router_sample", phase=phase, routers=snapshot)
        return at, snapshot

    def pings(self, phase, expected):
        def collect(source):
            result = {}
            for target in PAIR_GROUPS[source]:
                started = self.now()
                out = self.consoles[f"Host-{source}"].run(
                    f"ping -c 1 -W 1 192.168.{target}.10", check=False, timeout=8
                )
                success = bool(re.search(r"1 packets transmitted, 1 (?:packets )?received", out))
                result[f"{source}-{target}"] = {
                    "started_s": started, "finished_s": self.now(), "success": success, "stdout": out,
                }
            return result
        pairs = {pair: data for result in parallel(PAIR_GROUPS, collect).values()
                 for pair, data in result.items()}
        actual = sorted(pair for pair, data in pairs.items() if data["success"])
        at = self.log("ping_sample", phase=phase, observed=actual, expected=expected, probes=pairs)
        return at, actual

    def wait_pings(self, phase, expected, deadline):
        while True:
            at, actual = self.pings(phase, expected)
            if actual == expected:
                return at
            if self.now() >= deadline:
                raise RuntimeError(f"{phase}: expected reachable {expected}; observed {actual}")
            time.sleep(0.25)

    def wait_peers(self, phase, disabled, deadline):
        target = expected_peers(disabled)
        while True:
            at, snapshot = self.routers(phase)
            if active_peers(snapshot) == target:
                return at, snapshot
            if self.now() >= deadline:
                raise RuntimeError(f"{phase}: BGP peer state did not match {sorted(target)}")
            time.sleep(0.25)

    def direct_link_action(self, link):
        spine, _, leaf, _, _ = FABRIC[link]
        return not set(self.plan["nodes"]).intersection((spine, leaf))

    def carrier_matches(self, snapshot):
        for link in self.plan["fabric_links"]:
            if not self.direct_link_action(link):
                continue
            spine, sp, leaf, lp, _ = FABRIC[link]
            for name, adapter in ((spine, sp), (leaf, lp)):
                state = snapshot[name]["interfaces"][f"eth{adapter}"]
                if state != {"admin_up": True, "carrier_up": not self.carrier}:
                    return False
        return True

    def wait_fault(self, deadline):
        target = expected_peers(self.plan["fabric_links"])
        peer_at = carrier_at = None
        phase = "immediate"
        while True:
            at, snapshot = self.routers(phase)
            if carrier_at is None and self.carrier_matches(snapshot):
                carrier_at = at
            if peer_at is None and active_peers(snapshot) == target:
                peer_at = at
            if peer_at is not None and carrier_at is not None and active_peers(snapshot) == target and self.carrier_matches(snapshot):
                return peer_at, carrier_at
            if self.now() >= deadline:
                raise RuntimeError(f"Fault state did not settle: BGP match {peer_at}, carrier match {carrier_at}")
            phase = "fault"
            time.sleep(0.25)

    def execute(self, delay, hold):
        self.log("plan", plan=self.plan, replicate_carrier=self.carrier,
                 start_delay_s=delay, requested_hold_s=hold)
        healthy = expected_pairs([])
        self.wait_peers("baseline", [], self.now() + 10)
        self.wait_pings("baseline", healthy, self.now() + 10)
        if delay:
            time.sleep(delay)
        disabled = self.plan["fabric_links"]
        active_times = {}
        try:
            self.apply()
            inject_end = self.log("active_begin")
            deadline = inject_end + hold
            peer_at, carrier_at = self.wait_fault(deadline)
            fault_pairs = expected_pairs(disabled)
            ping_at = self.wait_pings("fault", fault_pairs, deadline)
            active_times = {
                "peer_state_match_after_apply_s": round(peer_at - inject_end, 6),
                "carrier_state_match_after_apply_s": (round(carrier_at - inject_end, 6)
                    if any(self.direct_link_action(link) for link in disabled) else None),
                "fault_ping_sweep_after_apply_s": round(ping_at - inject_end, 6),
            }
            time.sleep(max(0, deadline - self.now()))
        finally:
            restore_start = self.log("restore_begin")
            self.restore()
            restored = self.log("restore_complete")
        peer_recovery, _ = self.wait_peers("recovery", [], self.now() + 35)
        ping_recovery = self.wait_pings("recovery", healthy, self.now() + 20)
        row = {
            "case": self.plan["case"], "scenario": self.plan["scenario"],
            "replicate_carrier": self.carrier, "targets": "|".join(self.plan["targets"]),
            "fabric_links": "|".join(disabled), "access_links": "|".join(self.plan["access_links"]),
            "reachable_pairs_during": len(fault_pairs), "reachable_pairs_after": len(healthy),
            "requested_hold_s": hold, "observed_hold_s": round(restore_start - inject_end, 6),
            **active_times, "recover_peer_after_restore_begin_s": round(peer_recovery - restore_start, 6),
            "successful_ping_sweep_after_restore_begin_s": round(ping_recovery - restore_start, 6),
            "restore_complete_s": restored,
        }
        self.log("pass", summary=row)
        return row


def cohort(args, carrier, runs, directory):
    directory.mkdir()
    api = API(args.server)
    mode = "carrier" if carrier else "packet"
    project_name = f"{args.name}-{mode}-{uuid4().hex[:8]}"
    prefix, nodes, links = create_project(api, project_name, args.images.resolve(),
                                         args.qemu.resolve(), directory, replicate_carrier=carrier)
    consoles = {}
    try:
        api.call("POST", f"{prefix}/nodes/start")
        consoles = parallel(nodes, lambda name: Console(nodes[name]).open())
        check_peers(consoles)
        summaries = []
        for label, plan in runs:
            target = directory / label
            target.mkdir()
            run = Run(api, prefix, nodes, links, consoles, target, plan, carrier)
            summary = run.execute(args.start_delay, args.hold)
            print(f"{mode}/{label}: {summary['reachable_pairs_during']}/6 → 6/6", flush=True)
            summaries.append({"run": f"{mode}/{label}", **summary})
        return summaries
    finally:
        for console in consoles.values():
            console.close()
        api.call("POST", f"{prefix}/nodes/stop")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--server", default="http://127.0.0.1:13080")
    parser.add_argument("--images", type=Path, required=True)
    parser.add_argument("--qemu", type=Path, required=True)
    parser.add_argument("--output", type=Path, required=True)
    parser.add_argument("--name", default="MPO-Step3")
    parser.add_argument("--hold", type=float, default=9.0)
    parser.add_argument("--start-delay", type=float, default=0.0)
    parser.add_argument("--carrier", choices=("replicate", "packet-only"), default="replicate")
    selection = parser.add_mutually_exclusive_group()
    selection.add_argument("--scenario", choices=SCENARIOS, help="Omit to run the full validation matrix.")
    selection.add_argument("--resource", action="append", help="Repeat to combine explicit SRLG keys.")
    parser.add_argument("--case", choices="ABC", default="B")
    parser.add_argument("--target", action="append")
    parser.add_argument("--seed", type=int)
    parser.add_argument("--count", type=int)
    parser.add_argument("--extra-db", type=float)
    parser.add_argument("--connector-db", type=float, default=0.50)
    parser.add_argument("--splices", type=int, default=0)
    parser.add_argument("--bend-db", type=float, default=0.0)
    args = parser.parse_args()
    if not math.isfinite(args.hold) or args.hold <= 0 or not math.isfinite(args.start_delay) or args.start_delay < 0:
        parser.error("Use finite hold > 0 and start delay >= 0")
    if args.scenario or args.resource:
        carrier = args.carrier == "replicate"
        try:
            plan = (resolve_srlgs(args.case, args.resource) if args.resource else
                    resolve(args.case, args.scenario, args.target, args.seed, args.count,
                            args.extra_db, args.connector_db, args.splices, args.bend_db))
        except ValueError as error:
            parser.error(str(error))
        runs = [(carrier, [(f'{args.case}-{plan["scenario"]}', plan)])]
    else:
        defaults = [(f"B-{scenario}", resolve("B", scenario)) for scenario in SCENARIOS]
        defaults.insert(2, ("A-F02", resolve("A", "F02")))
        defaults.append(("B-F10-control", resolve("B", "F10", extra_db=0.9)))
        runs = [(True, defaults), (False, [("B-F01", resolve("B", "F01"))])]
    args.output.mkdir(parents=True, exist_ok=False)
    rows = []
    for carrier, plans in runs:
        directory = args.output / ("carrier" if carrier else "packet")
        rows += cohort(args, carrier, plans, directory)
        write_csv(args.output / "summary.csv", rows)


if __name__ == "__main__":
    main()
