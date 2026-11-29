#!/usr/bin/env python3
"""Generate and build the 400GbE Leaf-Spine lab on GNS3 v2."""

import argparse
import base64
import csv
import json
import os
import urllib.error
import urllib.request
from itertools import combinations
from pathlib import Path
from uuid import NAMESPACE_URL, uuid5

from topology import (ACCESS, CAPACITY_GBPS, FABRIC, HOSTS, LEAVES, SEGMENTS,
                      SPINES, cable_data, fiber_data, metrics, risk_data)

ROOT = Path(__file__).resolve().parent
NAME = "MPO-400G-SRLG-Lab"
DEFAULT_IMAGE = "gns3/frr:latest"
NODES = SPINES + LEAVES + HOSTS
LINKS = {**FABRIC, **ACCESS}


def write_json(path, data):
    path.write_text(json.dumps(data, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")


def write_csv(path, rows):
    with path.open("w", newline="", encoding="utf-8") as target:
        writer = csv.DictWriter(target, fieldnames=list(rows[0]))
        writer.writeheader()
        writer.writerows(rows)


def node_spec(name, compute, image):
    index = int(name[-1]) - 1
    spine = name in SPINES
    host = name in HOSTS
    props = (
        {"startup_script": (ROOT / "configs" / f"{name}.txt").read_text(encoding="utf-8")}
        if host else {"image": image, "adapters": 4 if spine else 3}
    )
    return {
        "compute_id": compute, "name": name, "node_type": "vpcs" if host else "docker",
        "console_type": "telnet", "properties": props,
        "x": -180 + 360 * index if spine else -330 + 220 * index,
        "y": -220 if spine else 220 if host else 0,
    }


def link_spec(ids, spec):
    a, ap, b, bp, _ = spec
    return {"nodes": [{"node_id": ids[name], "adapter_number": number, "port_number": 0}
                      for name, number in ((a, ap), (b, bp))]}


def native_project(name=NAME, compute="local", image=DEFAULT_IMAGE):
    """Build a GNS3 v2.2 revision-9 topology using the same inputs as the API."""
    project_uuid = uuid5(NAMESPACE_URL, f"https://github.com/kimheeseo/LSCNS/2027_OSK_Winter/{name}")
    ids = {node: str(uuid5(project_uuid, node)) for node in NODES}
    nodes = [{"node_id": ids[node], **node_spec(node, compute, image)} for node in NODES]
    links = [{"link_id": str(uuid5(project_uuid, key)), **link_spec(ids, spec)}
             for key, spec in LINKS.items()]
    return {
        "project_id": str(project_uuid), "name": name, "type": "topology",
        "revision": 9, "version": "2.2.55", "auto_close": True, "auto_start": False,
        "show_interface_labels": True,
        "topology": {"nodes": nodes, "links": links, "computes": [], "drawings": []},
    }


class API:
    def __init__(self, url):
        self.url = url.rstrip("/")

    def call(self, method, path, body=None):
        headers = {"Content-Type": "application/json"}
        if os.getenv("GNS3_USER"):
            token = f'{os.environ["GNS3_USER"]}:{os.getenv("GNS3_PASSWORD", "")}'
            headers["Authorization"] = "Basic " + base64.b64encode(token.encode()).decode()
        request = urllib.request.Request(
            self.url + path, data=json.dumps(body).encode() if body is not None else None,
            headers=headers, method=method,
        )
        try:
            with urllib.request.urlopen(request, timeout=120) as response:
                raw = response.read()
                return json.loads(raw) if raw else None
        except urllib.error.HTTPError as error:
            detail = error.read().decode(errors="replace")
            raise RuntimeError(f"{method} {path}: HTTP {error.code}: {detail}") from error
        except urllib.error.URLError as error:
            raise RuntimeError(f"{method} {path}: {error.reason}") from error


def build(api, name, compute, image, state_path):
    # Exclusive creation prevents simultaneous runs with the same state path.
    with state_path.open("x", encoding="utf-8"):
        pass
    state = {"status": "creating", "server": api.url, "nodes": {}, "links": {}}

    def save():
        temporary = state_path.with_name(state_path.name + ".tmp")
        write_json(temporary, state)
        temporary.replace(state_path)

    try:
        version = api.call("GET", "/v2/version")["version"]
        if not version.startswith("2."):
            raise RuntimeError(f"GNS3 v2 required, server reports {version}")
        computes = api.call("GET", "/v2/computes")
        if compute not in {entry["compute_id"] for entry in computes}:
            raise RuntimeError("Use the compute ID returned by the computes command")
        state["gns3_version"] = version
        state["frr_image"] = image
        project = api.call("POST", "/v2/projects", {"name": name})
        state["project_id"] = project["project_id"]
        save()
        prefix = f'/v2/projects/{state["project_id"]}'
        if project.get("status") != "opened":
            api.call("POST", f"{prefix}/open")
        for node in NODES:
            response = api.call("POST", f"{prefix}/nodes", node_spec(node, compute, image))
            state["nodes"][node] = response["node_id"]
            save()
        for key, spec in LINKS.items():
            response = api.call("POST", f"{prefix}/links", link_spec(state["nodes"], spec))
            state["links"][key] = response["link_id"]
            save()
        state["status"] = "created"
        save()
        return state
    except (Exception, KeyboardInterrupt):
        state["status"] = "incomplete"
        save()
        raise


def baseline_scenarios(cables):
    """Preserve the A/B analytical scenarios shipped in v0.1.0."""
    groups = {cable["id"]: cable["links"] for cable in cables}
    yield "normal", []
    yield from ((link, [link]) for link in FABRIC)
    yield from groups.items()
    for first, second in combinations(groups, 2):
        yield f"{first}+{second}", groups[first] + groups[second]


def cabling_exports():
    directory = ROOT / "optical_cabling"
    cases = {}
    all_cables, all_fibers, all_groups, all_ports, bom, checks = [], [], [], [], [], []
    for case in ("A", "B", "C"):
        cables = cable_data(case)
        fibers = list(fiber_data(cables))
        groups = risk_data(cables)
        cases[case] = {"cables": cables, "fibers": fibers, "risks": groups}
        all_cables.extend({"case": case, **{
            key: "|".join(value) if isinstance(value, list) else value
            for key, value in cable.items() if key != "color"
        }} for cable in cables)
        all_fibers.extend({"case": case, **fiber} for fiber in fibers)
        all_groups.extend({"case": case, "srlg_id": group, "logical_links": "|".join(links)}
                          for group, links in groups.items())
        segment_trays = {segment: SEGMENTS[segment]["tray"] for segment in SEGMENTS}
        for cable in cables:
            for bank, link in enumerate(cable["links"], start=1):
                a, ap, b, bp, subnet = FABRIC[link]
                all_ports.append({
                    "case": case, "logical_link_id": link, "cable_id": cable["id"], "bank": bank,
                    "spine": a, "spine_interface": f"eth{ap}", "spine_port_id": f"{a}:P{ap+1}",
                    "leaf": b, "leaf_interface": f"eth{bp}", "leaf_port_id": f"{b}:P{bp+1}",
                    "ipv4_subnet": subnet, "rate_Gbps": CAPACITY_GBPS, "optics": "400GBASE-DR4",
                    "fan_out_a": cable["fan_out_a"], "fan_out_b": cable["fan_out_b"],
                    "fan_out_leg": bank if cable["panels"] else "",
                    "spine_panel": cable["panels"][0] if cable["panels"] else "",
                    "leaf_panel": cable["panels"][1] if cable["panels"] else "",
                    "route": "|".join(cable["segments"]),
                    "tray_ids": "|".join(segment_trays[segment] for segment in cable["segments"]),
                    "srlg_ids": "|".join(group for group, members in groups.items() if link in members),
                })
        installed_m = sum(cable["length_m"] for cable in cables)
        items = [
            ("Spine switches", 2, "switches", "FRRouting Docker / proposed physical switches"),
            ("Leaf switches", 4, "switches", "FRRouting Docker / proposed physical switches"),
            ("Server endpoints", 4, "hosts", "VPCS for lab; access cabling excluded from optical BOM"),
            ("400GBASE-DR4 optics", 16, "modules", "MPO-12 APC / OS2 SMF"),
            ("24-fiber MPO-24 trunks" if case != "C" else "12-fiber direct MPO-12 cables",
             len(cables), "assemblies", f"{installed_m} m total cable-jacket length (assumed)"),
            ("MPO-24 to 2x MPO-12 fan-out", 8 if case != "C" else 0, "assemblies",
             "Each assembly has two 3 m legs; 16 legs / 48 branch-m in A/B"),
            ("MPO-24 panel adapters", 8 if case != "C" else 0, "adapters",
             "One per trunk end; panel layout held constant in A/B"),
            ("Patch panels", len({panel for cable in cables for panel in cable["panels"]}), "panels",
             "Shared and dedicated positions from routing assumption"),
            ("Cable tray sections", len({tray for cable in cables for tray in cable["trays"]}), "sections",
             "Existing assumed infrastructure, shared between cables"),
        ]
        bom.extend({"case": case, "item": item, "quantity": qty, "unit": unit, "basis": basis}
                   for item, qty, unit, basis in items)
        scenarios = baseline_scenarios(cables) if case != "C" else (
            ("normal", []), *((c["id"], c["links"]) for c in cables)
        )
        for group, failed in scenarios:
            checks.append({"layout": case, "scenario": group, "result_type": "Analytical",
                           **metrics(failed)})
    for name, rows in (("trunks.csv", all_cables), ("fiber_mapping.csv", all_fibers),
                       ("port_mapping.csv", all_ports), ("srlg_mapping.csv", all_groups),
                       ("bom.csv", bom)):
        write_csv(directory / name, rows)
    write_csv(directory / "route_segments.csv", [
        {"segment_id": key, "tray_id": segment["tray"], "length_m_assumed": segment["length_m"],
         "allocation": "shared for T1/T2 slots" if key == "WEST" else "slot-specific"}
        for key, segment in SEGMENTS.items()
    ])
    write_csv(ROOT / "data" / "theoretical" / "step1_checks.csv", checks)
    model = {"result_type": "Analytical topology preview", "rateGbps": CAPACITY_GBPS,
             "fabric": FABRIC, "access": ACCESS, "segments": SEGMENTS, "cases": cases}
    write_json(directory / "model.json", model)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--server", default="http://127.0.0.1:3080")
    parser.add_argument("--state", type=Path, default=Path("lab_state.json"))
    commands = parser.add_subparsers(dest="command", required=True)
    commands.add_parser("computes")
    commands.add_parser("theory", help="Regenerate Step 1 analytical tables and cabling exports")
    for command in ("build", "project"):
        sub = commands.add_parser(command)
        sub.add_argument("--compute", default="local")
        sub.add_argument("--name", default=NAME)
        sub.add_argument("--image", default=DEFAULT_IMAGE)
        if command == "project":
            sub.add_argument("--output", type=Path, default=ROOT / "gns3" / f"{NAME}.gns3")
    args = parser.parse_args()
    api = API(args.server)
    if args.command == "build":
        state = build(api, args.name, args.compute, args.image, args.state)
        print(f'Created project {state["project_id"]} with {len(NODES)} nodes and {len(LINKS)} links')
    elif args.command == "project":
        if args.compute not in ("local", "vm"):
            parser.error("Native projects support local/vm compute; use build for a remote compute")
        write_json(args.output, native_project(args.name, args.compute, args.image))
        print(args.output)
    elif args.command == "computes":
        print(json.dumps(api.call("GET", "/v2/computes"), indent=2))
    else:
        cabling_exports()
        print("Regenerated Step 1 cabling and analytical outputs")


if __name__ == "__main__":
    main()
