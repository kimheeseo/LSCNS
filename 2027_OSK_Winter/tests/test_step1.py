import json
import tempfile
import threading
import unittest
from http.server import BaseHTTPRequestHandler, HTTPServer
from pathlib import Path
from unittest.mock import Mock

from lab import API, DEFAULT_IMAGE, LINKS, NODES, ROOT, build, native_project
from topology import ACCESS, FABRIC, cable_data, fiber_data, metrics, risk_data


class CablingTests(unittest.TestCase):
    def test_mapping_and_polarity_for_all_cases(self):
        for case in ("A", "B", "C"):
            with self.subTest(case=case):
                cables = cable_data(case)
                self.assertEqual(sorted(link for c in cables for link in c["links"]), sorted(FABRIC))
                fibers = list(fiber_data(cables))
                self.assertEqual(len({f["fiber_id"] for f in fibers}), 96)
                self.assertEqual(sum(f["active"] for f in fibers), 64)
                for cable in cables:
                    strands = [f for f in fibers if f["cable_id"] == cable["id"]]
                    self.assertEqual(len(strands), cable["fiber_count"])
                    self.assertEqual(sum(f["active"] for f in strands), cable["active_fibers"])
                    self.assertEqual(sum(not f["active"] for f in strands), cable["inactive_fibers"])
                    self.assertEqual(len({f["trunk_a_position"] for f in strands}), len(strands))
                    self.assertEqual(len({f["trunk_b_position"] for f in strands}), len(strands))
                    for fiber in strands:
                        self.assertEqual(fiber["spine_mpo_position"] + fiber["leaf_mpo_position"], 13)
                for link in FABRIC:
                    active = [f for f in fibers if f["logical_link_id"] == link and f["active"]]
                    for direction in ("Spine→Leaf", "Leaf→Spine"):
                        self.assertEqual(sorted(f["lane"] for f in active if f["direction"] == direction),
                                         [1, 2, 3, 4])

    def test_equal_inventory_and_known_single_trunk_values(self):
        first, second = cable_data("A"), cable_data("B")
        for key in ("fiber_count", "length_m", "outer_diameter_mm_assumed", "segments", "panels"):
            self.assertEqual([c[key] for c in first], [c[key] for c in second])
        cases = [(first, 0, 1, 3), (second, 400, 0, 6)]
        self.assertEqual(metrics([])["remaining_uplink_Gbps"], 3200)
        for cables, minimum, isolated, pairs in cases:
            for cab in cables:
                observed = metrics(cab["links"])
                self.assertEqual(observed, {
                    "failed_links": 2, "remaining_uplink_Gbps": 2400, "min_leaf_uplink_Gbps": minimum,
                    "isolated_leaves": isolated, "graph_reachable_pairs": pairs, "direct_two_hop_pairs": pairs,
                })

    def test_shared_tray_panel_and_direct_cable(self):
        for case in ("A", "B", "C"):
            groups = risk_data(cable_data(case))
            self.assertEqual(groups["TRAY:TRAY-W"], ["S1L1", "S1L2", "S2L1", "S2L2"])
            self.assertEqual(groups["SEGMENT:WEST"], groups["TRAY:TRAY-W"])
            self.assertEqual(metrics(groups["TRAY:TRAY-W"])["direct_two_hop_pairs"], 1)
            if case == "C":
                self.assertFalse(any(group.startswith("PANEL:") for group in groups))
                self.assertEqual(metrics(groups["CABLE:C-S1L1"])["direct_two_hop_pairs"], 6)
            else:
                self.assertEqual(groups["PANEL:PP-SW"], groups["TRAY:TRAY-W"])

    def test_graph_path_can_require_transit_leaf(self):
        result = metrics(["S1L1", "S2L2"])
        self.assertEqual(result["graph_reachable_pairs"], 6)
        self.assertEqual(result["direct_two_hop_pairs"], 5)


class ProjectTests(unittest.TestCase):
    def test_native_topology_matches_builder(self):
        project = native_project()
        self.assertEqual(project, native_project())
        self.assertEqual(project, json.loads((ROOT / "gns3" / f'{project["name"]}.gns3').read_text()))
        topology = project["topology"]
        names = {node["node_id"]: node["name"] for node in topology["nodes"]}
        self.assertEqual(set(names.values()), set(NODES))
        self.assertEqual(len(topology["links"]), 12)
        used_ports = set()
        for link, spec in zip(topology["links"], LINKS.values()):
            ends = [(names[end["node_id"]], end["adapter_number"], end["port_number"]) for end in link["nodes"]]
            self.assertEqual(ends, [(spec[0], spec[1], 0), (spec[2], spec[3], 0)])
            for endpoint in ends:
                self.assertNotIn(endpoint, used_ports)
                used_ports.add(endpoint)
        self.assertEqual(len(ACCESS), 4)

    def test_build_over_http_and_state_reuse(self):
        requests = []

        class Handler(BaseHTTPRequestHandler):
            def log_message(self, *args):
                pass

            def send_json(self, response):
                blob = json.dumps(response).encode()
                self.send_response(200)
                self.send_header("Content-Length", str(len(blob)))
                self.end_headers()
                self.wfile.write(blob)

            def do_GET(self):
                self.send_json({"version": "2.2.55"} if self.path.endswith("version") else [{"compute_id": "local"}])

            def do_POST(self):
                length = int(self.headers.get("Content-Length", "0"))
                payload = json.loads(self.rfile.read(length)) if length else None
                requests.append((self.path, payload))
                if self.path == "/v2/projects":
                    response = {"project_id": "mock-project", "status": "closed"}
                elif self.path.endswith("/nodes"):
                    response = {"node_id": payload["name"]}
                elif self.path.endswith("/links"):
                    response = {"link_id": f"link-{len(requests)}"}
                else:
                    response = {}
                self.send_json(response)

        with HTTPServer(("127.0.0.1", 0), Handler) as server, tempfile.TemporaryDirectory() as tmp:
            thread = threading.Thread(target=server.serve_forever)
            thread.start()
            try:
                api = API(f"http://127.0.0.1:{server.server_port}")
                state_path = Path(tmp) / "state.json"
                state = build(api, "test", "local", DEFAULT_IMAGE, state_path)
                self.assertEqual(json.loads(state_path.read_text()), state)
                self.assertEqual(state["status"], "created")
                self.assertEqual(list(state["links"]), list(LINKS))
                self.assertEqual(requests[1][0], "/v2/projects/mock-project/open")
                self.assertEqual(len(requests), 24)
                with self.assertRaises(FileExistsError):
                    build(api, "test", "local", DEFAULT_IMAGE, state_path)
                self.assertEqual(len(requests), 24)
            finally:
                server.shutdown()
                thread.join()

    def test_incomplete_state_keeps_remote_project_id(self):
        api = Mock(url="http://localhost:3080")
        api.call.side_effect = [{"version": "2.2.55"}, [{"compute_id": "local"}],
                                {"project_id": "partial", "status": "opened"},
                                RuntimeError("node create failed")]
        with tempfile.TemporaryDirectory() as tmp:
            state_path = Path(tmp) / "partial.json"
            with self.assertRaisesRegex(RuntimeError, "node create failed"):
                build(api, "test", "local", DEFAULT_IMAGE, state_path)
            state = json.loads(state_path.read_text())
            self.assertEqual((state["status"], state["project_id"]), ("incomplete", "partial"))


if __name__ == "__main__":
    unittest.main()
