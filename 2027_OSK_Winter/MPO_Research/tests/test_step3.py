import sys
import tempfile
import unittest
from pathlib import Path
from unittest.mock import Mock

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "gns3/step3"))
from run_faults import Run, expected_pairs, expected_peers
from optical import Lane
from plans import resolve, resolve_srlgs, srlg_database


class FaultPlanTests(unittest.TestCase):
    def test_same_trunk_has_different_effects_by_layout(self):
        a, b = (resolve(case, "F02")["fabric_links"] for case in "AB")
        self.assertEqual(a, ["S1L1", "S2L1"])
        self.assertEqual(b, ["S1L1", "S1L2"])
        self.assertEqual((len(expected_pairs(a)), len(expected_pairs(b))), (3, 6))

    def test_shared_resources_are_unioned_and_switch_covers_access(self):
        database = srlg_database("B")
        self.assertEqual(database["TRAY:TRAY-W"], database["SEGMENT:WEST"])
        plan = resolve_srlgs("B", ["SEGMENT:WEST", "TRAY:TRAY-W", "PANEL:PP-SW", "SWITCH:Leaf-1"])
        self.assertEqual(plan["fabric_links"], database["TRAY:TRAY-W"])
        self.assertEqual(plan["access_links"], ["ACCESS1"])
        self.assertEqual(plan["nodes"], ["Leaf-1"])
        self.assertEqual(len(expected_peers(plan["fabric_links"])), 8)

    def test_random_seed_and_invalid_targets(self):
        a = resolve("B", "F09", seed=7, count=4)
        self.assertEqual(a, resolve("B", "F09", seed=7, count=4))
        self.assertEqual(len(a["fabric_links"]), 4)
        for case, scenario, targets in (("C", "F02", None), ("B", "F06", ["Leaf-1"]),
                                        ("B", "F03", ["T1", "T1"]), ("B", "F01", ["LINK99"])):
            with self.subTest(case=case, scenario=scenario):
                with self.assertRaises(ValueError):
                    resolve(case, scenario, targets=targets)

    def test_optical_crossover_and_receiver_overload(self):
        safe = resolve("B", "F10", extra_db=0.9)
        failed = resolve("B", "F10", extra_db=1.1)
        self.assertAlmostEqual(safe["optics"]["S1L1"]["loss_db"], 2.9224)
        self.assertEqual(safe["fabric_links"], [])
        self.assertAlmostEqual(failed["optics"]["S1L1"]["margins_db"]["channel"], -0.1224)
        self.assertEqual(failed["fabric_links"], ["S1L1"])
        self.assertEqual(Lane(0, 0, tx_avg_max_dbm=5).evaluate()["failed_checks"], ["average_rx_overload"])
        with self.assertRaises(ValueError):
            Lane(10, 2, secq_db=float("nan")).evaluate()

    def test_switch_lifecycle_waits_for_controller_status(self):
        api = Mock()
        api.call.side_effect = [{"status": "started"}, {"status": "stopped"}]
        with tempfile.TemporaryDirectory() as directory:
            run = Run(api, "/project", {"Spine-1": {"node_id": "uuid1"}}, {}, {},
                      Path(directory), resolve("B", "F06"), True)
            self.assertEqual(run.set_resource("switch", "Spine-1", True), {"status": "stopped"})
            self.assertEqual(api.call.call_args_list[1].args, ("GET", "/project/nodes/uuid1"))

    def test_restores_both_acknowledged_and_uncertain_mutations(self):
        api = Mock()
        api.call.side_effect = [
            {"suspend": True}, RuntimeError("Lost response"),
            {"suspend": False}, {"suspend": False},
        ]
        with tempfile.TemporaryDirectory() as directory:
            plan = resolve("B", "F02")
            links = {"S1L1": "uuid1", "S1L2": "uuid2"}
            run = Run(api, "/project", {}, links, {}, Path(directory), plan, True)
            with self.assertRaisesRegex(RuntimeError, "Lost response"):
                run.apply()
            run.restore()
            self.assertEqual(run.touched, [])
            restored = [call.args[1] for call in api.call.call_args_list[2:]]
            self.assertEqual(restored, ["/project/links/uuid2", "/project/links/uuid1"])


if __name__ == "__main__":
    unittest.main()
