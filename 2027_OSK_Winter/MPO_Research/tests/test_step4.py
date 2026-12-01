import importlib.util
import sys
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "analysis/step4"))
AVAILABLE = all(importlib.util.find_spec(name) for name in ("numpy", "scipy", "matplotlib"))


@unittest.skipUnless(AVAILABLE, "Install analysis/step4/requirements.txt")
class Step4Tests(unittest.TestCase):
    def test_exact_leaf_connectivity_and_nominal_capacity(self):
        from theory import evaluate
        cases = [
            (("S1L1", "S2L1"), 3, 2400, 0, 1),
            (("S1L1", "S1L2"), 6, 2400, 400, 0),
            (("S1L1", "S2L1", "ACCESS1"), 3, 2400, 0, 1),
        ]
        for failed, pairs, capacity, least, isolated in cases:
            row = evaluate(failed)
            self.assertEqual((row["direct_two_hop_pairs"], row["remaining_uplink_Gbps"],
                              row["min_leaf_uplink_Gbps"], row["isolated_leaves"]),
                             (pairs, capacity, least, isolated))
            self.assertEqual(row["logical_links_failed"], len(failed))
            self.assertLessEqual(row["peak_directed_link_utilization"], 1.0)
        self.assertAlmostEqual(evaluate([])["weighted_service_ratio"], 1.0)

    def test_all_subsets_and_disconnected_probability_bounds(self):
        from theory import survivability_by_count
        rows = survivability_by_count()
        self.assertEqual(sum(row["subset_count"] for row in rows), 2**8)
        self.assertEqual(rows[0]["probability_all_pairs"], 1.0)
        self.assertEqual(rows[-1]["mean_surviving_host_ratio"], 0.0)

    def test_statistical_missingness_and_censoring(self):
        from analyze import sample_stats
        from plots import km_recovery
        stats = sample_stats([1.0, None, 3.0])
        self.assertEqual((stats["n"], stats["mean"]), (2, 2.0))
        self.assertIsNone(sample_stats([None])["mean"])
        x, y, marks = km_recovery([
            {"service_restore_observed_s": "1", "restore_visibility_s": "4"},
            {"service_restore_observed_s": "", "restore_visibility_s": "2"},
        ])
        self.assertEqual((x, y, marks), ([0, 1, 2], [0, 0.5, 0.5], [(2, 0.5)]))

    def test_recovery_requires_three_consecutive_timely_echoes(self):
        from analyze import restoration
        attempts = [
            {"pair": (1, 2), "seq": seq, "sent": 5 + seq / 10,
             "reply": 5.01 + seq / 10 if seq != 1 else None, "timely": seq != 1}
            for seq in range(5)
        ]
        self.assertIsNone(restoration(attempts[:4], 5, 6, {(1, 2)}))
        self.assertAlmostEqual(restoration(attempts, 5, 6, {(1, 2)}), 0.41)


if __name__ == "__main__":
    unittest.main()
