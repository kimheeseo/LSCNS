"""Regression tests for STEP 8 (requires STEP 7 dependencies)."""
import sys
import unittest
from pathlib import Path
sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "analysis/step8"))
from physical import PhysicalProblem, choose, parser


class PhysicalTests(unittest.TestCase):
    def setup_args(self, *extra):
        return parser().parse_args(["--spines", "2", "--leaves", "4", "--output", "unused", *extra])

    def test_capacity(self):
        p = PhysicalProblem(self.setup_args(), 24)
        r, _ = choose(p, "srlg", 2027)
        self.assertEqual(r["trunks"], 4)
        self.assertEqual(r["active_fibers"], 64)
        self.assertEqual(r["assigned_slots"], 96)
        self.assertEqual(r["installed_fibers"], 96)

    def test_tray_violation(self):
        p = PhysicalProblem(self.setup_args("--backbone-a-mm2", "1"), 24)
        r, _ = choose(p, "srlg", 2027)
        self.assertIn("tray_fill", r["violations"])
        self.assertFalse(r["feasible"])

    def test_optical_violation(self):
        p = PhysicalProblem(self.setup_args("--connector-pairs-b", "10"), 24)
        r, _ = choose(p, "srlg", 2027)
        self.assertIn("optical_budget", r["violations"])
        self.assertLess(r["margin_after_reserve_db"], 0)
        self.assertFalse(r["feasible"])

    def test_custom_diameter_and_fault_limit(self):
        p = PhysicalProblem(self.setup_args("--diameters", "24:10", "--max-links-per-fault", "1"), 24)
        r, _ = choose(p, "srlg", 2027)
        self.assertEqual(r["diameter_mm"], 10)
        self.assertEqual(r["max_links_per_cable"], 2)
        self.assertIn("cable_fault_limit", r["violations"])

    def test_exact_balanced_reference(self):
        p = PhysicalProblem(self.setup_args(), 24)
        exact, count = choose(p, "exact-balanced", 2027)
        swap, _ = choose(p, "soca-swap", 2027)
        self.assertEqual(count, 2)
        self.assertLessEqual(exact["rank"], swap["rank"] + 1e-12)

    def test_optical_formula(self):
        p = PhysicalProblem(self.setup_args("--patch-m", "20", "--splice-count", "2"), 24)
        r, _ = choose(p, "srlg", 2027)
        c = r["cables"][0]
        self.assertAlmostEqual(c["optical_loss_db"], .4*(c["length_m"]+20)/1000+4*.35+2*.1)


if __name__ == "__main__":
    unittest.main()
