"""Regression checks for the Colab comparison path."""
import importlib.util
import json
from pathlib import Path
import sys
import unittest

ROOT=Path(__file__).resolve().parents[1]
AVAILABLE=all(importlib.util.find_spec(name) for name in ("numpy","networkx","deap","pymoo"))
comparison=None
if AVAILABLE:
    spec=importlib.util.spec_from_file_location("colab_comparison",ROOT/"colab/compare.py")
    comparison=importlib.util.module_from_spec(spec)
    original_path=sys.path.copy()
    try:
        spec.loader.exec_module(comparison)
    finally:
        sys.path[:]=original_path

@unittest.skipUnless(AVAILABLE,"Install analysis/step7/requirements.txt")

class ColabTests(unittest.TestCase):
    def test_notebook_code_cells_compile(self):
        notebook=json.loads((ROOT/"colab/MPO_GNS3_Algorithm_Comparison.ipynb").read_text())
        self.assertEqual(notebook["nbformat"],4)
        for index,cell in enumerate(notebook["cells"]):
            if cell["cell_type"]=="code":
                compile("".join(cell["source"]),f"cell-{index}","exec")

    def test_cable_assignment_preserves_expected_failure_difference(self):
        leaf,leaf_result=comparison.assignment("leaf",2,4)
        srlg,srlg_result=comparison.assignment("srlg",2,4)
        self.assertEqual(leaf.model.reference_pairs(leaf_result["cables"][0]["links"]),3)
        self.assertEqual(srlg.model.reference_pairs(srlg_result["cables"][0]["links"]),6)

    def test_soca_and_srlg_are_equal_for_s01(self):
        _,base=comparison.assignment("srlg",2,4)
        _,soca=comparison.assignment("soca-swap",2,4)
        self.assertAlmostEqual(base["objective"],soca["objective"])
        self.assertEqual(base["worst_connectivity"],soca["worst_connectivity"])


if __name__=="__main__":
    unittest.main()
