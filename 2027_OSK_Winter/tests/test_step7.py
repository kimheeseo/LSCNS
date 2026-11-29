"""Regressions for shared hazards and rare-event reporting."""
from pathlib import Path
import importlib.util
import sys
import unittest
import numpy as np

path=Path(__file__).resolve().parents[1]/"analysis/step7/analyze.py"
spec=importlib.util.spec_from_file_location("step7_analysis",path)
step7=importlib.util.module_from_spec(spec)
original_path=sys.path.copy()
try:
    spec.loader.exec_module(step7)
finally:
    sys.path[:]=original_path
design,evaluate_masks,resources,wilson=step7.design,step7.evaluate_masks,step7.resources,step7.wilson


class Step7Tests(unittest.TestCase):
    def test_shared_hazard_removes_every_member_once(self):
        problem,result=design(2,4,"D")
        groups=resources(result["cables"])
        disabled=np.zeros((2,len(problem.links)),dtype=bool)
        for column,key in enumerate(problem.links):
            disabled[0,column]=key in groups["BACKBONE-0"]
            disabled[1,column]=True
        pairs,capacity,critical=evaluate_masks(problem,disabled)
        self.assertEqual(pairs.tolist(),[6,0])
        self.assertEqual(capacity.tolist(),[4,0])
        self.assertEqual(critical.tolist(),[1,0])

    def test_zero_observed_loss_has_nonzero_uncertainty(self):
        lower,upper=wilson(10000,10000)
        self.assertLess(lower,1)
        self.assertAlmostEqual(upper,1)
        self.assertGreater(lower,.999)

    def test_graph_and_vectorized_results_agree(self):
        problem,_=design(2,4,"A")
        disabled=np.zeros((1,len(problem.links)),dtype=bool)
        down={"S1L1","S2L1"}
        for column,key in enumerate(problem.links):
            disabled[0,column]=key in down
        pairs,capacity,_=evaluate_masks(problem,disabled)
        expected=problem.model.reference_pairs(down)
        self.assertEqual(int(pairs[0]),expected)
        self.assertEqual(int(capacity[0]),6)


if __name__=="__main__":
    unittest.main()
