"""Independent arithmetic cases and fixture-only integration checks."""
import unittest
from collections import Counter, defaultdict
from itertools import product
from math import prod
from pathlib import Path
import baseline
import physical
import route_model as rm
from constraints import bend_ok, load_specs

class Compatibility(unittest.TestCase):
    def test_legacy(self):
        baseline.regression_ver3()
        physical.regression_ver4()

    def test_pin_mutation_is_detected(self):
        trunks, ports, fibers = physical._historical_maps()[:3]
        physical.validate_maps(trunks, ports, fibers)
        fibers=[dict(x) for x in fibers]
        fibers[0]['leaf_mpo_position']=11
        with self.assertRaises((AssertionError,ValueError,RuntimeError)):
            physical.validate_maps(trunks, ports, fibers)

class RoutingMath(unittest.TestCase):
    def test_bandwidth_is_not_binary_or_aggregate(self):
        z=rm.link_metrics({'S1L1'})
        self.assertEqual(z['reachable_pairs'],6)
        self.assertEqual(z['capacity_Gbps'],2800)
        self.assertEqual(z['worst_pair_Gbps'],400)
        self.assertEqual(z['mean_pair_Gbps'],600)
        self.assertEqual(z['isolated_leaves'],0)
        z=rm.link_metrics({'S1L1','S2L2'})
        self.assertEqual(z['reachable_pairs'],5)
        self.assertEqual(z['isolated_leaves'],0)

    def test_hazard_overlap_exact_against_event_enumeration(self):
        res={'TRAY:A':set(rm.LINKS), 'PANEL:B':{'S1L1'}, 'SLEEVE:C':{'S2L1'}}
        p={'TRAY:A':.1,'PANEL:B':.2,'SLEEVE:C':.3}
        link_risks={l:{r for r,v in res.items() if l in v} for l in rm.LINKS}
        a,iso=rm.marginal(dict(resources=res,link_risks=link_risks),0,{},p)
        cap=0; i1=0
        for bits in product((0,1),repeat=3):
            weight=prod(p[r] if j else 1-p[r] for r,j in zip(res,bits))
            down=set().union(*(res[r] for r,j in zip(res,bits) if j))
            cap+=weight*rm.link_metrics(down)['capacity_Gbps']
            i1+=weight*({'S1L1','S2L1'}<=down)
        self.assertAlmostEqual(a,cap)
        self.assertAlmostEqual(iso[0],i1)
        self.assertAlmostEqual(iso[1],.1)

    def test_default_geometry_48f_controls(self):
        f=Path(__file__).parent/'results'/'route_summary.csv'
        if not f.exists(): self.skipTest('run run_all.py before fixture report test')
        import csv
        with f.open(newline='',encoding='utf-8') as fp: rows={(r['case'],r['policy']):r for r in csv.DictReader(fp)}
        self.assertAlmostEqual(float(rows['A48','control_two_corridors']['single_all_worst_pct']),100/6)
        self.assertEqual(float(rows['B48','control_shared']['single_all_worst_pct']),0)
        self.assertEqual(float(rows['B48','control_two_corridors']['single_all_worst_pct']),100)
        self.assertEqual(rows['B48','control_two_corridors']['all_trunks_pairwise_disjoint'],'True')
        self.assertEqual(rows['X96','disjoint']['feasible'],'False')

class RevisionReports(unittest.TestCase):
    def test_gns3_matrix_is_planned_not_executed(self):
        from csv import DictReader
        with (Path(__file__).parent/'inputs'/'gns3_trial_plan.csv').open() as f:
            rows=list(DictReader(f))
        self.assertEqual(Counter(r['case'] for r in rows),{'TR':3,'PAIR':3,'SEP':3})
        self.assertTrue(all(r['execution_status']=='not_run' and not r['observed_log'] and not r['run_utc'] for r in rows))

    def test_864_48f_policy_condition(self):
        from csv import DictReader
        path=Path(__file__).parent/'results'/'scale_results.csv'
        if not path.exists(): self.skipTest('run run_all.py first')
        with path.open() as f:
            rows={(r['rule'],r['route_policy']):r for r in DictReader(f)
                  if (r['spines'],r['leaves'],r['fibers'],r['layout'],r['scope'])==('8','64','48','separate_zone','all_single_resources')
                  and r['rule'] in ('leaf','spine')}
        self.assertEqual(len(rows),4)
        for key,r in rows.items():
            balanced_spine=key==('spine','balanced')
            self.assertAlmostEqual(float(r['worst_pair_pct_calc']),100*496/2016 if balanced_spine else 100)
            self.assertEqual(int(r['max_isolated_leaves_calc']),32 if balanced_spine else 0)

if __name__=='__main__': unittest.main(verbosity=2)
