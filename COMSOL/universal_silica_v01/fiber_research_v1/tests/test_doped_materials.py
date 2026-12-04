"""Published sample fits and source/units contract, not a Ge mixture validation."""
import copy,json,math,sys,unittest
from pathlib import Path
sys.path.insert(0,str(Path(__file__).resolve().parents[1]))
from materials import index,provenance,doped_spec,coefficient_catalog
from schema import load_presets,validate_design


def ge_fixture():
    # Mathematical synthetic fixture, deliberately not physical Ge: check that
    # source-supplied coefficients are evaluated without inventing a mixture.
    return {'model':'ge_doped_sellmeier','sellmeier':{
      'B':[.6961663,.4079426,.8974794], 'resonance_um':[.0684043,.1162414,9.896161],
      'wavelength_range_nm':[400,1700],'source_url':'https://example.invalid/synthetic-test-only',
      'composition':{'dopant':'GeO2','value':5,'unit':'mol%'},
      'verification_status':'user_supplied_unverified'}}


class DopedMaterialTests(unittest.TestCase):
    def test_published_fit_mismatch_remains_a_failure_not_a_relaxed_pass(self):
        for key,spec in coefficient_catalog()['datasets'].items():
            m={'model':'f_doped_sellmeier','dataset':key}
            check=spec['table_I_check']
            errors=[abs(index(m,row['wavelength_nm']).real-row['table_I_n']) for row in check['rows']]
            self.assertGreater(max(errors),check['absolute_tolerance'])
            self.assertEqual(check['status'],'FAIL')
            self.assertAlmostEqual(max(errors),check['maximum_absolute_error'],places=13)
            self.assertEqual(json.loads(provenance(m))['coefficient_status'],'PUBLISHED_COEFFICIENTS_FIT_CHECK_FAILED')
    def test_named_samples_never_infer_percent_basis(self):
        m={'model':'f_doped_sellmeier','dataset':'fleming1983_F_1percent'}
        self.assertIn('TODO',doped_spec(m)['composition']['percent_basis'])
        for key,value in [('concentration',1),('concentration_unit','mol%'),('mixing_model','linear')]:
            with self.assertRaises(ValueError):index(dict(m,**{key:value}),1550)
        with self.assertRaises(ValueError):index(dict(m,model='ge_doped_sellmeier'),1550)
    def test_unknown_ge_stays_todo_and_supplied_fit_is_not_certified(self):
        with self.assertRaises(NotImplementedError):index({'model':'ge_doped_sellmeier'},1550)
        self.assertAlmostEqual(index(ge_fixture(),1550).real,1.444023621703261,places=13)
        self.assertEqual(json.loads(provenance(ge_fixture()))['coefficient_status'],'USER_SUPPLIED_UNVERIFIED')
    def test_invalid_and_outside_coefficients_rejected(self):
        for key,value in [('B',[True,1,1]),('resonance_um',[0,1,1]),('wavelength_range_nm',[1700,400]),('source_url','TODO'),('verification_status','verified')]:
            m=ge_fixture();m['sellmeier'][key]=value
            with self.subTest(key=key),self.assertRaises(ValueError):index(m,1550)
        with self.assertRaises(ValueError):index(ge_fixture(),1800)
        m=ge_fixture();m['sellmeier']['B']=[-100,0,0]
        with self.assertRaises(ValueError):index(m,1550)
    def test_design_and_json_schema_accept_doped_contract(self):
        from jsonschema import Draft202012Validator
        root=Path(__file__).resolve().parents[1]
        schema=json.loads((root/'fiber_design.schema.json').read_text())
        d=copy.deepcopy(load_presets()['index_guiding__step'])
        for mat in [ge_fixture(),{'model':'f_doped_sellmeier','dataset':'fleming1983_F_2percent','kappa':1e-6}]:
            d['materials']['background']=mat
            validate_design(d);Draft202012Validator(schema).validate(d)
            self.assertGreaterEqual(index(mat,1550).imag,0)
    def test_fem_uses_same_dispersion_value_as_an_explicit_constant(self):
        try:import gmsh,skfem
        except (ImportError,OSError):self.skipTest('FEM dependencies unavailable')
        from validate_step3 import benchmark_design
        from geometry import build_mesh
        from vector_fem import solve
        d=benchmark_design();d['materials']['background']={'model':'f_doped_sellmeier','dataset':'fleming1983_F_2percent'}
        mesh=build_mesh(d);a=solve(d,mesh,n_modes=2,target_neff=1.4685,max_sample_points=8)
        b=copy.deepcopy(d);n=index(d['materials']['background'],d['wavelength_nm'])
        b['materials']['background']={'model':'constant','n':n.real,'kappa':n.imag}
        ref=solve(b,mesh,n_modes=2,target_neff=1.4685,max_sample_points=8)
        for x,y in zip(a['modes'],ref['modes']):
            self.assertAlmostEqual(x['neff_real'],y['neff_real'],places=10)
            self.assertLess(x['residual_relative'],1e-7)

if __name__=='__main__':unittest.main()
