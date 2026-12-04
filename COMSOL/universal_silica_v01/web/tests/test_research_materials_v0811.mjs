import test from 'node:test';import assert from 'node:assert/strict';import fs from 'node:fs';
import {validateDopedMaterial,DOPED_DATASETS} from '../research_materials_v0811.mjs';
import {legacyBrowserVectorEnabled,requireBrowserVectorOptIn} from '../vector_execution_policy.mjs';
const catalog=JSON.parse(fs.readFileSync(new URL('../../fiber_research_v1/sellmeier_sources.json',import.meta.url)));
test('legacy browser vector UI requires explicit pre-load opt-in',()=>{
 assert.equal(legacyBrowserVectorEnabled(),false);assert.throws(()=>requireBrowserVectorOptIn(),/Python/);
 globalThis.LSWaveFeatures={legacyBrowserVector:true};assert.equal(legacyBrowserVectorEnabled(),true);assert.doesNotThrow(requireBrowserVectorOptIn);delete globalThis.LSWaveFeatures;
});
test('web and Python dataset catalog agree and old materials remain accepted',()=>{
 assert.deepEqual(Object.keys(DOPED_DATASETS).sort(),Object.keys(catalog.datasets).sort());
 for(const [key,s] of Object.entries(catalog.datasets)){assert.deepEqual(DOPED_DATASETS[key].range,s.wavelength_range_nm);assert.equal(validateDopedMaterial({model:s.model,dataset:key},1550).dataset,key)}
 assert.deepEqual(validateDopedMaterial({model:'pure_silica'},1550),{model:'pure_silica'});
});
test('Ge/F checks reject made-up sources, conversions, versions and extrapolation',()=>{
 assert.throws(()=>validateDopedMaterial({model:'ge_doped_sellmeier'},1550),/TODO/);
 const f={model:'f_doped_sellmeier',dataset:'fleming1983_F_1percent'};
 for(const bad of [{...f,concentration_unit:'wt%'},{...f,dataset:'unknown'},{...f,model:'ge_doped_sellmeier'}])assert.throws(()=>validateDopedMaterial(bad,1550));
 assert.throws(()=>validateDopedMaterial(f,1701));
 const m={model:'ge_doped_sellmeier',sellmeier:{B:[1,1,1],resonance_um:[.01,.1,10],wavelength_range_nm:[400,1700],source_url:'https://example.invalid/test-only',composition:{dopant:'GeO2',value:5,unit:'mol%'},verification_status:'user_supplied_unverified'}};
 assert.equal(validateDopedMaterial(m,1550),m);m.sellmeier.verification_status='verified';assert.throws(()=>validateDopedMaterial(m,1550));
});
