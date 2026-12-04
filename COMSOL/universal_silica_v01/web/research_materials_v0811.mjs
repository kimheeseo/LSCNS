/** Design checks only. Vector solving and Sellmeier evaluation run in Python. */
export const DOPED_DATASETS=Object.freeze({
 fleming1983_F_1percent:{model:'f_doped_sellmeier',range:[400,1700]},
 fleming1983_F_2percent:{model:'f_doped_sellmeier',range:[400,1700]},
});
const finite=v=>typeof v==='number'&&Number.isFinite(v);
export function validateDopedMaterial(m,nm){
 if(!['ge_doped_sellmeier','f_doped_sellmeier'].includes(m?.model))return m;
 let interval;
 if(Object.hasOwn(m,'dataset')){
  if(Object.hasOwn(m,'sellmeier'))throw Error('choose dataset OR sellmeier');
  const spec=DOPED_DATASETS[m.dataset];
  if(!spec||spec.model!==m.model)throw Error('unknown/incompatible doped dataset');
  if(['concentration','concentration_unit','mixing_model'].some(k=>Object.hasOwn(m,k)))throw Error('dataset fixes composition; no mol%/wt% conversion or interpolation');
  interval=spec.range;
 }else{
  const s=m.sellmeier,required=['B','resonance_um','wavelength_range_nm','source_url','composition','verification_status'];
  if(!s||typeof s!=='object'||required.some(k=>!Object.hasOwn(s,k))||Object.keys(s).length!==required.length)throw Error('TODO: source-specific Ge/F Sellmeier coefficients required');
  if(s.verification_status!=='user_supplied_unverified')throw Error('user coefficients are unverified');
  for(const k of ['B','resonance_um'])if(!Array.isArray(s[k])||s[k].length!==3||!s[k].every(finite))throw Error(k+': three finite coefficients required');
  if(s.resonance_um.some(v=>v<=0))throw Error('positive resonance wavelengths required');
  if(typeof s.source_url!=='string'||!/^https?:\/\//.test(s.source_url)||s.source_url.length>2000)throw Error('explicit source_url required');
  const c=s.composition;
  if(!c||Object.keys(c).sort().join(',')!=='dopant,unit,value'||c.dopant!==(m.model==='ge_doped_sellmeier'?'GeO2':'F')||!finite(c.value)||c.value<=0||c.value>=100||!['mol%','wt%'].includes(c.unit))throw Error('composition requires matching dopant, value and mol%/wt%');
  interval=s.wavelength_range_nm;
 }
 if(!Array.isArray(interval)||interval.length!==2||!interval.every(finite)||interval[0]<250||interval[1]>3500||interval[0]>=interval[1]||!finite(nm)||nm<interval[0]||nm>interval[1])throw Error('doped Sellmeier wavelength range exceeded; no extrapolation');
 return m;
}
