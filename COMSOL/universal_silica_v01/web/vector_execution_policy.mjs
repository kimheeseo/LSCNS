/** Production UI: scalar/radial instant solves; general vector solves use Python.
 * Historical JS engines remain importable for reproducibility. The legacy UI
 * may be opted into before module load with LSWaveFeatures.legacyBrowserVector.
 */
export const legacyBrowserVectorEnabled=()=>globalThis.LSWaveFeatures?.legacyBrowserVector===true;
export const PYTHON_VECTOR_NOTICE='일반 2D 벡터 계산은 Python/Colab에서 실행하세요. 웹 즉시 계산은 기존 scalar/radial 범위이며, 벡터 결과 JSON은 STEP 3에서 가져옵니다.';
export function requireBrowserVectorOptIn(){if(!legacyBrowserVectorEnabled())throw Error(PYTHON_VECTOR_NOTICE)}
function enforce(){
 if(legacyBrowserVectorEnabled())return;
 for(const id of ['m3-run','m3v7-run','vb-run','vb-sweep-run','vb-grid-study','vb-pml-study','vb-bend-study','vb-subpixel-study','vb-abs-study']){
  const e=document.getElementById(id);if(e){e.disabled=true;e.title=PYTHON_VECTOR_NOTICE;e.dataset.pythonOnly='true'}
 }
 for(const id of ['m3-state','m3v7-status','vb-status']){
  const e=document.getElementById(id);if(e&&!e.dataset.pythonPolicy){e.dataset.pythonPolicy='true';e.textContent=PYTHON_VECTOR_NOTICE}
 }
}
function mount(){if(legacyBrowserVectorEnabled())return;enforce();new MutationObserver(enforce).observe(document.body,{childList:true,subtree:true})}
if(typeof document!=='undefined'){
 if(document.readyState==='loading')document.addEventListener('DOMContentLoaded',mount,{once:true});else mount();
}
