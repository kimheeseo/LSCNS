// Authored in Blender; supplemental hardware never replaces interactive parts.
const supported = new Set(['ups', 'switchgear', 'ats', 'pdu']);
// Replace static shells only after a complete GLB load. Operational labels,
// status LEDs, transfer handle and smoke retain the original host ownership.
const utilityParts = {
  transformer: /^(equipment-part:(oil-filled-main-tank|porcelain-bushing-|bushing-terminal-|transformer-radiator-header-)|equipment-instance:transformer-radiator-fins-)/,
  switchgear: /^equipment-part:metalclad-main$/,
  generator: /^equipment-part:diesel-generator-housing$/,
  ats: /^equipment-part:ats-cabinet$/,
  'fuel-tank': /^equipment-part:fuel-cyl-tank$/
};
export function blenderModelFor(asset,kind){
  if(asset.zone==='utility' && utilityParts[kind])return 'utility/'+kind;
  return supported.has(kind)?'cabinet-detail':null;
}
export function createBlenderDetail(THREE, {load = async url => {
  const {GLTFLoader} = await import('three/addons/loaders/GLTFLoader.js');
  return new GLTFLoader().loadAsync(url);
}} = {}) {
  const models=new Map();
  let disposed = false;
  const diagnostic = {status:'idle', attached:0, error:null};
  function attach(parent, asset, kind, {isAlive=()=>true} = {}) {
    const model=blenderModelFor(asset,kind);
    if (!model || disposed) return;
    if (!models.has(model)) {
      diagnostic.status='loading';
      const pending=load(new URL('../assets/blender/'+model+'.glb',import.meta.url).href)
        .then(gltf=>{diagnostic.status='ready';return gltf.scene;})
        .catch(error=>{diagnostic.status='failed';diagnostic.error=String(error);return null;});
      models.set(model,pending);
    }
    const pending=models.get(model);
    // Capture the LOD so a removed/rebuilt asset cannot receive a stale result.
    const owner=parent.parent;
    pending.then(source=>{
      if (!source || disposed || !isAlive() || parent.parent!==owner || !owner?.parent) return;
      const detail=source.clone(true);
      detail.name='blender-detail:'+asset.id;
      detail.scale.set(asset.w,asset.h,asset.d);
      detail.traverse(object=>{
        object.userData={...object.userData,assetId:asset.id};
        if(object.isMesh){
          // The host owns and disposes each asset independently.
          object.geometry=object.geometry.clone();
          object.material=Array.isArray(object.material)?object.material.map(m=>m.clone()):object.material.clone();
          object.castShadow=true;object.receiveShadow=true;
        }
      });
      if(asset.zone==='utility' && utilityParts[kind])parent.traverse(object=>{
        if(utilityParts[kind].test(object.name))object.visible=false;
      });
      parent.add(detail);diagnostic.attached++;
    });
  }
  function dispose(){
    disposed=true;
    for(const pending of models.values())pending.then(template=>template?.traverse(object=>{
      object.geometry?.dispose();
      const mats=Array.isArray(object.material)?object.material:[object.material];
      for(const mat of mats)mat?.dispose();
    }));
  }
  return {attach,dispose,diagnostic};
}
