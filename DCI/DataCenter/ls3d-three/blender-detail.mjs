// Authored in Blender; supplemental hardware never replaces interactive parts.
const supported = new Set(['ups', 'switchgear', 'ats', 'pdu']);
export function createBlenderDetail(THREE, {load = async url => {
  const {GLTFLoader} = await import('three/addons/loaders/GLTFLoader.js');
  return new GLTFLoader().loadAsync(url);
}} = {}) {
  let pending, template, disposed = false;
  const diagnostic = {status:'idle', attached:0, error:null};
  function attach(parent, asset, kind, {isAlive=()=>true} = {}) {
    if (!supported.has(kind) || disposed) return;
    if (!pending) {
      diagnostic.status='loading';
      pending=load(new URL('../assets/blender/cabinet-detail.glb',import.meta.url).href)
        .then(gltf=>{template=gltf.scene;diagnostic.status='ready';return template;})
        .catch(error=>{diagnostic.status='failed';diagnostic.error=String(error);return null;});
    }
    // Capture the LOD so a removed/rebuilt asset cannot receive a stale result.
    const owner=parent.parent;
    pending.then(source=>{
      if (!source || disposed || !isAlive() || parent.parent!==owner || !owner?.parent) return;
      const detail=source.clone(true);
      detail.name='blender-cabinet-detail:'+asset.id;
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
      parent.add(detail);diagnostic.attached++;
    });
  }
  function dispose(){
    disposed=true;
    pending?.then(()=>template?.traverse(object=>{
      object.geometry?.dispose();
      const mats=Array.isArray(object.material)?object.material:[object.material];
      for(const mat of mats)mat?.dispose();
    }));
  }
  return {attach,dispose,diagnostic};
}
