// Blender static shells/detail preserve all existing interactive parts.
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
const coolingParts={
  'cooling-tower': /^(equipment-part:(tower-filled-media|fan-protective-grille)$|equipment-instance:louver-blades-)/,
  chiller: /^(equipment-part:(chiller-chassis|compressor-can-)|equipment-instance:condenser-coil-fins$)/,
  'water-tank': /^equipment-part:(water-tank-insulated-shell$|water-tank-band-|water-tank-manhole$)/,
  'pump-hx': /^(equipment-part:(heat-exchanger-frame$|circulation-pump-)|equipment-instance:heat-exchanger-plates$)/,
  cdu: /^equipment-part:cdu-case$/
};
const grayParts={
  ups: /^equipment-part:ups-white-chassis$/,
  'battery-bank': /^equipment-part:battery-cabinet$/,
  pdu: /^equipment-part:pdu-cabinet$/,
  cdu: /^equipment-part:cdu-case$/,
  busway: /^equipment-part:busway-aluminium-enclosure$/
};
const hallParts={
 'rack-frame': /^rack-shape:(upright-|right-side$|left-side$|top-plate$|bottom-plate$)/,
 'air-handler': /^equipment-part:crac-chassis$/,
 'cable-tray': /$^/
};
const networkParts={
 'rack-frame': hallParts['rack-frame'],
 network: /^equipment-part:network-cabinet$/,
 odf: /^equipment-part:odf-backboard$/
};
const opsModels={noc:'noc',security:'security',desk:'desk',spare:'maintenance',fire:'fire'};
const opsParts={
 noc: /^equipment-part:noc-console-(main|front)$/,
 security: /^equipment-part:security-reception-(table|front)$/,
 desk: /^equipment-part:(counter|desk-front)$/,
 spare: /^equipment-part:maintenance-bench-(top|front)$/,
 fire: /^equipment-part:suppression-cylinder-\d+$/
};
const campusModels={'site-sign':'visitor-center',gate:'portal','metal-detector':'portal',xray:'scanner','entry-desk':'reception','visitor-locker':'identity-camera','visitor-mantrap':'mantrap-trim','visitor-parking':'parking-detail'};
const campusParts={
 'site-sign':/^equipment-part:visitor-center-building$/,
 gate:/^equipment-part:gate-(post-|lintel$)/,
 'metal-detector':/^equipment-part:gate-(post-|lintel$)/,
 xray:/^equipment-part:baggage-scanner$/,
 'entry-desk':/^equipment-part:(counter|desk-front)$/,
 'visitor-locker':/^equipment-part:identity-camera-(upright|head)$/,
 'visitor-mantrap':/^equipment-part:mantrap-frame-/,
 'visitor-parking':/$^/
};
const serverRoomParts={
 'rack-frame':hallParts['rack-frame'],ups:/^equipment-part:ups-white-chassis$/,
 pdu:/^equipment-part:pdu-cabinet$/,'air-handler':/^equipment-part:crac-chassis$/
};
function isCompanyAsset(asset){return asset.zone==='hall' && String(asset.id||'').startsWith('company-');}
export function blenderModelFor(asset,kind){
  if(asset.zone==='campus' && campusModels[asset.id])return 'campus/'+campusModels[asset.id];
  if(isCompanyAsset(asset) && serverRoomParts[kind])return 'server-room/'+kind;
  if(asset.zone==='ops' && opsModels[asset.id])return 'ops/'+opsModels[asset.id];
  if(asset.zone==='network' && networkParts[kind])return 'network/'+kind;
  if(asset.zone==='hall' && hallParts[kind])return 'hall/'+kind;
  if(asset.zone==='gray' && grayParts[kind])return 'gray/'+kind;
  if(asset.zone==='cooling' && coolingParts[kind])return 'cooling/'+kind;
  if(asset.zone==='utility' && utilityParts[kind])return 'utility/'+kind;
  return supported.has(kind)?'cabinet-detail':null;
}
export function createBlenderDetail(THREE, {load = async url => {
  const {GLTFLoader} = await import('three/addons/loaders/GLTFLoader.js');
  return new GLTFLoader().loadAsync(url);
}} = {}) {
  const models=new Map(),deferred=new Set();
  let disposed = false;
  const diagnostic = {status:'idle', attached:0, error:null};
  function attach(parent, asset, kind, {isAlive=()=>true,canAttach=()=>true,part=null} = {}) {
    const model=blenderModelFor(asset,kind);
    if (!model || disposed) return;
    if (!models.has(model)) {
      diagnostic.status='loading';
      const url=new URL('../assets/blender/'+model+'.glb',import.meta.url);
      if(model==='gray/busway')url.searchParams.set('v','20261203-busway-label-v5');
      const pending=load(url.href)
        .then(gltf=>{diagnostic.status='ready';return gltf.scene;})
        .catch(error=>{diagnostic.status='failed';diagnostic.error=String(error);return null;});
      models.set(model,pending);
    }
    const pending=models.get(model);
    // Capture the LOD so a removed/rebuilt asset cannot receive a stale result.
    const owner=parent.parent;
    pending.then(source=>{
      const apply=()=>{
      if (!source || disposed || !isAlive() || parent.parent!==owner || !owner?.parent) return true;
      if(!canAttach())return false;
      const detail=source.clone(true);
      detail.name='blender-detail:'+asset.id;
      detail.scale.set(asset.w,asset.h,asset.d);
      detail.traverse(object=>{
        object.userData={...object.userData,assetId:asset.id};
        if(part){object.userData.partId=part.id;object.userData.rackPart=part;}
        if(object.isMesh){
          // The host owns and disposes each asset independently.
          object.geometry=object.geometry.clone();
          object.material=Array.isArray(object.material)?object.material.map(m=>m.clone()):object.material.clone();
          object.castShadow=true;object.receiveShadow=true;
        }
      });
      const replaced=asset.zone==='campus'?campusParts[asset.id]:isCompanyAsset(asset)?serverRoomParts[kind]:asset.zone==='utility'?utilityParts[kind]:asset.zone==='cooling'?coolingParts[kind]:asset.zone==='gray'?grayParts[kind]:asset.zone==='hall'?hallParts[kind]:asset.zone==='network'?networkParts[kind]:asset.zone==='ops'?opsParts[asset.id]:null;
      if(replaced)parent.traverse(object=>{
        if(replaced.test(object.name))object.visible=false;
      });
      parent.add(detail);diagnostic.attached++;return true;
      };
      if(!apply())deferred.add(apply);
    });
  }
  function dispose(){
    disposed=true;deferred.clear();
    for(const pending of models.values())pending.then(template=>template?.traverse(object=>{
      object.geometry?.dispose();
      const mats=Array.isArray(object.material)?object.material:[object.material];
      for(const mat of mats)mat?.dispose();
    }));
  }
  function flush(){for(const apply of deferred)if(apply())deferred.delete(apply);}
  return {attach,flush,dispose,diagnostic};
}
