import test from 'node:test';
import assert from 'node:assert/strict';
import * as THREE from '../vendor/three.module.js';
import {createEquipmentFactory} from './equipment-factory.mjs';
import {createBlenderDetail,blenderModelFor} from './blender-detail.mjs';
const boxGeometry=new THREE.BoxGeometry(1,1,1),material=color=>new THREE.MeshStandardMaterial({color});
function cube(parent,x,y,z,w,h,d,color){const m=new THREE.Mesh(boxGeometry,material(color));m.position.set(x,y+h/2,z);m.scale.set(w,h,d);parent.add(m);return m;}
function cylinder(parent,x,y,z,r,h,color){const m=new THREE.Mesh(new THREE.CylinderGeometry(r,r,h,16),material(color));m.position.set(x,y+h/2,z);parent.add(m);return m;}
const factory=createEquipmentFactory(THREE,{cube,cylinder,material,boxGeometry});
function withCanvas(run){
 const before=globalThis.document;
 globalThis.document={createElement(){const ctx=new Proxy({measureText:t=>({width:t.length*12})},{get(target,key){return key in target?target[key]:()=>{};}});return {getContext:()=>ctx};}};
 try{return run();}finally{globalThis.document=before;}
}
const cases=[
 ['site-sign','캠퍼스 안내','visitor-center-building','visitor-center-glass',11,5,3],
 ['gate','보안·출입','gate-lintel','card-scanner',9,3,3],
 ['metal-detector','Walk-through detector','gate-lintel','card-scanner',3.2,3.5,3.4],
 ['xray','Baggage scanner','baggage-scanner','xray-shield-curtain',8,3.5,3],
 ['entry-desk','Reception desk','counter','display-',4.2,2.2,1.8],
 ['visitor-locker','Visitor locker','identity-camera-head','identity-camera-display',2.6,2.4,3.8],
 ['visitor-mantrap','Visitor mantrap','mantrap-frame-','mantrap-card-reader',4,4,3],
 ['visitor-parking','Visitor parking',null,'visitor-car-body-',12,8,3.6]
];
for(const [id,type,shellName,kept,w,d,h] of cases)test(id+' keeps identity, readable signs and operational assemblies at near/medium LOD',async()=>{
 const asset={id,zone:'campus',type,name:id,w,d,h},snapshot=JSON.stringify(asset);
 const {lod}=withCanvas(()=>factory.build(asset)),g=new THREE.Group();g.add(lod);
 for(const level of lod.levels.slice(0,2)){
  for(const side of [-1,1]){
   const sign=level.object.getObjectByName('equipment-status:campus-product-'+side);assert.ok(sign);
   assert.equal(sign.material.side,THREE.FrontSide);assert.ok(new THREE.Vector3(0,0,1).applyQuaternion(sign.quaternion).z*side>.99);
  }
  if(id==='visitor-mantrap')for(const side of ['left','right'])assert.ok(level.object.getObjectByName('equipment-mantrap-open-door:'+side));
  let found=false;level.object.traverse(o=>{if(o.name.startsWith('equipment-part:'+kept))found=true;});assert.ok(found,'original operator/display/valve must remain');
 }
 const source=new THREE.Group(),kit=createBlenderDetail(THREE,{load:async()=>({scene:source})});
 kit.attach(lod.levels[0].object,asset,id);await new Promise(r=>setImmediate(r));
 if(shellName){let shell;lod.levels[0].object.traverse(o=>{if(o.name.startsWith('equipment-part:'+shellName))shell=o;});assert.ok(shell);assert.equal(shell.visible,false);}
 assert.equal(JSON.stringify(asset),snapshot);kit.dispose();
});

test('Campus model dispatch never changes other zones',()=>{
 assert.equal(blenderModelFor({id:'gate',zone:'ops'},'access-gate'),null);
 assert.equal(blenderModelFor({id:'visitor-mantrap',zone:'campus'},'biometric-mantrap'),'campus/mantrap-trim');
});
