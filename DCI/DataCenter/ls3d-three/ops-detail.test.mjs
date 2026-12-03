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
 ['noc','NOC monitoring','noc-console-main','noc-operator-head-',7,5,3],
 ['security','Security','security-reception-table','security-operator-head',5,5,3],
 ['desk','Desk','counter','display-',7,3,3],
 ['spare','Maintenance','maintenance-bench-top','maintenance-worker-head',7,3,3],
 ['fire','Fire suppression','suppression-cylinder-0','valve-0',4,4,4]
];
for(const [id,type,shellName,kept,w,d,h] of cases)test(id+' keeps identity, readable signs and operational assemblies at near/medium LOD',async()=>{
 const asset={id,zone:'ops',type,name:id,w,d,h},snapshot=JSON.stringify(asset);
 const {lod}=withCanvas(()=>factory.build(asset)),g=new THREE.Group();g.add(lod);
 for(const level of lod.levels.slice(0,2)){
  for(const side of [-1,1]){
   const sign=level.object.getObjectByName('equipment-status:ops-product-'+side);assert.ok(sign);
   assert.equal(sign.material.side,THREE.FrontSide);assert.ok(new THREE.Vector3(0,0,1).applyQuaternion(sign.quaternion).z*side>.99);
  }
  let found=false;level.object.traverse(o=>{if(o.name.startsWith('equipment-part:'+kept))found=true;});assert.ok(found,'original operator/display/valve must remain');
 }
 const source=new THREE.Group(),kit=createBlenderDetail(THREE,{load:async()=>({scene:source})});
 kit.attach(lod.levels[0].object,asset,id);await new Promise(r=>setImmediate(r));
 assert.equal(lod.levels[0].object.getObjectByName('equipment-part:'+shellName).visible,false);
 assert.equal(JSON.stringify(asset),snapshot);kit.dispose();
});
test('maintenance cartons rest on the bench and worker animation metadata is retained',()=>{
 const {lod}=withCanvas(()=>factory.build({id:'spare',zone:'ops',type:'Maintenance',w:7,d:3,h:3}));
 for(const level of lod.levels.slice(0,2)){
  const box=level.object.getObjectByName('equipment-part:maintenance-carton-0');assert.ok(Math.abs(box.position.y-box.scale.y/2-.73)<1e-8);
  const worker=level.object.getObjectByName('equipment-maintenance-technician');assert.ok(worker.userData.maintenanceAnimation);assert.ok(worker.getObjectByName('maintenance-carrying-carton'));
 }
});
test('NOC wall textures have disposal ownership, and display is in front of its backing',()=>{
 const {lod}=withCanvas(()=>factory.build({id:'noc',zone:'ops',type:'NOC monitoring',w:7,d:5,h:3}));
 const high=lod.levels[0].object;assert.ok(high.getObjectByName('equipment-noc-display:cctv-wall').userData.ownedTexture);
 const screen=high.getObjectByName('equipment-part:noc-console-monitor-live--1.4000000000000001')||high.children.find(x=>x.name.startsWith('equipment-part:noc-console-monitor-live-'));
 const monitor=high.children.find(x=>x.name.startsWith('equipment-part:noc-console-monitor-')&&!x.name.includes('-live-'));
 assert.ok(screen.position.z-screen.scale.z/2>monitor.position.z+monitor.scale.z/2);
 assert.equal(blenderModelFor({id:'noc',zone:'campus'},'control-desk'),null);
 assert.equal(blenderModelFor({id:'spare',zone:'ops'},'maintenance'),'ops/maintenance');
});
