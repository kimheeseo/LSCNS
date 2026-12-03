import test from 'node:test';
import assert from 'node:assert/strict';
import * as THREE from '../vendor/three.module.js';
import {createArchitectureKit,usesDedicatedAisles} from './architecture.mjs';
import {createEquipmentFactory} from './equipment-factory.mjs';
import {blenderModelFor} from './blender-detail.mjs';
const geometry=new THREE.BoxGeometry(1,1,1),material=color=>new THREE.MeshStandardMaterial({color});
function cube(parent,x,y,z,w,h,d,color){const m=new THREE.Mesh(geometry,material(color));m.position.set(x,y+h/2,z);m.scale.set(w,h,d);parent.add(m);return m;}
function cylinder(parent,x,y,z,r,h,color){const m=new THREE.Mesh(new THREE.CylinderGeometry(r,r,h,12),material(color));m.position.set(x,y+h/2,z);parent.add(m);return m;}
function names(root){const out=[];root.traverse(o=>out.push(o.name));return out;}
test('company room has no dedicated aisle stencil/path while AI and onprem Hall retain aisles',()=>{
 const z={id:'hall',pos:[0,0],size:[50,42],name:'Data Hall'};
 for(const mode of ['server-room','aidc','onprem']){
  const root=new THREE.Group();createArchitectureKit(THREE,{cube}).build(root,[z],mode,'hall');
  const lanes=names(root).filter(x=>x.startsWith('arch:path:cold-hot-aisle-'));
  assert.equal(lanes.length,mode==='server-room'?0:3);
  if(mode==='server-room'){
   assert.ok(names(root).includes('arch:path:server-room-service-access--4.7'));
   const beam=root.getObjectByName('arch:beam:primary-beam-z--1');assert.ok(beam.position.y<7);
   assert.equal(root.children.length,1,'campus is absent from company room');
  }
 }
 assert.equal(usesDedicatedAisles('server-room','hall'),false);assert.equal(usesDedicatedAisles('aidc','hall'),true);
 assert.equal(usesDedicatedAisles('aidc','ops'),false);
});
test('company assets select their own compact models without changing Data Hall routes',()=>{
 for(const kind of ['rack-frame','ups','pdu','air-handler'])assert.equal(blenderModelFor({id:'company-example',zone:'hall'},kind),'server-room/'+kind);
 assert.equal(blenderModelFor({id:'gpu-0-0',zone:'hall'},'rack-frame'),'hall/rack-frame');
 assert.equal(blenderModelFor({id:'crah-a',zone:'hall'},'air-handler'),'hall/air-handler');
 assert.equal(blenderModelFor({id:'ups-a',zone:'gray'},'ups'),'gray/ups');
});
test('company cooling/power plaques face outward and do not claim DATA HALL',()=>{
 const old=globalThis.document;
 globalThis.document={createElement(){return {getContext(){return new Proxy({measureText:t=>({width:t.length*12})},{get(t,k){return k in t?t[k]:()=>{};}});}};}};
 try{
  const factory=createEquipmentFactory(THREE,{cube,cylinder,material,boxGeometry:geometry});
  for(const [id,type] of [['company-ups','UPS'],['company-pdu','PDU'],['company-crac','Air handling']]){
   const asset={id,zone:'hall',type,w:3,d:3,h:3},snapshot=JSON.stringify(asset),{lod}=factory.build(asset);
   for(const level of lod.levels.slice(0,2))for(const side of [-1,1]){
    const label=level.object.getObjectByName('equipment-status:company-product-'+side);assert.ok(label);assert.equal(label.material.side,THREE.FrontSide);
    assert.ok(new THREE.Vector3(0,0,1).applyQuaternion(label.quaternion).z*side>.99);
    assert.equal(level.object.getObjectByName('equipment-status:crah-product-'+side),undefined);
   }
   assert.equal(JSON.stringify(asset),snapshot);
  }
 }finally{globalThis.document=old;}
});
