import test from 'node:test';
import assert from 'node:assert/strict';
import * as THREE from '../vendor/three.module.js';
import {createEquipmentFactory} from './equipment-factory.mjs';
function build(type){
 const before=globalThis.document;
 globalThis.document={createElement(){return {getContext(){return {fillRect(){},strokeRect(){},fillText(){},scale(){},measureText(t){return {width:t.length*12};}};}};}};
 try{
  const boxGeometry=new THREE.BoxGeometry(1,1,1);
  const material=color=>new THREE.MeshStandardMaterial({color});
  function cube(parent,x,y,z,w,h,d,color){const m=new THREE.Mesh(boxGeometry,material(color));m.position.set(x,y+h/2,z);m.scale.set(w,h,d);parent.add(m);return m;}
  function cylinder(parent,x,y,z,r,h,color){const m=new THREE.Mesh(new THREE.CylinderGeometry(r,r,h,16),material(color));m.position.set(x,y+h/2,z);parent.add(m);return m;}
  return createEquipmentFactory(THREE,{cube,cylinder,material,boxGeometry}).build({id:type,type,w:7,h:4,d:4});
 }finally{globalThis.document=before;}
}
test('water tank labels have separate readable outward faces in both high and medium LOD',()=>{
 const {lod}=build('Water tank');
 for(const level of lod.levels.slice(0,2))for(const side of [-1,1])for(const prefix of ['equipment-status:water-tank-level-','equipment-decal:water-tank-label-']){
  const label=level.object.getObjectByName(prefix+side);assert.ok(label);
  assert.equal(label.material.side,THREE.FrontSide);
  const normal=new THREE.Vector3(0,0,1).applyQuaternion(label.quaternion);
  assert.ok(normal.z*side>.99);assert.ok(label.position.z*side>0);
 }
});
test('chiller has a front-facing temperature display as well as existing rear HMI',()=>{
 const {lod}=build('Chiller');for(const level of lod.levels.slice(0,2)){
  const front=level.object.getObjectByName('equipment-status:chiller-runtime-front');
  assert.ok(front);assert.ok(front.position.z<0);assert.equal(front.rotation.y,Math.PI);
  assert.ok(level.object.getObjectByName('equipment-status:chiller-runtime-rear'));
 }
});
test('busduct is a long narrow enclosed rail with layered copper, plug-in ports and readable names',()=>{
 const {lod}=build('Busway');for(const level of lod.levels.slice(0,2)){
  const root=level.object,shell=root.getObjectByName('equipment-part:busway-aluminium-enclosure');
  assert.ok(shell.scale.x>shell.scale.z*15,'rail must not resemble a flat tray');
  for(let i=0;i<5;i++)assert.ok(root.getObjectByName('equipment-part:busway-copper-'+i));
  for(const side of [-1,1]){
   const label=root.getObjectByName('equipment-status:busway-product-'+side);assert.ok(label);assert.equal(label.material.side,THREE.FrontSide);
   assert.ok(new THREE.Vector3(0,0,1).applyQuaternion(label.quaternion).z*side>.99);
  }
  assert.ok(root.getObjectByName('equipment-part:busway-tapoff-breaker'));
 }
});
