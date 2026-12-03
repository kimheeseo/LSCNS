import test from 'node:test';
import assert from 'node:assert/strict';
import * as THREE from '../vendor/three.module.js';
import {createRackComponentKit} from './rack-components.mjs';
import {createBlenderDetail,blenderModelFor} from './blender-detail.mjs';
import {createEquipmentFactory} from './equipment-factory.mjs';
const flush=()=>new Promise(r=>setImmediate(r));
const boxGeometry=new THREE.BoxGeometry(1,1,1);
const material=color=>new THREE.MeshStandardMaterial({color});
function cube(parent,x,y,z,w,h,d,color){const m=new THREE.Mesh(boxGeometry,material(color));m.position.set(x,y+h/2,z);m.scale.set(w,h,d);parent.add(m);return m;}
function cylinder(parent,x,y,z,r,h,color){const m=new THREE.Mesh(new THREE.CylinderGeometry(r,r,h,12),material(color));m.position.set(x,y+h/2,z);parent.add(m);return m;}
for(const type of ['Core','Spine','Leaf','ODF','MMR rack'])test(type+' frame upgrade preserves part identity and moving assemblies',async()=>{
 const a={id:type,zone:'network',type,w:3,d:3,h:6},g=new THREE.Group(),high=new THREE.Group(),scene=new THREE.Scene();scene.add(g);g.add(high);
 const built=createRackComponentKit(THREE,{cube}).build(high,a),frame=high.children.find(x=>x.userData.rackPart?.kind==='frame');
 const before=built.parts.map(x=>x.id),hinge=built.moving.hinge,slide=built.moving.slide;
 const source=new THREE.Group();source.add(new THREE.Mesh(boxGeometry,new THREE.MeshStandardMaterial()));
 const loader=createBlenderDetail(THREE,{load:async()=>({scene:source})});
 loader.attach(frame,a,'rack-frame',{isAlive:()=>!!g.parent,part:frame.userData.rackPart});await flush();
 const detail=frame.children.find(x=>x.name==='blender-detail:'+a.id);assert.ok(detail);
 assert.equal(detail.children[0].userData.partId,frame.userData.partId);
 assert.equal(detail.children[0].userData.rackPart.id,frame.userData.partId);
 assert.deepEqual(built.parts.map(x=>x.id),before);assert.equal(built.moving.hinge,hinge);assert.equal(built.moving.slide,slide);
 assert.ok(hinge.visible);assert.equal(blenderModelFor({zone:'network'},'rack-frame'),'network/rack-frame');
 loader.dispose();
});
import {createMMRRoom} from './mmr-room.mjs';
test('MMR bay plaques face both directions, select their bay, and dispose textures on rebuild',()=>{
 const previous=globalThis.document;
 globalThis.document={createElement(){return {getContext(){return {fillRect(){},strokeRect(){},fillText(){}};}};}};
 try{
  const room=createMMRRoom(THREE,{cube}),zone={pos:[0,0],size:[30,25]},assets=['carrier','mmr','odf','core'].map(id=>({id,zone:'network'}));
  room.build(zone,assets,'aidc');
  for(const bay of ['carrier','handoff','cross-connect','core'])for(const side of [-1,1]){
   const label=room.root.getObjectByName('mmr:bay-label:'+bay+':'+side);assert.ok(label);assert.equal(label.userData.mmrBay,bay);
   assert.equal(label.material.side,THREE.FrontSide);assert.ok(new THREE.Vector3(0,0,1).applyQuaternion(label.quaternion).z*side>.99);
  }
  const label=room.root.getObjectByName('mmr:bay-label:carrier:1');let disposed=0;
  for(const resource of [label.geometry,label.material,label.material.map])resource.addEventListener('dispose',()=>disposed++);
  const before=room.summary().stats.patchPorts;assert.equal(before,128);
  room.build(zone,assets,'aidc',{showSection:true});assert.equal(disposed,3);
  assert.ok(room.toggleDoor('carrier')!==undefined);room.tick(.5);
  assert.ok(room.summary().doors.find(x=>x.id==='carrier').opening>0);
  assert.equal(room.selectLink('carrier-odf'),'carrier-odf');
  room.dispose();
 }finally{globalThis.document=previous;}
});
test('network enclosure models hide only static shell after loading and keep ports/patches visible',async()=>{
 for(const [kind,shellName] of [['network','network-cabinet'],['odf','odf-backboard']]){
  const root=new THREE.Group(),lod=new THREE.LOD(),high=new THREE.Group();root.add(lod);lod.addLevel(high,0);
  const shell=new THREE.Group(),ports=new THREE.Group();shell.name='equipment-part:'+shellName;ports.name='equipment-instance:network-ports';high.add(shell,ports);
  const loader=createBlenderDetail(THREE,{load:async()=>({scene:new THREE.Group()})});
  loader.attach(high,{id:kind,zone:'network',w:4,h:5,d:3},kind);await flush();assert.equal(shell.visible,false);assert.equal(ports.visible,true);loader.dispose();
 }
});
