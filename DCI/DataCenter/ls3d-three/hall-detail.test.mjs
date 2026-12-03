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
for(const type of ['GPU server rack','Storage rack','Top-of-Rack switch','ODF'])test(type+' frame upgrade preserves part identity and moving assemblies',async()=>{
 const a={id:type,zone:'hall',type,w:3,d:3,h:6},g=new THREE.Group(),high=new THREE.Group(),scene=new THREE.Scene();scene.add(g);g.add(high);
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
test('three Hall tray assets are open cable trays and Gray busway remains a busway',()=>{
 const factory=createEquipmentFactory(THREE,{cube,cylinder,material,boxGeometry});
 for(const id of ['fiber-tray','utp-tray','power-tray']){
  const a={id,zone:'hall',type:'Fiber cable tray',w:7,d:2,h:4.9};
  const {lod,kind}=factory.build(a);assert.equal(kind,'cable-tray');
  for(const level of lod.levels.slice(0,2)){
   assert.ok(level.object.getObjectByName('equipment-part:tray-side-rail--1'));
   assert.ok(level.object.getObjectByName('equipment-part:tray-ladder-rung-14'));
   assert.ok(level.object.getObjectByName('equipment-part:tray-cable-5'));
   assert.equal(level.object.getObjectByName('equipment-part:busway-tapoff-breaker'),undefined);
  }
 }
 assert.equal(factory.classify({id:'cable-tray',zone:'gray',type:'Busway'}),'busway');
});
test('late rack detail waits until cable-only inspection releases visibility ownership',async()=>{
 const a={id:'rack',zone:'hall',w:3,h:6,d:3},g=new THREE.Group(),high=new THREE.Group(),scene=new THREE.Scene();scene.add(g);g.add(high);
 const frame=new THREE.Group(),old=new THREE.Mesh(boxGeometry,material('#333333'));old.name='rack-shape:top-plate';high.add(frame);frame.add(old);
 let inspecting=true;const loader=createBlenderDetail(THREE,{load:async()=>({scene:new THREE.Group()})});
 loader.attach(frame,a,'rack-frame',{canAttach:()=>!inspecting});await flush();
 assert.equal(old.visible,true);assert.equal(frame.children.length,1);loader.flush();assert.equal(frame.children.length,1);
 inspecting=false;loader.flush();assert.equal(old.visible,false);assert.equal(frame.children.length,2);loader.dispose();
});
