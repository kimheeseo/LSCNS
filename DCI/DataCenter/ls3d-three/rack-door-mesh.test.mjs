import test from 'node:test';
import assert from 'node:assert/strict';
import * as THREE from '../vendor/three.module.js';
import {createEquipmentFactory} from './equipment-factory.mjs';
import {createBlenderDetail,blenderModelFor} from './blender-detail.mjs';
const boxGeometry=new THREE.BoxGeometry(1,1,1),material=color=>new THREE.MeshStandardMaterial({color});
function cube(parent,x,y,z,w,h,d,color){const m=new THREE.Mesh(boxGeometry,material(color));m.position.set(x,y+h/2,z);m.scale.set(w,h,d);parent.add(m);return m;}
function cylinder(parent,x,y,z,r,h,color){const m=new THREE.Mesh(new THREE.CylinderGeometry(r,r,h,16),material(color));m.position.set(x,y+h/2,z);parent.add(m);return m;}

import {createRackComponentKit} from './rack-components.mjs';
test('browser door skins use 82% alpha-tested openings and never intercept internal picking',()=>{
 const before=globalThis.document;
 const fills=[];const ctx=new Proxy({measureText:t=>({width:t.length*12}),fillRect(...v){fills.push([this.fillStyle,...v]);}},{get(t,k){return k in t?t[k]:()=>{};}});
 globalThis.document={createElement:()=>({getContext:()=>ctx})};
 try{
  const root=new THREE.Group();createRackComponentKit(THREE,{cube}).build(root,{id:'compute',type:'Compute rack',w:3,d:3,h:6});
  const skins=[];root.traverse(o=>{if(o.userData.rackDoorPerforated)skins.push(o);});assert.equal(skins.length,2);
  for(const skin of skins){
   assert.equal(skin.material.alphaTest,.5);assert.ok(skin.material.alphaMap.isCanvasTexture);
   assert.equal(skin.material.transparent,false);assert.ok(Math.abs(skin.userData.illustrativeOpenArea-.82)<.002);
   const hits=[];skin.raycast(new THREE.Raycaster(),hits);assert.deepEqual(hits,[]);
   assert.equal(skin.userData.ownedTexture,skin.material.alphaMap);
  }
  assert.equal(fills.filter(([color,x,y,w,h])=>color==='#ffffff'&&w===3&&h===64).length,4);
 }finally{globalThis.document=before;}
});
