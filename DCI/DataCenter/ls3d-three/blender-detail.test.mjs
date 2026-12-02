import test from 'node:test';
import assert from 'node:assert/strict';
import * as THREE from '../vendor/three.module.js';
import {createBlenderDetail} from './blender-detail.mjs';
const flush=()=>new Promise(resolve=>setImmediate(resolve));
function fixture(){
  const root=new THREE.Group(),lod=new THREE.LOD(),high=new THREE.Group();
  root.add(lod);lod.addLevel(high,0);return {root,lod,high};
}
test('asynchronous Blender kit keeps asset identity and owns independent disposable meshes',async()=>{
  const source=new THREE.Group();source.add(new THREE.Mesh(new THREE.BoxGeometry(),new THREE.MeshStandardMaterial()));
  let calls=0;const kit=createBlenderDetail(THREE,{load:async()=>{calls++;return {scene:source};}});
  const a=fixture(),b=fixture();
  kit.attach(a.high,{id:'ups-a',w:2,h:3,d:4},'ups');
  kit.attach(b.high,{id:'ups-b',w:2,h:3,d:4},'ups');
  await flush();assert.equal(calls,1);
  const detail=a.high.children[0],mesh=detail.children[0];
  assert.deepEqual(detail.scale.toArray(),[2,3,4]);assert.equal(mesh.userData.assetId,'ups-a');
  assert.notEqual(mesh.geometry,b.high.children[0].children[0].geometry);
  assert.notEqual(mesh.material,source.children[0].material);
  kit.dispose();
});
test('removed assets and disposed scenes never receive late models',async()=>{
  let resolve;const kit=createBlenderDetail(THREE,{load:()=>new Promise(r=>resolve=r)});
  const a=fixture();let alive=true;kit.attach(a.high,{id:'removed',w:1,h:1,d:1},'ats',{isAlive:()=>alive});
  alive=false;resolve({scene:new THREE.Group()});await flush();
  assert.equal(a.high.children.length,0);
});
test('missing GLB preserves procedural equipment and reports failure without rejecting',async()=>{
  const a=fixture(),kit=createBlenderDetail(THREE,{load:async()=>{throw Error('404');}});
  kit.attach(a.high,{id:'test'},'pdu');await flush();
  assert.equal(kit.diagnostic.status,'failed');assert.equal(a.high.children.length,0);kit.dispose();
});
