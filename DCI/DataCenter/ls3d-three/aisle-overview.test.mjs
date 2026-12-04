import test from 'node:test';import assert from 'node:assert/strict';import {readFileSync} from 'node:fs';import vm from 'node:vm';
import * as THREE from '../vendor/three.module.js';import {aisleLayout,aisleCamera,createAisleOverview} from './aisle-overview.mjs';
const html=readFileSync(new URL('../LS_Datacenter_3D.html',import.meta.url),'utf8'),assets=[];
const data=vm.createContext({addAsset(zone,id,name,type,x,z,w,d,h){assets.push({zone,id,name,type,x:x+18,z:z+7,w,d,h});}});
vm.runInContext(html.slice(html.indexOf('const HALL_RACK_PITCH='),html.indexOf("addAsset('hall','tor-a'"))+'\n'+html.split('\n').find(l=>l.startsWith("for(let i=0;i<5;i++)addAsset('hall',i===0?'storage'")),data);
const layout=aisleLayout(assets);
test('overview follows actual rack positions and fills only clear gaps between rows',()=>{
 assert.equal(layout.racks.length,15);assert.deepEqual(layout.rows,[-2,7,16]);assert.deepEqual(layout.lanes.map(l=>l.z),[2.5,11.5]);
 for(const lane of layout.lanes)for(const rack of layout.racks)assert.ok(lane.z+lane.depth/2<=rack.z-rack.d/2||lane.z-lane.depth/2>=rack.z+rack.d/2);
 assert.equal(aisleLayout([]),null);
});
for(const aspect of [.45,1.6])test('ceiling camera fits both aisles and all rack rows at aspect '+aspect,()=>{
 const shot=aisleCamera(layout,aspect),camera=new THREE.PerspectiveCamera(45,aspect,.05,600);
 assert.ok(shot.pitch>1.56);camera.position.set(shot.target[0],shot.target[1]+Math.sin(shot.pitch)*shot.distance,shot.target[2]+Math.cos(shot.pitch)*shot.distance);camera.lookAt(...shot.target);camera.updateMatrixWorld();
 for(const sx of [-1,1])for(const sz of [-1,1]){const p=new THREE.Vector3(layout.center[0]+sx*layout.width/2,0,layout.center[2]+sz*layout.depth/2).project(camera);assert.ok(Math.abs(p.x)<1&&Math.abs(p.y)<1);}
});
test('dedicated overview contains only footprint rows, two readable lanes and disposes labels',()=>{
 const previous=globalThis.document;globalThis.document={createElement:()=>({getContext:()=>({fillText(){}})})};
 const cube=(parent,x,y,z,w,h,d)=>{const m=new THREE.Mesh(new THREE.BoxGeometry(w,h,d),new THREE.MeshBasicMaterial());m.position.set(x,y+h/2,z);parent.add(m);return m;};
 try{const kit=createAisleOverview(THREE,{cube});kit.update(layout,true);assert.equal(kit.root.visible,true);
 for(const kind of ['cold','hot']){const lane=kit.root.getObjectByName('aisle-lane:'+kind),label=kit.root.getObjectByName('aisle-label:'+kind);assert.ok(lane&&label);assert.ok(new THREE.Vector3(0,0,1).applyQuaternion(label.quaternion).y>.99);}
 assert.equal(kit.root.children.filter(o=>o.name.startsWith('aisle-rack:')).length,15);const count=kit.root.children.length;kit.update(layout,true);assert.equal(kit.root.children.length,count);
 const texture=kit.root.getObjectByName('aisle-label:cold').material.map;let disposed=0;texture.addEventListener('dispose',()=>disposed++);kit.update(null,false);assert.equal(kit.root.visible,false);kit.dispose();assert.equal(disposed,1);
 }finally{globalThis.document=previous;}
});
test('both actual checklist handlers start the ceiling view and show the same two-aisle layout',()=>{
 for(const task of [0,1]){
 const a={id:task?'tor-b':'tor-a',zone:'hall',x:27,z:-6,w:2.7,d:3,h:6},els=new Map();const el=id=>{if(!els.has(id))els.set(id,{style:{},getBoundingClientRect:()=>({width:390,height:600})});return els.get(id);};
 const c=vm.createContext({index:5,task,tourFocus:null,rackIsolateActive:false,closeDetail(){},pressedKeys:new Set(),assetMap:new Map([[a.id,a]]),steps:Array.from({length:6},()=>['','',[[a.id],[a.id]]]),el,baseSet(){},basePick(){},baseAssets:()=>assets,walk:true,workerViewId:null,walkPitch:0,showRoof:false,showSection:false,gateDemoStart:null,internal:false,tourOrbit(asset,yaw,pitch,distance,target){c.shot={yaw,pitch,distance,target:Array.from(target)};c.walk=false;}});
 vm.runInContext(html.slice(html.indexOf('function position(target=task)'),html.indexOf('\nfunction focusChecklistTask')),c);c.position(task);
 assert.equal(c.walk,false);assert.equal(c.tourFocus,task?'hot':'cold');const expected=aisleCamera(layout,390/600);assert.ok(Math.abs(c.shot.distance-expected.distance)<1e-8);assert.deepEqual(c.shot.target,expected.target);assert.equal(c.shot.pitch,expected.pitch);
 }
});
