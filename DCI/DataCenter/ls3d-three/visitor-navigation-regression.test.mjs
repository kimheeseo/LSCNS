import test from 'node:test';
import assert from 'node:assert/strict';
import vm from 'node:vm';
import {readFileSync} from 'node:fs';
import * as THREE from '../vendor/three.module.js';
import {createArchitectureKit} from './architecture.mjs';
import {createRackComponentKit} from './rack-components.mjs';
const html=readFileSync(new URL('../LS_Datacenter_3D.html',import.meta.url),'utf8');
function fixture(asset,index=3,width=1000){
 const elements=new Map();const el=id=>{if(!elements.has(id))elements.set(id,{style:{},classList:{remove(){}},getBoundingClientRect:()=>({width,height:600})});return elements.get(id);};
 const c=vm.createContext({active:true,index,task:0,steps:Array.from({length:9},()=>['stage','',[[asset.id]]]),assetMap:new Map([[asset.id,asset]]),el,performance:{now:()=>100},tourFocus:null,gateDemoStart:null,rackIsolateActive:false,closeDetail(){},closeRackScene(){},pressedKeys:new Set(),internal:false,showRoof:false,showSection:false,walk:true,workerViewId:null,walkPitch:.02,walkPos:[0,1.7,0],avatarWalking:false,
  baseSet(id){c.currentZone=id;},basePick(a){c.selected=a;},cameraDesired:{yaw:0,pitch:.2,distance:20,target:[0,0,0]},camera:{},
  document:{activeElement:null,querySelectorAll:()=>[]},$:()=>null,renderH:600,rackDragMode:'rotate',cameraDragMode:'rotate',LS3D_ZOOM_MIN:1e-10,phase1Inspecting:()=>false,clamp:(x,a,b)=>Math.max(a,Math.min(b,x)),collide(){throw Error('orbit observation must not use walking collision');},Z:[]});
 vm.runInContext(readFileSync(new URL('../visitor-tour-policy.js',import.meta.url),'utf8')+'\nconst tourPolicy=LS3D_VISITOR_POLICY;',c);
 vm.runInContext(html.slice(html.indexOf(' function tourOrbit('),html.indexOf('\n function randomTourRack(')),c);
 vm.runInContext(html.slice(html.indexOf('function position(target=task)'),html.indexOf('\nfunction focusChecklistTask')),c);
 vm.runInContext(html.slice(html.indexOf('function panCamera('),html.indexOf('\nfunction render3D')),c);
 c.baseUpdate=c.updateWalk;
 vm.runInContext(html.slice(html.indexOf('updateWalk=function(dt)'),html.indexOf('\nfunction visitorTaskAction')),c);
 return c;
}
for(const [id,zone,w,d,h,x,z,index] of [['chiller','cooling',8,5,4,47,-26,3],['tower-a','cooling',7,7,8,40,-26,3],['mmr','network',4,3,5,41,35,7],['odf','network',5,3.2,5.3,47,35,7]])for(const width of [390,1200])test(id+' permits keyboard and drag observation at viewport '+width,()=>{
 const a={id,zone,w,d,h,x,z,name:id},c=fixture(a,index,width);c.position();
 assert.equal(c.walk,false);assert.equal(c.tourFocus,'equipment');
 const before=Array.from(c.cameraDesired.target);c.pressedKeys.add('d');c.updateWalk(.05);
 assert.ok(c.cameraDesired.target[0]>before[0]);c.pressedKeys.clear();c.pressedKeys.add('a');c.updateWalk(.05);assert.ok(Math.abs(c.cameraDesired.target[0]-before[0])<1e-8);
 c.pressedKeys.clear();const distance=c.cameraDesired.distance;c.dragCamera(20,0,{button:2});assert.ok(c.cameraDesired.target[0]<before[0]);assert.equal(c.cameraDesired.distance,distance);
 const moved=Array.from(c.cameraDesired.target);c.updateWalk(.05);assert.deepEqual(Array.from(c.cameraDesired.target),moved,'observation must not recenter on each tick');
 c.pressedKeys.add('e');c.updateWalk(.05);assert.ok(c.cameraDesired.target[1]>moved[1]);
});
test('gate stage retains surrounding zones and equipment and builds the Hall entrance',()=>{
 const a={id:'visitor-mantrap',zone:'campus',w:4,d:4,h:3,x:18,z:30.3},c=fixture(a,4);
 const zones=[{id:'campus',pos:[0,0],size:[132,106]},{id:'hall',pos:[18,7],size:[50,42]},{id:'gray',pos:[-25,10],size:[35,30]}];
 c.baseAssets=()=>[a,{id:'rack',zone:'hall'},{id:'ups-a',zone:'gray'}];c.baseZones=()=>zones;c.T={};c.currentZone='campus';
 vm.runInContext(html.slice(html.indexOf('visibleAssets=function()'),html.indexOf('\nsetZone=function(id,focus=true)')),c);
 assert.equal(c.visibleAssets().length,3);assert.equal(c.visibleZones().length,3);
 const root=new THREE.Group(),cube=(parent,x,y,z,w,h,d,color)=>{const mesh=new THREE.Mesh(new THREE.BoxGeometry(w,h,d),new THREE.MeshStandardMaterial({color}));mesh.position.set(x,y+h/2,z);parent.add(mesh);return mesh;};
 const kit=createArchitectureKit(THREE,{cube});kit.build(root,c.visibleZones(),'aidc','campus',{visitorGate:{active:true,openness:0}});
 assert.ok(root.getObjectByName('arch:zone:hall'));assert.ok(root.getObjectByName('arch:zone:gray'));
 c.index=3;assert.equal(c.visibleZones().length,1,'other stages retain existing zone isolation');
});
test('network racks have one front identity plaque with specific names and outward faces',()=>{
 const before=globalThis.document,text=[];
 const ctx=new Proxy({measureText:t=>({width:t.length*10}),fillText:t=>text.push(t)},{get:(t,k)=>k in t?t[k]:()=>{}});
 globalThis.document={createElement:()=>({getContext:()=>ctx})};
 try{for(const [id,type,name] of [['mmr','MMR','Meet-Me Room'],['carrier','Carrier handoff','Carrier / DCI'],['odf','ODF','ODF'],['leaf-a','Leaf','Leaf Switch A']]){
  const root=new THREE.Group();createRackComponentKit(THREE,{cube(parent,x,y,z,w,h,d){const o=new THREE.Mesh(new THREE.BoxGeometry(w,h,d),new THREE.MeshStandardMaterial());o.position.set(x,y+h/2,z);parent.add(o);return o;}}).build(root,{id,type,name,zone:'network',w:4,d:3,h:5});
  const front=[];root.traverse(o=>{if(o.name.startsWith('rack-type-label:front'))front.push(o);});assert.equal(front.length,1);
  assert.equal(front[0].material.side,THREE.FrontSide);assert.ok(text.includes(name.toUpperCase()));
 }assert.ok(!text.includes('SERVER RACK'));}finally{globalThis.document=before;}
});
