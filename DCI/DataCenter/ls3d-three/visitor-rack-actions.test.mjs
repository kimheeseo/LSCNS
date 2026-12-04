import test from 'node:test';import assert from 'node:assert/strict';import vm from 'node:vm';import {readFileSync} from 'node:fs';
import * as THREE from '../vendor/three.module.js';
import {createRackComponentKit} from './rack-components.mjs';
import {createRackServerRails} from './rack-server-rails.mjs';
import {mechanicalButtons} from './rack-mechanical-policy.mjs';
const html=readFileSync(new URL('../LS_Datacenter_3D.html',import.meta.url),'utf8'),adapter=readFileSync(new URL('./scene-adapter.mjs',import.meta.url),'utf8');
const mechanical=html.slice(html.indexOf('const rackMotion=new Map()'),html.indexOf('\n\n',html.indexOf('function stepMechanical')));
const guard=html.slice(html.indexOf("document.addEventListener('click',e=>{if(!active)return;const allowed="),html.indexOf('window.__LS3D_VISITOR__='));
function cube(parent,x,y,z,w,h,d){const m=new THREE.Mesh(new THREE.BoxGeometry(w,h,d),new THREE.MeshStandardMaterial());m.position.set(x,y+h/2,z);parent.add(m);return m;}
for(const [id,type,zone,index] of [['gpu-0-0','GPU server rack','hall',5],['mmr','MMR','network',7],['carrier','Carrier handoff','network',7],['odf','ODF','network',7],['colo-rack-a','Co-location rack','hall',7]])test(type+' visitor button dispatch pulls and reinstalls one actual module with simulation paused',()=>{
 const a={id,type,zone,w:3,d:3,h:6},root=new THREE.Group(),built=createRackComponentKit(THREE,{cube}).build(root,a),rails=createRackServerRails(THREE,{cube});rails.decorate(a,built,root);
 const listeners={};const c=vm.createContext({active:true,index,tourFocus:'rack',simRunning:false,currentZone:zone,document:{addEventListener:(name,fn)=>listeners[name]=fn},currentRackAsset:()=>a,showControls(){},showRackPart(){},focusRackSide:()=>true,rackPanelDisclosure:{setCollapsed(){}},registry:new Map([[id,{moving:built.moving}]])});
 vm.runInContext(mechanical,c);c.T={selected:a,rackIsolateActive:true,assetMap:new Map([[id,a]]),mechanical:c.mechanical,setMechanical:c.setMechanical,isMechanicalRack:asset=>vm.runInContext('isMechanicalRack',c)(asset)};
 const buttons=['server-slide','cassette-slide','front-door'].map(action=>({hidden:false,dataset:{rackAction:action},closest:()=>null,click(){
  const event={target:{closest(selector){if(selector==='button[data-rack-action]')return {dataset:{rackAction:action}};return selector.includes('#ls3dRackMotionControls')?{}:null;}},preventDefault(){this.prevented=true},stopImmediatePropagation(){this.blocked=true},stopPropagation(){}};
  listeners.click(event);assert.ok(!event.blocked,'visitor capture guard must allow the actual floating panel');c.handle(event);
 }}));
 c.rackControls={querySelectorAll:()=>buttons,addEventListener(name,fn){c.handle=fn;}};
 vm.runInContext(guard,c);
 const start=adapter.indexOf("      rackControls.addEventListener('click',e=>{");vm.runInContext(adapter.slice(start,adapter.indexOf('      controlsBody.appendChild(grid);',start)),c);
 const funcs=adapter.slice(adapter.indexOf('  function toggleRackServerSlide('),adapter.indexOf('  function focusRackOpticalAssembly('));vm.runInContext(funcs,c);
 vm.runInContext(adapter.slice(adapter.indexOf('  function runRackAction('),adapter.indexOf('  let selectedPartVisuals=')),c);
 assert.equal(c.runRackAction('server-slide'),true);assert.equal(c.mechanical(a).targetSlide,1);
 for(let i=0;i<60;i++){c.stepMechanical(.016);rails.update(id,built.moving,c.mechanical(a),.016);}
 const selected=rails.state(id).selected;assert.ok(built.serverGroups.find(g=>g.userData.partId===selected).position.z<-.5);assert.equal(built.serverGroups.filter(g=>g.position.z<-.1).length,1);
 assert.equal(c.simRunning,false);assert.equal(c.runRackAction('server-slide'),true);
 for(let i=0;i<100;i++){c.stepMechanical(.016);rails.update(id,built.moving,c.mechanical(a),.016);}
 assert.ok(Math.abs(built.serverGroups.find(g=>g.userData.partId===selected).position.z)<.001);
 assert.equal(c.runRackAction('cassette-slide'),true);assert.equal(c.mechanical(a).targetCassette,1);
 assert.equal(c.runRackAction('front-door'),true);assert.equal(c.mechanical(a).targetDoor,0);
 const denied={target:{closest:()=>null},preventDefault(){},stopImmediatePropagation(){this.blocked=true}};listeners.click(denied);assert.equal(denied.blocked,true,'unrelated navigation remains guarded');
 const pinned=mechanicalButtons(type);assert.ok(pinned.some(x=>x.code==='server-slide'));
 if(zone==='network')assert.equal(built.parts.some(p=>p.kind.startsWith('server-')),false,'network assets use network modules');
});
for(const [id,type,zone,index] of [['gpu-0-0','GPU server rack','hall',5],['mmr','MMR','network',7],['carrier','Carrier handoff','network',7],['colo-rack-b','Co-location rack','hall',7]])test(id+' scene selection opens just that rack and returns to the same visitor stage',()=>{
 const a={id,type,zone},els=new Map();const el=id=>{if(!els.has(id))els.set(id,{classList:{remove(){}},style:{}});return els.get(id);};
 const c=vm.createContext({active:true,index,task:0,focusedTask:2,currentZone:zone,tourFocus:'equipment',walk:true,workerViewId:'staff',autoPaused:false,el,renderAutoStatus(){},render(){},basePick(asset){c.selected=asset;},openRackScene(){c.rackIsolateActive=true;return true},closeRackScene(){c.rackIsolateActive=false;},position(target){c.returnTarget=target;c.tourFocus=null;},rackIsolateActive:false});
 vm.runInContext(mechanical,c);vm.runInContext(html.slice(html.indexOf(' function openVisitorRack('),html.indexOf(' function randomTourRack(')),c);
 c.baseSet=()=>{};c.setZone=()=>{};c.T={};vm.runInContext(html.slice(html.indexOf('pickAsset=function(a,focus=false)'),html.indexOf('\nupdateWalk=function(dt)')),c);
 c.pickAsset(a,true);assert.equal(c.selected.id,id);assert.equal(c.rackIsolateActive,true);assert.equal(c.tourFocus,'rack');assert.equal(c.autoPaused,true);assert.equal(c.walk,false);assert.equal(c.mechanical(a).targetDoor,1);
 assert.equal(c.leaveVisitorRack(),true);assert.equal(c.rackIsolateActive,false);assert.equal(c.index,index);assert.equal(c.returnTarget,index===7?2:0);
});
