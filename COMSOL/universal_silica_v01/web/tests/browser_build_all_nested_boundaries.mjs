/** Regression: Build All must preserve the visible nested boundaries even
 * when the enclosing circle is the final feature in the Geometry sequence. */
import assert from 'node:assert/strict';
import {createRequire} from 'node:module';
const {chromium}=createRequire(import.meta.url)('playwright');
const browser=await chromium.launch({headless:true,args:['--no-sandbox']});
try{
 const page=await browser.newPage({viewport:{width:1550,height:980}});
 await page.goto(process.env.TEST_BASE_URL||'http://127.0.0.1:8765/COMSOL/universal_silica_v01/web/');
 await page.locator('[data-wizard="cancel"]').click();
 await page.evaluate(()=>{
  const svc=window.LSWaveCADService,s=svc.snapshot();
  const circle=(id,r,x=0,y=0,layers=[])=>({id,kind:'circle',label:id,enabled:true,type:'Solid',radius:r+'[um]',sector:'360',base:'Center',x:x+'[um]',y:y+'[um]',rotation:'0',layer:'0[um]',layerExtra:layers,selection:false,color:'None'});
  const nodes=[circle('c1',1),circle('c2',1,8)];
  nodes.push({id:'rot1',kind:'rotate',label:'Rotate 1',enabled:true,inputIds:['c2'],inputRefs:['c2'],keep:false,angle:'range(0,30,330)',cx:'0[um]',cy:'0[um]',selection:false,color:'None'});
  nodes.push(circle('c3',11),circle('c4',12),circle('c5',13));
  svc.loadProject({...s,nodes,selected:'root',limit:null,zoom:8,panX:0,panY:0,viewExtent:13e-6,formUnion:{enabled:false,mode:'union',keepInterior:true,repair:'Automatic'}});
  document.dispatchEvent(new CustomEvent('ls-open-cad',{detail:{id:'root'}}));
 });
 const before=await page.evaluate(()=>window.LSWaveCADService.entities());
 assert.equal(before.length,16);
 await page.locator('#ls-cad-build-all').click();
 assert.deepEqual(await page.evaluate(()=>window.LSWaveCADService.entities()),before,'Paint order must not change the model.');
 const shapes=page.locator('#ls-cad-view .ls-cad-rendered-shape');
 const order=await shapes.evaluateAll(els=>els.map(e=>({id:e.dataset.cadShape,r:+e.dataset.outerRadiusM,dash:e.getAttribute('stroke-dasharray')})));
 assert.equal(order.length,16);
 assert.deepEqual(order.slice(0,3).map(e=>e.id),['c5','c4','c3']);
 assert.equal(order.filter(e=>e.id==='rot1').length,12);
 assert.ok(order.every(e=>e.dash===null));
 assert.equal(await page.evaluate(()=>window.LSWaveCADService.snapshot().zoom),1);
 await page.locator('[data-cad-form-union]').click();
 await page.locator('#ls-cad-form-interior').check();
 await page.locator('#ls-cad-build-all').click();
 assert.ok(await page.locator('#ls-cad-view [data-cad-shape="root"] circle[fill="none"]').count()>=16);
 console.log('PASS: nested boundaries, 12 rotated objects, Build All fit, Form Union interior outlines');
}finally{await browser.close();}
