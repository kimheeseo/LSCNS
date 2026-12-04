/** Regression for COMSOL postfix frequency units and expression parsing. */
import assert from "node:assert/strict";
import {createRequire} from "node:module";
const {chromium}=createRequire(import.meta.url)("playwright");
const browser=await chromium.launch({headless:true,args:["--no-sandbox"]});
try{
 const page=await browser.newPage({viewport:{width:1450,height:950}});
 await page.goto(process.env.TEST_BASE_URL||"http://127.0.0.1:8765/COMSOL/universal_silica_v01/web/");
 await page.locator('[data-wizard="cancel"]').click();
 await page.locator('.ls-model-tree [data-action="settings"]').click();
 const results=await page.evaluate(()=>{
  const svc=window.LSWaveParameterService;
  const values=["4227.2*pi[THz]","1300.14*pi[THz]","(2*pi)[GHz]","sqrt(4)[MHz]","14[um]","15[um]","2^3^2","-2^2"].map(x=>svc.calculate(x));
  const errors=["1[foo]","1/0","pi[THz]junk"].map(x=>{try{svc.calculate(x);return false;}catch{return true;}});
  svc.loadProject({...svc.snapshot(),params:[{name:"a",expression:"5.9673",description:""},{name:"b",expression:"4227.2*pi[THz]",description:""},{name:"f",expression:"1300.14*pi[THz]",description:""},{name:"r3",expression:"14[um]",description:""},{name:"r4",expression:"15[um]",description:""}]});
  return {values,errors,invalid:svc.evaluate().errors.size};
 });
 const expected=[4227.2*Math.PI*1e12,1300.14*Math.PI*1e12,2*Math.PI*1e9,2e6,14e-6,15e-6,512,-4];
 results.values.forEach((v,i)=>assert.ok(Math.abs(v-expected[i])<=Math.abs(expected[i])*1e-12));
 assert.deepEqual(results.errors,[true,true,true]);assert.equal(results.invalid,0);
 assert.match(await page.locator('[data-param-value="1"]').textContent(),/ Hz$/);
 assert.match(await page.locator('[data-param-value="2"]').textContent(),/ Hz$/);
 assert.equal(await page.locator('#ls-parameter-rows .ls-param-invalid').count(),0);
 console.log("PASS: postfix frequency and length units");
}finally{await browser.close();}
