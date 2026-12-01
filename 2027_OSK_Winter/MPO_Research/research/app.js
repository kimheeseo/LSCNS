const byId = id => document.getElementById(id);
const names = ["Dashboard","Network Topology","Optical Cable Design","MPO Fiber Mapping",
  "Physical Cable Routing","Failure Simulation","Network Performance","Reliability Analysis",
  "Optimization Algorithm","Cost Analysis","Research Results","Validation Report","References"];
const diameters = {12:3,16:4,24:5,32:6,48:7.5,72:9.5,96:11.5,144:14.12};
const optics = {
  "400-DR4":{rate:400,active:8,slots:12,base:12,reach:500,media:"OS2",port:"MPO-12 APC"},
  "400-FR4":{rate:400,active:2,slots:2,base:12,reach:2000,media:"OS2",port:"LC duplex"},
  "400-SR8":{rate:400,active:16,slots:16,base:16,reach:100,media:"OM4",port:"MPO-16 APC"},
  "800-DR8":{rate:800,active:16,slots:24,base:12,reach:500,media:"OS2",port:"2 × MPO-12 APC"},
  "800-2FR4":{rate:800,active:4,slots:4,base:12,reach:2000,media:"OS2",port:"2 × LC duplex"},
  "1600-DR8":{rate:1600,active:16,slots:24,base:12,reach:500,media:"OS2",port:"2 × MPO-12 APC"}
};
let selectedTab = 0;
let cables = [], links = [], routes = [], lastOptimization = null;
let selectedCable = "", disabledResource = "", leafA = 1, leafB = 2;
const stored = {};
const fmt = value => Number(value).toLocaleString("ko-KR",{maximumFractionDigits:3});
const settings = () => ({
  spines:Number(byId("spines").value), leaves:Number(byId("leaves").value),
  rate:Number(byId("rate").value), optic:byId("optic").value,
  fibers:Number(byId("fibers").value), layout:byId("layout").value,
  asymmetric:byId("asymmetric").checked
});
function build(routeOverride) {
  const c = settings(), optic = optics[c.optic];
  const support = Math.floor(Math.floor(c.fibers/optic.base)*optic.base/optic.slots);
  const capacity = c.layout === "C" && support ? 1 : support;
  if (!capacity) return {cables:[],links:[],error:"선택한 심수·종단 조합에는 해당 광인터페이스가 들어가지 않습니다."};
  const activeLinks = [];
  for (let s=1;s<=c.spines;s++) for (let l=1;l<=c.leaves;l++) activeLinks.push({id:`S${s}L${l}`,s,l});
  activeLinks.sort((a,b)=>c.layout === "A" ?
    ("L"+a.l).localeCompare("L"+b.l) || a.s-b.s :
    ("S"+a.s).localeCompare("S"+b.s) || ("L"+a.l).localeCompare("L"+b.l));
  const grouped = new Map();
  for (const link of activeLinks) {
    const zone = Math.floor((link.l-1)/8);
    const route = c.layout === "D" ? (routeOverride?.[link.s-1] ?? (link.s-1)%2) : 0;
    const group = `${zone}-${route}`;
    if (!grouped.has(group)) grouped.set(group,[]);
    grouped.get(group).push(link);
  }
  const trunks = [];
  for (const [group,members] of grouped) {
    const [zone,route] = group.split("-").map(Number);
    for (let i=0;i<members.length;i+=capacity) {
      const membersHere = members.slice(i,i+capacity);
      const detour = c.asymmetric && membersHere.some(link=>Number(link.s>c.spines/2)!==route) ? 30 : 0;
      trunks.push({id:`T${trunks.length+1}`,zone,route,links:membersHere.map(link=>link.id),
        length_m:30+5*route+4*zone+Math.max(...membersHere.map(link=>link.l%8))+detour,
        segments:[`BACKBONE-${route}`,`TRAY-${zone}-${route}`,`PANEL-${zone}-${route}`]});
    }
  }
  return {cables:trunks,links:activeLinks};
}
function failures(trunks) {
  const map = new Map();
  for (const trunk of trunks) for (const resource of [`CABLE-${trunk.id}`,...trunk.segments]) {
    if (!map.has(resource)) map.set(resource,new Set());
    trunk.links.forEach(link=>map.get(resource).add(link));
  }
  return map;
}
function metrics(down = new Set()) {
  const c = settings();
  const masks = Array(c.leaves).fill(0);
  for (const link of links) if (!down.has(link.id)) masks[link.l-1] |= 1<<(link.s-1);
  let pairs = 0;
  for (let a=0;a<c.leaves;a++) for (let b=a+1;b<c.leaves;b++) if (masks[a]&masks[b]) pairs++;
  return {pairs,total:c.leaves*(c.leaves-1)/2,capacity:(links.length-down.size)*c.rate,masks};
}
function summarize(trunks) {
  const c=settings(), optic=optics[c.optic];
  const length=trunks.reduce((sum,t)=>sum+t.length_m,0), installed=trunks.length*c.fibers;
  const panels=new Set(trunks.flatMap(t=>t.segments.filter(s=>s.startsWith("PANEL-")))).size;
  const sections=new Map();
  for (const trunk of trunks) for (const segment of trunk.segments.filter(s=>!s.startsWith("PANEL-")))
    sections.set(segment,(sections.get(segment)||0)+Math.PI*diameters[c.fibers]**2/4);
  const fill=Math.max(0,...[...sections].map(([s,area])=>area/(s.startsWith("BACKBONE-")?30000:5000)));
  const bodyCost=trunks.reduce((sum,t)=>sum+15+t.length_m*(.2+c.fibers*.01),0)+2*links.length*c.rate/400*10+20*panels;
  const groups=failures(trunks);
  const scores=[...groups.values()].map(down=>metrics(down));
  const worst=Math.min(...scores.map(v=>v.pairs/v.total));
  const meanRisk=scores.reduce((sum,v)=>sum+1-v.pairs/v.total,0)/scores.length;
  const unused=1-links.length*optic.active/installed;
  const objective=.15*bodyCost/(links.length*100)+.1*length/(links.length*100)+.1*fill+.05*unused+.6*(meanRisk+1-worst)/2;
  return {length,installed,active:links.length*optic.active,unused,fill,worst,bodyCost,objective,
    minCapacity:Math.min(...scores.map(v=>v.capacity)),panels};
}
function regenerate() {
  const result=build();
  cables=result.cables; links=result.links; routes=Array.from({length:settings().spines},(_,i)=>i%2);
  lastOptimization=null; selectedCable=cables[0]?.id||""; disabledResource="";
  for(const id of ["json","csv","optimize"]) byId(id).disabled=!cables.length;
  const c=settings(), optic=optics[c.optic];
  byId("status").textContent=result.error || (c.rate!==optic.rate ?
    "링크 정격과 광모듈 속도가 다릅니다. 인터페이스 또는 링크 속도를 맞춰 주세요." :
    `브라우저 정격 모델 · ${c.spines} Spine × ${c.leaves} Leaf · ${links.length}링크 · ${cables.length}개 케이블`);
  render();
}
function table(headers, rows) {
  return `<div class="scroll"><table><thead><tr>${headers.map(h=>`<th>${h}</th>`).join("")}</tr></thead><tbody>${rows.map(row=>`<tr>${row.map(v=>`<td>${v}</td>`).join("")}</tr>`).join("")}</tbody></table></div>`;
}
function cards(items) {
  return `<div class="cards">${items.map(([label,value])=>`<div class="card">${label}<strong>${value}</strong></div>`).join("")}</div>`;
}
function color(index) { return `hsl(${index*137.5%360} 60% 42%)`; }
function cableSelect() {
  return `<label>케이블 <select id="cable-choice">${cables.map(t=>`<option ${selectedCable===t.id?"selected":""}>${t.id}</option>`).join("")}</select></label>`;
}
function attachCable() {
  byId("cable-choice")?.addEventListener("change",event=>{selectedCable=event.target.value;render();});
}
function topology() {
  const c=settings(), down=failures(cables).get(disabledResource)||new Set();
  const state=metrics(down), common=state.masks[leafA-1]&state.masks[leafB-1];
  const leafY=l=>115+Math.floor((l-1)/16)*85;
  const leafX=l=>35+((l-1)%16)*55;
  const spineX=s=>450+(s-(c.spines+1)/2)*90;
  const trunkOf=new Map(cables.flatMap((t,i)=>t.links.map(id=>[id,i])));
  let content="";
  for (const link of links) {
    const isDown=down.has(link.id), focus=link.l===leafA||link.l===leafB;
    const alternate=focus && (common&(1<<(link.s-1))) && !isDown;
    content+=`<line x1="${spineX(link.s)}" y1="35" x2="${leafX(link.l)}" y2="${leafY(link.l)}" stroke="${isDown?"#d32f2f":alternate?"#006c52":color(trunkOf.get(link.id))}" stroke-width="${alternate?3:1}" opacity="${focus?1:.14}" ${isDown?'stroke-dasharray="4 3"':""}/>`;
  }
  for(let s=1;s<=c.spines;s++) content+=`<rect x="${spineX(s)-25}" y="20" width="50" height="26" rx="5" fill="#123d55"/><text x="${spineX(s)}" y="38" text-anchor="middle" fill="white" font-size="12">S${s}</text>`;
  for(let l=1;l<=c.leaves;l++) content+=`<circle cx="${leafX(l)}" cy="${leafY(l)}" r="16" fill="${state.masks[l-1]?"#dbeaf2":"#f5b4ad"}"/><text x="${leafX(l)}" y="${leafY(l)+4}" text-anchor="middle" font-size="11">L${l}</text>`;
  return `<div class="scroll"><svg viewBox="0 0 920 ${Math.max(240,leafY(c.leaves)+45)}" role="img" aria-label="Spine Leaf와 케이블별 링크">${content}</svg></div>
    <p>L${leafA}–L${leafB}의 공통 Spine 경로는 녹색, 단절은 빨간 점선입니다. ${state.pairs}/${state.total}쌍 연결.</p>`;
}
function mapping() {
  const c=settings(), optic=optics[c.optic], trunk=cables.find(t=>t.id===selectedCable);
  if(!trunk) return "";
  const rows=[];
  trunk.links.forEach((link,index)=>{
    for(let lane=0;lane<optic.active;lane++) {
      const block=index*optic.slots+Math.floor(lane/8)*12;
      const local=lane%8;
      const position=optic.base===16 ? index*16+lane+1 : optic.slots<=4 ? index*optic.slots+lane+1 : block+(local<4?local+1:local+5);
      const tx=optic.base===16 ? lane<8 : optic.slots<=4 ? lane%2===0 : local<4;
      rows.push([link,lane+1,position,tx?"Tx 측 활성 레인":"Rx 측 활성 레인"]);
    }
  });
  return cableSelect()+`<p>매체 ${optic.media} · 모듈 측 ${optic.port} · 활성 ${optic.active}심/링크</p>
    <p class="note">활성 위치는 설계 인덱스입니다. 실제 팬아웃 핀·키 방향과 종단별 Tx/Rx 매핑은 시료 검증이 필요합니다.</p>`+
    table(["링크","활성 레인","트렁크 설계 위치","방향 인덱스"],rows);
}
function download(name,text,type="application/json") {
  const url=URL.createObjectURL(new Blob([text],{type}));
  const anchor=document.createElement("a");anchor.href=url;anchor.download=name;anchor.click();
  setTimeout(()=>URL.revokeObjectURL(url),1000);
}
function connectionRows() {
  const c=settings();
  return cables.flatMap(t=>t.links.map(id=>({link:id,trunk:t.id,route:t.route,length_m:t.length_m,
    fibers:c.fibers,optic:c.optic,resources:t.segments.join("|")})));
}
function render() {
  const panel=byId("panel");
  for(const button of byId("tabs").children) button.setAttribute("aria-selected",String(Number(button.dataset.index)===selectedTab));
  if(!cables.length){panel.innerHTML="<p>연구 조건에서 지원 가능한 심수를 선택해 주세요.</p>";return;}
  const c=settings(), optic=optics[c.optic], s=summarize(cables);
  let body="";
  if(selectedTab===0) body=cards([["정격 업링크 합계",fmt(links.length*c.rate/1000)+" Tb/s"],["케이블",fmt(cables.length)],["활성 광섬유",fmt(s.active)],["단일 자원 최악 연결",fmt(s.worst*100)+"%"]])+
    "<p>브라우저 분석은 현재 입력을 계산합니다. 신뢰성·오픈소스 벤치마크 탭은 고정된 실험 조건의 저장 결과를 표시합니다.</p>";
  if([1,5,6].includes(selectedTab)) body=`<div class="tools">${cableSelect()}
    <label>장애 자원 <select id="failure"><option value="">정상</option>${[...failures(cables).keys()].map(key=>`<option ${key===disabledResource?"selected":""}>${key}</option>`).join("")}</select></label>
    <label>출발 Leaf <input id="leaf-a" type="number" min="1" max="${c.leaves}" value="${leafA}" style="width:60px"></label>
    <label>도착 Leaf <input id="leaf-b" type="number" min="1" max="${c.leaves}" value="${leafB}" style="width:60px"></label>
    <button id="cut">선택 케이블 단선</button><button id="restore">복구</button></div>`+topology()+
    cards([["현재 잔여 정격",fmt(metrics(failures(cables).get(disabledResource)).capacity/1000)+" Tb/s"],["단일 자원 최소 잔여 정격",fmt(s.minCapacity/1000)+" Tb/s"]]);
  if(selectedTab===2) body=cards([["총 길이",fmt(s.length)+" m"],["설치 광섬유",fmt(s.installed)],["활성 비율",fmt(100*(1-s.unused))+"%"],["최대 트레이 점유",fmt(s.fill*100)+"%"]])+
    `<p>외경 ${diameters[c.fibers]} mm · 단면적 ${fmt(Math.PI*diameters[c.fibers]**2/4)} mm² · 가정 굽힘 반경 ${20*diameters[c.fibers]} mm</p>
    <p class="note">144심의 14.12mm 외경은 제조사 예시입니다. 그 외 외경, 가격 및 이 화면의 굽힘 배수는 가정입니다. 종단은 ${Math.floor(c.fibers/optic.base)} × MPO-${optic.base} 기준이며 광인터페이스별 변환을 포함합니다.</p>`;
  if(selectedTab===3) body=mapping();
  if(selectedTab===4) body=cableSelect()+table(["케이블","회랑","공유 구간·패널","길이 m","운반 링크"],cables.map((t,i)=>[
    `<span style="color:${color(i)}">● ${t.id}</span>`,t.route,t.segments.join(" / "),t.length_m,t.links.join(", ")]));
  if(selectedTab===7) body="<p>저장된 Monte Carlo · S01/S04/S07 · 400G DR4 · 24심 · 조건별 10,000회. 아래 수치는 현재 브라우저 입력과 별도로 고정된 실험 조건입니다.</p>"+
    (stored.mc?table(["규모","Case","조건","전체 연결","95% 구간","장애 관측 수"],stored.mc.map(r=>[
      r.size,r.case,r.scenario,fmt(100*r.full_connectivity)+"%",`${fmt(100*r.ci95_low)}–${fmt(100*r.ci95_high)}%`,r.any_resource_failure_samples])):"<p>저장 결과를 불러오는 중입니다.</p>")+
    '<img src="../figures/step7/02-monte-carlo.png" alt="저장된 다중 장애 Monte Carlo 비교">';
  if(selectedTab===8) body=`<p>브라우저의 경로 교환은 Spine별 두 회랑 배정에 대해 제약을 확인하며 목적값 개선을 찾습니다.</p>`+
    (lastOptimization?table(["조건","목적값","최악 연결","길이 m"],[["교환 전",fmt(lastOptimization.before.objective),fmt(lastOptimization.before.worst),fmt(lastOptimization.before.length)],["교환 후",fmt(s.objective),fmt(s.worst),fmt(s.length)]]):"<p>상단의 경로 교환 최적화로 전후 결과를 확인할 수 있습니다.</p>")+
    '<p>오픈소스 비교는 DEAP GA 및 pymoo NSGA-II를 실제 Python 라이브러리로 실행한 저장 결과입니다. 동일한 Spine별 경로 변수와 초기 배치를 사용합니다.</p><img src="../figures/step7/05-opensource-objective.png" alt="오픈소스와 SOCA 목적값 비교"><img src="../figures/step7/06-opensource-time.png" alt="오픈소스와 SOCA 실행 시간 비교">';
  if(selectedTab===9) {
    const fiber=s.length*c.fibers*30, manufacture=s.length*1000;
    const connectors=2*cables.length*Math.floor(c.fibers/optic.base)*15000;
    const modules=2*links.length*500000,panels=s.panels*300000,install=s.length*5000;
    body='<p class="note">가정 단가 · KRW · 견적 확인(RFQ)이 필요합니다. 커넥터는 기본 심수 종단 단위 상당 비용입니다. 아래 합계는 광섬유·제조·커넥터·모듈·패널·설치 소계입니다. 트레이·유지보수·복구·기대 손실을 포함한 비용은 저장 CSV에 제공합니다.</p>'+
      table(["항목","가정 비용 KRW"],[["광섬유",fmt(fiber)],["케이블 제조",fmt(manufacture)],["커넥터",fmt(connectors)],["광모듈",fmt(modules)],["패널",fmt(panels)],["포설",fmt(install)],["소계",fmt(fiber+manufacture+connectors+modules+panels+install)]])+
      '<p><a href="../results/step7/cost_components.csv">전체 비용 항목 CSV</a> · <a href="../results/step7/cost_sensitivity.csv">비용 민감도 CSV</a></p>';
  }
  if(selectedTab===10) body='<p><a href="../results/step7/integrated_comparison.csv">Case A–D 통합 CSV</a> · <a href="../results/step7/opensource_benchmark.csv">오픈소스 원시 비교 CSV</a> · <a href="../results/step7/database.json">연구 데이터베이스 JSON</a></p>'+
    '<img src="../figures/step7/01-cost-reliability.png" alt="비용과 최악 연결성"><p><a href="../figures/step7/01-cost-reliability.pdf">PDF 그래프</a> · <a href="../figures/step7/05-opensource-objective.pdf">오픈소스 비교 PDF</a> · <a href="../gns3/MPO-400G-SRLG-Lab.gns3">S01 GNS3 프로젝트</a> · <a href="../analysis/step5/README.md">규모별 JSON 생성 코드</a></p>';
  if(selectedTab===11) body='<p>분석 모델 · 브라우저 정격 계산. 그래프 시뮬레이션 · Python Monte Carlo와 최적화. 에뮬레이션 · STEP 2–6의 소형 GNS3/FRR. 물리 장비 실험 · 미실행.</p><p><a href="https://github.com/kimheeseo/LSCNS/blob/main/2027_OSK_Winter/MPO_Research/validation_report/STEP7.md">STEP 7 검증 보고서</a></p><p>Python 최적화와 실제 GNS3는 로컬·서버 실행이 필요합니다. 브라우저는 공유 자원 제거 후 공통 Spine 경로를 계산합니다.</p>';
  if(selectedTab===12) body='<p><a href="https://pymoo.org/algorithms/moo/nsga2.html">pymoo NSGA-II</a> · <a href="https://deap.readthedocs.io/en/master/api/algo.html">DEAP algorithms</a> · <a href="https://www.rfc-editor.org/info/rfc3386/">RFC 3386</a></p><p><a href="https://github.com/kimheeseo/LSCNS/blob/main/2027_OSK_Winter/MPO_Research/references/STEP7.md">출처·라이선스·물리 사양</a></p>';
  panel.innerHTML=`<h2>${names[selectedTab]}</h2>`+body;
  attachCable();
  byId("failure")?.addEventListener("change",e=>{disabledResource=e.target.value;render();});
  byId("cut")?.addEventListener("click",()=>{disabledResource=`CABLE-${selectedCable}`;render();});
  byId("restore")?.addEventListener("click",()=>{disabledResource="";render();});
  for(const [id,key] of [["leaf-a","a"],["leaf-b","b"]]) byId(id)?.addEventListener("change",e=>{
    const value=Math.max(1,Math.min(c.leaves,Number(e.target.value)||1));
    if(key==="a")leafA=value;else leafB=value;render();
  });
}
byId("tabs").innerHTML=names.map((name,index)=>`<button data-index="${index}" aria-selected="${index===0}">${name}</button>`).join("");
for(const button of byId("tabs").children) button.addEventListener("click",()=>{selectedTab=Number(button.dataset.index);render();});
for(const id of ["spines","leaves","rate","optic","fibers","layout","asymmetric"]) byId(id).addEventListener("change",()=>{
  if(id==="optic")byId("rate").value=optics[byId("optic").value].rate;
  leafA=1;leafB=2;regenerate();
});
byId("optimize").addEventListener("click",()=>{
  if(!cables.length)return;
  const before=summarize(cables);
  byId("layout").value="D";
  let result=build();cables=result.cables;links=result.links;
  routes=Array.from({length:settings().spines},(_,i)=>i%2);
  for(let pass=0;pass<settings().spines;pass++){
    let best=summarize(cables),bestRoutes=routes,bestCables=cables;
    for(let a=0;a<routes.length;a++)for(let b=a+1;b<routes.length;b++)if(routes[a]!==routes[b]){
      const trial=routes.slice();[trial[a],trial[b]]=[trial[b],trial[a]];
      const candidate=build(trial).cables,score=summarize(candidate);
      if(score.worst===1 && score.minCapacity>=links.length*settings().rate*.5 && score.fill<=.4 && score.objective<best.objective-1e-12){
        best=score;bestRoutes=trial;bestCables=candidate;
      }
    }
    if(bestRoutes===routes)break;
    routes=bestRoutes;cables=bestCables;
  }
  selectedCable=cables.some(cable=>cable.id===selectedCable)?selectedCable:cables[0].id;
  byId("status").textContent=`브라우저 정격 모델 · ${settings().spines} Spine × ${settings().leaves} Leaf · ${links.length}링크 · ${cables.length}개 케이블`;
  lastOptimization={before};selectedTab=8;disabledResource="";render();
});
byId("json").addEventListener("click",()=>download("mpo-research.json",JSON.stringify({
  schema_version:"1.0",result_type:"analytical_browser",settings:settings(),links,cables,
  bom:{trunks:cables.length,optical_modules:2*links.length,fiber_count:summarize(cables).installed},
  metrics:summarize(cables)},null,2)));
byId("csv").addEventListener("click",()=>{
  const rows=connectionRows(),headers=Object.keys(rows[0]||{});
  const quote=value=>'"'+String(value).replaceAll('"','""')+'"';
  download("mpo-connections.csv",[headers.join(","),...rows.map(row=>headers.map(key=>quote(row[key])).join(","))].join("\n"),"text/csv");
});
function parseCSV(text){
  const lines=text.trim().split(/\r?\n/),headers=lines.shift().split(",");
  return lines.map(line=>Object.fromEntries(line.split(",").map((value,index)=>[headers[index],value])));
}
regenerate();
fetch("../results/step7/monte_carlo.csv").then(r=>{if(!r.ok)throw Error(r.status);return r.text();})
  .then(text=>{stored.mc=parseCSV(text);if(selectedTab===7)render();})
  .catch(()=>{stored.mc=[];if(selectedTab===7)byId("panel").textContent="저장 결과를 불러오지 못했습니다. 결과 CSV 링크를 확인해 주세요.";});
