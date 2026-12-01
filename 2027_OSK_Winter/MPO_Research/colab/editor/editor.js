const $ = selector => root.querySelector(selector);
const svg = $('[data-field="canvas"]');
const roles = ["spine","leaf","router","switch","server","nat"];
const roleNames = {spine:"Spine",leaf:"Leaf",router:"Router",switch:"Switch",server:"Host",nat:"NAT"};
const clone = value => JSON.parse(JSON.stringify(value));
const baseResearch = clone(initial.model);
let model = clone(initial.model);
let selected = null, pending = null, drag = null, mode = "move", sequence = 0, syncGeneration = 0;
let history = [], futureSave = Promise.resolve(), zoom = .7, network = null, pairSummary = "";
const snapshot = () => JSON.stringify(model);
function remember() { history.push(snapshot()); if(history.length>50)history.shift(); }
function say(message) { $('[data-field="status"]').textContent = message; }
function nodeWidth(node) { return Math.max(150,node.ports*13+18); }
function portPoint(node,port) {
  return [node.x + (port+1)*nodeWidth(node)/(node.ports+1),node.y+78];
}
function element(tag,attributes={},text) {
  const item=document.createElementNS("http://www.w3.org/2000/svg",tag);
  for(const [key,value] of Object.entries(attributes))item.setAttribute(key,String(value));
  if(text!==undefined)item.textContent=text;
  return item;
}
function occupied(id,port) {
  return model.links.some(link=>(link.source===id&&link.source_port===port)||(link.target===id&&link.target_port===port));
}
function live(link) {
  return link.enabled && model.nodes.find(n=>n.id===link.source)?.enabled &&
    model.nodes.find(n=>n.id===link.target)?.enabled;
}
function rebuildNetwork() {
  const nodes=new Map(model.nodes.map(node=>[node.id,node]));
  const adjacency=new Map(model.nodes.map(node=>[node.id,[]]));
  const neighbors=new Map(model.nodes.map(node=>[node.id,new Set()]));
  for(const link of model.links) {
    neighbors.get(link.source).add(link.target);
    neighbors.get(link.target).add(link.source);
    if(live(link)) {
      adjacency.get(link.source).push({node:link.target,link:link.id});
      adjacency.get(link.target).push({node:link.source,link:link.id});
    }
  }
  network={nodes,adjacency,neighbors};
}
function route(source,target) {
  const {nodes,adjacency,neighbors}=network;
  if(!nodes.get(source)?.enabled || !nodes.get(target)?.enabled)return [];
  const endpointLeaves=new Set([...neighbors.get(source),...neighbors.get(target)]);
  function allowed(id) {
    if(id===source||id===target)return true;
    const role=nodes.get(id).role;
    if(role==="server")return false;
    return model.routing_mode==="graph" || role==="spine" || endpointLeaves.has(id);
  }
  const queue=[source], previous=new Map([[source,null]]);
  for(let index=0;index<queue.length;index++) {
    const current=queue[index];
    if(current===target)break;
    for(const edge of adjacency.get(current)) {
      if(allowed(edge.node) && !previous.has(edge.node)) {
        previous.set(edge.node,{node:current,link:edge.link});queue.push(edge.node);
      }
    }
  }
  if(!previous.has(target))return [];
  const links=[];
  for(let current=target;current!==source;) {
    const step=previous.get(current);links.unshift(step.link);current=step.node;
  }
  return links;
}
function countPairs() {
  const hosts=model.nodes.filter(node=>node.role==="server");
  let pairs=0;
  for(let a=0;a<hosts.length;a++)for(let b=a+1;b<hosts.length;b++)
    if(route(hosts[a].id,hosts[b].id).length)pairs++;
  pairSummary=hosts.length>=2?`서버 연결 ${pairs}/${hosts.length*(hosts.length-1)/2}쌍`:"서버 2대 이상에서 쌍 연결을 계산합니다.";
}
function renderCanvas() {
  const source=$('[data-field="source"]').value,target=$('[data-field="target"]').value;
  const highlighted=new Set(source!==target?route(source,target):[]);
  const nodes=new Map(model.nodes.map(node=>[node.id,node]));
  const colors=["#326ea8","#9862b5","#b27318","#338184","#a0527a","#5b7590"];
  const cableColors=new Map([...new Set(model.links.map(link=>link.cable))].map((name,index)=>[name,colors[index%colors.length]]));
  svg.replaceChildren(element("rect",{width:1200,height:760,fill:"#f8fbfd"}));
  for(const link of model.links) {
    const a=portPoint(nodes.get(link.source),link.source_port),b=portPoint(nodes.get(link.target),link.target_port);
    const chosen=selected?.kind==="link"&&selected.id===link.id;
    const stroke=!live(link)?"#ce443a":chosen?"#d08b12":highlighted.has(link.id)?"#00836a":cableColors.get(link.cable);
    const line=element("g",{"data-link":link.id,role:"button",tabindex:0,"aria-label":"연결 "+link.id});
    line.append(element("line",{x1:a[0],y1:a[1],x2:b[0],y2:b[1],stroke,
      "stroke-width":chosen||highlighted.has(link.id)?5:3,"stroke-dasharray":live(link)?"none":"9 5"}));
    if(!live(link))line.firstChild.setAttribute("stroke","#ce443a");
    line.append(element("line",{x1:a[0],y1:a[1],x2:b[0],y2:b[1],stroke:"transparent","stroke-width":15}));
    if(chosen)line.append(element("text",{x:(a[0]+b[0])/2+6,y:(a[1]+b[1])/2-7,"font-size":14,fill:"#71510d"},link.cable+" · "+link.rate_gbps+"G"));
    svg.append(line);
  }
  for(const node of model.nodes) {
    const width=nodeWidth(node),chosen=selected?.kind==="node"&&selected.id===node.id;
    const group=element("g",{"data-node":node.id,role:"button",tabindex:0,"aria-label":"장비 "+node.label});
    group.append(element("rect",{x:node.x,y:node.y,width,height:72,rx:node.role==="nat"?30:9,
      fill:node.enabled?node.role==="server"?"#eef3e5":"#e5f0f6":"#f5d8d4",
      stroke:chosen?"#d18a0a":node.enabled?"#397691":"#ce443a","stroke-width":chosen?4:2}));
    group.append(element("text",{x:node.x+width/2,y:node.y+29,"text-anchor":"middle","font-size":18,
      "font-family":"sans-serif",fill:"#123c52"},node.label));
    group.append(element("text",{x:node.x+width/2,y:node.y+51,"text-anchor":"middle","font-size":12,
      "font-family":"sans-serif",fill:"#466779"},roleNames[node.role]+" · "+(node.enabled?"up":"down")));
    for(let port=0;port<node.ports;port++) {
      const [x,y]=portPoint(node,port),isPending=pending?.id===node.id&&pending.port===port;
      group.append(element("circle",{cx:x,cy:y,r:7,fill:isPending?"#efad2d":occupied(node.id,port)?"#246e88":"#fff",
        stroke:"#246e88","stroke-width":2,"data-port":port,"data-owner":node.id,
        role:"button",tabindex:0,"aria-label":node.label+" eth"+port}));
      group.append(element("text",{x,y:y+23,"text-anchor":"middle","font-size":11,
        "font-family":"sans-serif",fill:"#294f65","pointer-events":"none"},"e"+port));
    }
    svg.append(group);
  }
  svg.style.width=(1200*zoom)+"px";svg.style.height=(760*zoom)+"px";
  const pathLinks=source!==target?route(source,target):[];
  $('[data-field="path"]').textContent=source===target?"서로 다른 장비를 선택하세요.":
    pathLinks.length?"계산 경로 · "+pathLinks.join(" → "):"현재 연결 경로가 없습니다.";
  say(`${model.nodes.length}개 장비 · ${model.links.length}개 연결 · ${pairSummary} · ${model.routing_mode==="leaf_spine"?"공통 Spine":"일반 그래프"} 모델`);
}
function field(label,type,value,onchange) {
  const wrapper=document.createElement("label");wrapper.textContent=label;
  const input=document.createElement("input");input.type=type;
  if(type==="checkbox")input.checked=value;else input.value=value;
  input.addEventListener("change",()=>onchange(type==="checkbox"?input.checked:input.value,input));
  wrapper.append(input);return wrapper;
}
function renderProperties() {
  const panel=$('[data-field="properties"]');panel.replaceChildren();
  if(!selected){panel.textContent="장비나 링크를 선택하세요.";return;}
  const item=(selected.kind==="node"?model.nodes:model.links).find(item=>item.id===selected.id);
  if(!item){selected=null;panel.textContent="선택한 항목이 없습니다.";return;}
  const id=document.createElement("p");id.textContent=item.id;panel.append(id);
  if(selected.kind==="node") {
    panel.append(field("표시 이름","text",item.label,value=>{
      if(!value.trim()||value.length>160)return say("이름은 1–160자로 입력하세요.");
      remember();item.label=value;refresh();sync();
    }));
    const ports=field("포트 수 (1–16)","number",item.ports,(value,input)=>{
      const count=Number(value);
      if(!Number.isInteger(count)||count<1||count>16){input.value=item.ports;return say("포트 수는 1–16 정수입니다.");}
      if(model.links.some(link=>(link.source===item.id&&link.source_port>=count)||(link.target===item.id&&link.target_port>=count))){
        input.value=item.ports;return say("줄일 포트의 연결을 먼저 정리하세요.");
      }
      remember();item.ports=count;item.x=Math.min(item.x,1200-nodeWidth(item));refresh();sync();
    });panel.append(ports);
    panel.append(field("장비 사용","checkbox",item.enabled,value=>{remember();item.enabled=value;refresh();sync();}));
  } else {
    const ports=document.createElement("p");
    ports.textContent=`${item.source}:eth${item.source_port} ↔ ${item.target}:eth${item.target_port}`;panel.append(ports);
    panel.append(field("링크 정격 Gb/s","number",item.rate_gbps,value=>{
      const rate=Number(value);
      if(!Number.isFinite(rate)||rate<=0||rate>1600)return say("정격은 0 초과 1600 이하입니다.");
      remember();item.rate_gbps=rate;refresh();sync();
    }));
    panel.append(field("케이블 ID","text",item.cable,value=>{
      if(value.length>160)return;
      remember();item.cable=value;refresh();sync();
    }));
    panel.append(field("SRLG (쉼표로 구분)","text",item.srlgs.join(", "),value=>{
      const groups=[...new Set(value.split(",").map(v=>v.trim()).filter(Boolean))];
      if(groups.length>32||groups.some(v=>v.length>80))return say("SRLG는 80자 이내, 최대 32개입니다.");
      remember();item.srlgs=groups;refresh();sync();
    }));
    panel.append(field("링크 사용","checkbox",item.enabled,value=>{remember();item.enabled=value;refresh();sync();}));
    const groupButton=document.createElement("button");groupButton.textContent="같은 케이블 전체 단선";
    groupButton.addEventListener("click",()=>{remember();for(const link of model.links)if(link.cable===item.cable)link.enabled=false;refresh();sync();});
    panel.append(groupButton);
  }
}
function refresh() {
  rebuildNetwork();
  countPairs();
  for(const fieldName of ["source","target"]) {
    const control=$('[data-field="'+fieldName+'"]'),old=control.value;
    control.replaceChildren(...model.nodes.map(node=>{const option=document.createElement("option");option.value=node.id;option.textContent=node.label;return option;}));
    if(model.nodes.some(node=>node.id===old))control.value=old;
    else {
      const hosts=model.nodes.filter(node=>node.role==="server");
      control.value=fieldName==="source" ? (hosts[0]?.id||model.nodes[0].id) :
        (hosts.length>1?hosts.at(-1).id:model.nodes.at(-1).id);
    }
  }
  if($('[data-field="source"]').value===$('[data-field="target"]').value && model.nodes.length>1)
    $('[data-field="target"]').selectedIndex=1;
  $('[data-field="routing"]').value=model.routing_mode;
  renderCanvas();renderProperties();
}
function sync() {
  if(!initial.callback)return;
  const value=clone(model),version=++syncGeneration;
  $('[data-field="bridge"]').textContent="Python 셀에 동기화 중입니다…";
  futureSave=futureSave.catch(()=>{}).then(async()=>{
    if(typeof google==="undefined" || !google.colab?.kernel?.invokeFunction)throw Error("Colab callback unavailable");
    await google.colab.kernel.invokeFunction(initial.callback,[value],{});
    if(version===syncGeneration)$('[data-field="bridge"]').textContent="Python 셀에 동기화됐습니다. 다음 셀에서 편집 모델을 사용할 수 있습니다.";
  }).catch(()=>{if(version===syncGeneration)$('[data-field="bridge"]').textContent="Python 동기화를 확인하지 못했습니다. JSON 저장 파일을 다음 셀에서 불러올 수 있습니다.";});
}
function newLink(id,port) {
  if(occupied(id,port))return say("이미 케이블이 연결된 포트입니다.");
  if(!pending){pending={id,port};renderCanvas();return say("연결할 상대 장비의 빈 포트를 누르세요.");}
  if(pending.id===id){pending=null;renderCanvas();return say("다른 장비의 포트를 선택하세요.");}
  remember();
  let key;do{key="LINK-"+(++sequence);}while(model.links.some(link=>link.id===key));
  model.links.push({id:key,source:pending.id,source_port:pending.port,target:id,target_port:port,
    rate_gbps:400,cable:"C-"+key,srlgs:[],enabled:true});
  selected={kind:"link",id:key};pending=null;refresh();sync();
}
function point(event) {
  const box=svg.getBoundingClientRect();
  return [(event.clientX-box.left)*1200/(box.width||1200),(event.clientY-box.top)*760/(box.height||760)];
}
svg.addEventListener("pointerdown",event=>{
  const port=event.target.closest("[data-port]");
  if(port){event.stopPropagation();newLink(port.dataset.owner,Number(port.dataset.port));return;}
  const group=event.target.closest("[data-node]");
  if(group){
    selected={kind:"node",id:group.dataset.node};
    if(mode==="move"){
      const node=model.nodes.find(n=>n.id===selected.id),[x,y]=point(event);
      drag={id:node.id,offsetX:x-node.x,offsetY:y-node.y,prior:snapshot(),moved:false};
      svg.setPointerCapture?.(event.pointerId);
    }
    refresh();return;
  }
  const link=event.target.closest("[data-link]");
  selected=link?{kind:"link",id:link.dataset.link}:null;pending=null;refresh();
});
svg.addEventListener("pointermove",event=>{
  if(!drag)return;
  const node=model.nodes.find(node=>node.id===drag.id),[x,y]=point(event);
  node.x=Math.max(0,Math.min(1200-nodeWidth(node)-10,1050,x-drag.offsetX));
  node.y=Math.max(0,Math.min(650,y-drag.offsetY));drag.moved=true;renderCanvas();
});
function finishDrag(){if(drag?.moved){history.push(drag.prior);if(history.length>50)history.shift();sync();}drag=null;}
svg.addEventListener("pointerup",finishDrag);svg.addEventListener("pointercancel",finishDrag);
svg.addEventListener("keydown",event=>{
  if(event.key!=="Enter"&&event.key!==" ")return;
  const port=event.target.closest("[data-port]"),node=event.target.closest("[data-node]"),link=event.target.closest("[data-link]");
  event.preventDefault();
  if(port)newLink(port.dataset.owner,Number(port.dataset.port));
  else if(node){selected={kind:"node",id:node.dataset.node};refresh();}
  else if(link){selected={kind:"link",id:link.dataset.link};refresh();}
});
function addNode(role) {
  if(model.nodes.length>=100)return say("최대 100개 장비를 지원합니다.");
  let index=1;while(model.nodes.some(node=>node.id===roleNames[role]+"-"+index))index++;
  const id=roleNames[role]+"-"+index;remember();
  model.nodes.push({id,label:id,role,ports:role==="server"||role==="nat"?1:4,
    x:120+(model.nodes.length%5)*175,y:160+(Math.floor(model.nodes.length/5)%3)*150,enabled:true});
  selected={kind:"node",id};refresh();sync();
}
for(const button of root.querySelectorAll("[data-role]"))button.addEventListener("click",()=>addNode(button.dataset.role));
function loadPreset(name) {
  remember();pending=null;selected=null;
  if(name==="research")model=clone(baseResearch);
  else {
    model={schema_version:"network-editor-1",routing_mode:"graph",nodes:[
      {id:"Host-1",label:"Ubuntu",role:"server",ports:1,x:80,y:220,enabled:true},
      {id:"Switch-1",label:"SW1",role:"switch",ports:8,x:470,y:220,enabled:true},
      {id:"NAT-1",label:"nat0",role:"nat",ports:1,x:470,y:540,enabled:true},
      ...[1,2,3].map((n)=>({id:"Router-"+n,label:"Router-"+n,role:"router",ports:4,x:930,y:80+(n-1)*180,enabled:true}))],links:[]};
    const wire=(id,a,ap,b,bp)=>({id,source:a,source_port:ap,target:b,target_port:bp,rate_gbps:1000,cable:id,srlgs:[],enabled:true});
    model.links.push(wire("L1","Host-1",0,"Switch-1",0),wire("L2","Switch-1",1,"NAT-1",0));
    for(let n=1;n<=3;n++)model.links.push(wire("R"+n,"Switch-1",n+1,"Router-"+n,0));
  }
  refresh();sync();
}
for(const button of root.querySelectorAll("[data-preset]"))button.addEventListener("click",()=>loadPreset(button.dataset.preset));
function download(filename,text,type) {
  const uri=URL.createObjectURL(new Blob([text],{type})),anchor=document.createElement("a");
  anchor.href=uri;anchor.download=filename;anchor.click();setTimeout(()=>URL.revokeObjectURL(uri),1000);
}
function csvExport() {
  const headers=["link","source","source_port","target","target_port","rate_gbps","cable","srlgs","enabled"];
  const quote=value=>'"'+String(value).replaceAll('"','""')+'"';
  return [headers.join(","),...model.links.map(link=>headers.map(key=>quote(key==="link"?link.id:key==="srlgs"?link.srlgs.join("|"):link[key])).join(","))].join("\n");
}
function validate(value) {
  if(!value||!Array.isArray(value.nodes)||!Array.isArray(value.links)||value.nodes.length<1||value.nodes.length>100||value.links.length>800)throw Error("장비 1–100개, 링크 최대 800개 JSON을 사용하세요.");
  const ids=new Set(),ports=new Set(),linkIds=new Set();
  for(const node of value.nodes){
    if(typeof node.id!=="string"||!node.id||node.id.length>80||ids.has(node.id)||!roles.includes(node.role)||
      !Number.isInteger(node.ports)||node.ports<1||node.ports>16||
      !Number.isFinite(node.x)||node.x<0||node.x>1050||!Number.isFinite(node.y)||node.y<0||node.y>650||
      node.x+nodeWidth(node)>1200||typeof node.label!=="string"||node.label.length>160||typeof node.enabled!=="boolean")throw Error("장비 ID·포트·좌표·상태를 확인하세요.");
    ids.add(node.id);
  }
  for(const link of value.links){
    if(typeof link.id!=="string"||!link.id||link.id.length>80||linkIds.has(link.id)||link.source===link.target||
      !Number.isFinite(link.rate_gbps)||link.rate_gbps<=0||link.rate_gbps>1600||
      typeof link.cable!=="string"||link.cable.length>160||!Array.isArray(link.srlgs)||link.srlgs.length>32||
      link.srlgs.some(v=>typeof v!=="string"||!v||v.length>80)||typeof link.enabled!=="boolean")throw Error("링크 속성과 중복 ID를 확인하세요.");
    for(const side of ["source","target"]){
      const node=value.nodes.find(node=>node.id===link[side]),port=link[side+"_port"],key=JSON.stringify([link[side],port]);
      if(!node||!Number.isInteger(port)||port<0||port>=node.ports||ports.has(key))throw Error("연결 포트가 없거나 중복 사용됐습니다.");
      ports.add(key);
    }
    linkIds.add(link.id);
  }
  if(!["graph","leaf_spine"].includes(value.routing_mode))throw Error("경로 모델이 올바르지 않습니다.");
  return clone(value);
}
for(const button of root.querySelectorAll("[data-action]"))button.addEventListener("click",()=>{
  const action=button.dataset.action;
  if(action==="move"||action==="connect"){
    mode=action;pending=null;
    for(const candidate of root.querySelectorAll('[data-action="move"],[data-action="connect"]'))candidate.setAttribute("aria-pressed",String(candidate.dataset.action===action));
    renderCanvas();return;
  }
  if(action==="undo"){
    if(history.length){model=JSON.parse(history.pop());selected=null;pending=null;refresh();sync();}
    return;
  }
  if(action==="delete"&&selected){
    if(selected.kind==="node"&&model.nodes.length===1)return say("최소 한 장비를 유지하세요.");
    remember();
    if(selected.kind==="node"){
      model.nodes=model.nodes.filter(node=>node.id!==selected.id);
      model.links=model.links.filter(link=>link.source!==selected.id&&link.target!==selected.id);
    }else model.links=model.links.filter(link=>link.id!==selected.id);
    selected=null;refresh();sync();return;
  }
  if(action==="fault"&&selected){
    const item=(selected.kind==="node"?model.nodes:model.links).find(item=>item.id===selected.id);
    remember();item.enabled=!item.enabled;refresh();sync();return;
  }
  if(action==="restore"){remember();for(const item of [...model.nodes,...model.links])item.enabled=true;refresh();sync();return;}
  if(action==="fit"){
    zoom=Math.max(.3,Math.min(1,$(".editor-board").clientWidth/1200));
    $('[data-field="zoom"]').value=Math.round(zoom*100);renderCanvas();return;
  }
  if(action==="json")download("network-topology.json",JSON.stringify(model,null,2),"application/json");
  if(action==="csv")download("network-connections.csv",csvExport(),"text/csv");
  if(action==="svg"){
    const drawing=svg.cloneNode(true);drawing.setAttribute("xmlns","http://www.w3.org/2000/svg");
    drawing.removeAttribute("style");drawing.setAttribute("width","1200");drawing.setAttribute("height","760");
    download("network-diagram.svg",new XMLSerializer().serializeToString(drawing),"image/svg+xml");
  }
  if(action==="python"){
    if(initial.callback)sync();
    else $('[data-field="bridge"]').textContent="이 화면은 브라우저 모드입니다. JSON을 저장한 뒤 노트북의 파일 불러오기 셀을 사용하세요.";
  }
});
$('[data-field="zoom"]').addEventListener("input",event=>{zoom=Number(event.target.value)/100;renderCanvas();});
$('[data-field="routing"]').addEventListener("change",event=>{remember();model.routing_mode=event.target.value;refresh();sync();});
for(const name of ["source","target"])$('[data-field="'+name+'"]').addEventListener("change",renderCanvas);
$('[data-field="import"]').addEventListener("change",async event=>{
  const file=event.target.files[0];if(!file)return;
  try{
    if(file.size>2000000)throw Error("2MB 이하 JSON을 사용하세요.");
    const imported=validate(JSON.parse(await file.text()));
    remember();model=imported;selected=null;pending=null;refresh();sync();
  }catch(error){say(error.message);}
  event.target.value="";
});
refresh();
if(initial.callback)sync();
