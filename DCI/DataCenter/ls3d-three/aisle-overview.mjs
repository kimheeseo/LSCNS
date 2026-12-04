// Ceiling-view teaching layer, using the existing rack footprint and row spacing.
export function aisleLayout(assets){
 const racks=assets.filter(a=>a.zone==='hall'&&/^(gpu-\d+-\d+|storage(?:-\d+)?)$/.test(a.id));
 const rows=[...new Set(racks.map(a=>a.z))].sort((a,b)=>a-b);
 if(rows.length<3)return null;
 const minX=Math.min(...racks.map(a=>a.x-a.w/2)),maxX=Math.max(...racks.map(a=>a.x+a.w/2));
 const minZ=Math.min(...racks.map(a=>a.z-a.d/2)),maxZ=Math.max(...racks.map(a=>a.z+a.d/2));
 const lanes=rows.slice(0,2).map((z,i)=>{
  const first=racks.filter(a=>a.z===z),next=racks.filter(a=>a.z===rows[i+1]);
  const start=Math.max(...first.map(a=>a.z+a.d/2)),end=Math.min(...next.map(a=>a.z-a.d/2));
  return {kind:i?'hot':'cold',z:(start+end)/2,depth:end-start,width:maxX-minX,x:(minX+maxX)/2};
 });
 return {racks,rows,lanes,center:[(minX+maxX)/2,.1,(minZ+maxZ)/2],width:maxX-minX+4,depth:maxZ-minZ+4};
}
export function aisleCamera(layout,aspect=1.6){
 const distance=Math.max(layout.depth,layout.width/Math.max(.35,aspect))/(2*Math.tan(Math.PI/8)) *1.24;
 return {yaw:0,pitch:Math.PI/2-.001,distance,target:layout.center.slice()};
}
export function createAisleOverview(THREE,{cube}){
 const root=new THREE.Group();root.name='aisle-overview';root.visible=false;let signature='';
 function clear(){root.traverse(o=>{if(o.userData.ownedTexture){o.userData.ownedTexture.dispose();o.geometry.dispose();o.material.dispose();}});root.clear();signature='';}
 function label(lane){
  if(typeof document==='undefined')return;
  const canvas=document.createElement('canvas');canvas.width=1024;canvas.height=256;const ctx=canvas.getContext('2d');if(!ctx)return;
  ctx.fillStyle='#ffffff';ctx.textAlign='center';ctx.font='bold 78px sans-serif';ctx.fillText(lane.kind==='cold'?'COLD AISLE':'HOT AISLE',512,100);
  ctx.font='bold 52px "Malgun Gothic",sans-serif';ctx.fillText(lane.kind==='cold'?'냉기 공급 · 전면 ↔ 전면':'배기 회수 · 후면 ↔ 후면',512,200);
  const texture=new THREE.CanvasTexture(canvas);texture.colorSpace=THREE.SRGBColorSpace;
  const mesh=new THREE.Mesh(new THREE.PlaneGeometry(lane.width*.78,2.5),new THREE.MeshBasicMaterial({map:texture,transparent:true,depthWrite:false}));
  mesh.name='aisle-label:'+lane.kind;mesh.rotation.x=-Math.PI/2;mesh.position.set(lane.x,.16,lane.z);mesh.userData.ownedTexture=texture;root.add(mesh);
 }
 function update(layout,active){
  root.visible=!!active&&!!layout;if(!root.visible)return;
  const sig=JSON.stringify(layout);if(sig===signature)return;clear();signature=sig;
  cube(root,layout.center[0],-.1,layout.center[2],layout.width,.1,layout.depth,'#21323d');
  for(const lane of layout.lanes){const m=cube(root,lane.x,.015,lane.z,lane.width,.04,lane.depth,lane.kind==='cold'?'#168dff':'#ed3e48');m.name='aisle-lane:'+lane.kind;label(lane);}
  for(const a of layout.racks){
   const m=cube(root,a.x,.08,a.z,a.w,.18,a.d,'#788d99');m.name='aisle-rack:'+a.id;
   // Opposed fronts around cold aisle; opposed exhausts around hot aisle.
   const row=layout.rows.indexOf(a.z),front=row===1?-1:1;
   cube(root,a.x,.275,a.z+front*(a.d/2-.12),a.w*.91,.025,.20,'#57c7ff');
   cube(root,a.x,.275,a.z-front*(a.d/2-.12),a.w*.91,.025,.20,'#ff7a7f');
  }
 }
 return {root,update,dispose:clear};
}
