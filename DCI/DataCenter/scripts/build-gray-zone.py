"""Gray Zone Blender static shells/detail. Run with blender -b --threads 2 --python scripts/build-gray-zone.py"""
import bpy, math, json
from pathlib import Path
out=Path(__file__).resolve().parents[1]/'assets'/'blender'/'gray';out.mkdir(parents=True,exist_ok=True)
manifest={}
def mat(name,color,metal,rough):
 m=bpy.data.materials.new(name);m.use_nodes=True;p=m.node_tree.nodes.get('Principled BSDF')
 p.inputs['Base Color'].default_value=(*color,1);p.inputs['Metallic'].default_value=metal;p.inputs['Roughness'].default_value=rough
 return m
def box(name,xyz,size,material,bevel=.015):
 bpy.ops.mesh.primitive_cube_add(size=1,location=xyz);o=bpy.context.object;o.name=name;o.dimensions=size
 bpy.ops.object.transform_apply(location=False,rotation=False,scale=True);o.data.materials.append(material)
 mod=o.modifiers.new('Folded metal edge','BEVEL');mod.width=bevel;mod.segments=3
 bpy.ops.object.modifier_apply(modifier=mod.name)
 mod=o.modifiers.new('Weighted manufacturing normals','WEIGHTED_NORMAL');bpy.ops.object.modifier_apply(modifier=mod.name)
 return o
def cyl(name,xyz,r,depth,material):
 bpy.ops.mesh.primitive_cylinder_add(vertices=32,radius=r,depth=depth,location=xyz);o=bpy.context.object;o.name=name;o.data.materials.append(material)
 mod=o.modifiers.new('Rolled edge','BEVEL');mod.width=.018;mod.segments=2;bpy.ops.object.modifier_apply(modifier=mod.name)
 mod=o.modifiers.new('Weighted normals','WEIGHTED_NORMAL');bpy.ops.object.modifier_apply(modifier=mod.name)
 return o
def ring(name,xyz,major,minor,material):
 bpy.ops.mesh.primitive_torus_add(major_segments=40,minor_segments=8,location=xyz,major_radius=major,minor_radius=minor)
 o=bpy.context.object;o.name=name;o.data.materials.append(material)
 for f in o.data.polygons:f.use_smooth=True
 return o
for kind,w,d,h in [('ups',6,4,5),('battery-bank',7,3,3),('pdu',6,3,4),('cdu',5,4,4),('busway',7,4,2)]:
 bpy.ops.object.select_all(action='SELECT');bpy.ops.object.delete(use_global=False)
 steel=mat(kind+' brushed steel',(.55,.61,.64),.78,.28)
 dark=mat(kind+' graphite',(.025,.04,.05),.2,.65)
 paint=mat(kind+' coated cabinet',(.28,.36,.42),.50,.38)
 white=mat('UPS white powder coat',(.82,.85,.84),.38,.3)
 if kind=='ups':
  box('UPS rounded white chassis',(0,0,.14+h*.4),(w*.94,d*.86,h*.80),white,.07)
  for x in [-w*.36,w*.34]:
   for row in range(4):
    # Fan guard rings on the original local -Z intake face.
    o=cyl('Fan hub',(x,-d*.48-.10,h*(.22+row*.145)),.045,.028,steel);o.rotation_euler.x=math.pi/2
    for r in [.065,.10,.14]:
     o=ring('Intake guard',(x,-d*.48-.11,h*(.22+row*.145)),r,.009,steel);o.rotation_euler.x=math.pi/2
  for x in [-w*.465,w*.465]:
   for j in range(9):box('Side folded vent',(x,-d*.28+j*d*.065,h*.35),(.025,.11,.20),dark,.007)
  for y in [-d*.32,d*.32]:
   for z in [h*.22,h*.68]:box('Side service latch',(w*.477,y,z),(.045,.10,.16),steel,.01)
 elif kind=='battery-bank':
  box('Battery rounded enclosure',(0,0,.14+h*.44),(w*.97,d*.85,h*.88),paint,.065)
  for bay in range(3):
   x=-w*.30+bay*w*.30
   for row in range(4):
    z=h*(.24+row*.145)
    box('Module service handle',(x,-d*.48-.085,z+h*.055),(w*.10,.06,.025),steel,.009)
    for side in [-1,1]:
     o=cyl('Captive module screw',(x+side*w*.077,-d*.48-.08,z+h*.04),.018,.018,steel);o.rotation_euler.x=math.pi/2
  for side in [-1,1]:
   for i in range(9):box('Battery side ventilation',(side*w*.49,-d*.30+i*d*.075,h*.35),(.018,.06,.21),dark,.005)
 elif kind=='pdu':
  box('PDU folded rounded enclosure',(0,0,.11+h*.435),(w*.94,d*.84,h*.87),paint,.055)
  for bay in range(4):
   x=-w*.34+bay*w*.225
   for z in [h*.24,h*.65]:box('Feeder door hinge',(x-w*.088,-d*.48-.04,z),(.06,.08,.16),steel,.012)
   for i in range(5):box('Feeder lower louver',(x,-d*.48-.045,h*(.17+i*.018)),(w*.14,.02,.018),dark,.004)
  for side in [-1,1]:box('Service seam',(side*w*.477,0,h*.49),(.012,d*.65,.018),steel,.004)
 elif kind=='cdu':
  box('CDU rounded cabinet',(0,0,.12+h*.465),(w*.92,d*.90,h*.93),paint,.06)
  for side in [-1,1]:
   for i in range(8):box('CDU side intake',(side*w*.465,-d*.25+i*d*.07,h*.36),(.025,.09,.20),dark,.008)
   for z in [h*.27,h*.64]:box('Service door hinge',(side*w*.395,d*.49,z),(.07,.075,.15),steel,.012)
  for x in [-w*.25,w*.25]:
   for z in [h*.17,h*.42]:ring('Manifold union collar',(x,-d*.48-.06,z),.16,.026,steel)
   box('CDU handle',(x,d*.51,h*.40),(.045,.06,h*.14),steel,.012)
 elif kind=='busway':
  run=d*.91;sw=min(w*.34,1.34);z=h*.72
  box('Rounded aluminium bus duct',(0,0,z+h*.075),(sw,run,h*.15),steel,.025)
  for i in range(-2,3):
   y=i*run*.165
   for side in [-1,1]:
    box('Joint cover edge',(side*sw*.59,y,z+h*.11),(.045,run*.04,h*.20),steel,.008)
    for x in [-sw*.40,sw*.40]:cyl('Joint top bolt',(x,y,z+h*.23),.028,.025,dark)
  for side in [-1,1]:
   for i in range(4):box('Longitudinal extrusion rib',(side*sw*.505,0,z+h*(.018+i*.035)),(.015,run*.96,.012),dark,.004)
 # Four or fewer material batches; normalize Blender XYZ to host width/depth/height.
 for material in list(bpy.data.materials):
  objects=[o for o in bpy.context.scene.objects if o.type=='MESH' and o.data.materials and o.data.materials[0]==material]
  if not objects:continue
  bpy.ops.object.select_all(action='DESELECT')
  for o in objects:o.select_set(True)
  bpy.context.view_layer.objects.active=objects[0]
  if len(objects)>1:bpy.ops.object.join()
  o=bpy.context.object;bpy.ops.object.transform_apply(location=True,rotation=True,scale=True)
  for v in o.data.vertices:v.co.x/=w;v.co.y/=d;v.co.z/=h
 bpy.ops.wm.save_as_mainfile(filepath=str(out/(kind+'.blend')),compress=True)
 bpy.ops.export_scene.gltf(filepath=str(out/(kind+'.glb')),export_format='GLB',export_yup=True)
 manifest[kind]={'file':kind+'.glb','bytes':(out/(kind+'.glb')).stat().st_size,'nominalDimensions':[w,h,d]}
(out/'manifest.json').write_text(json.dumps(manifest,indent=2)+'\n')
