"""Small company server room: fixed frames and compact power/cooling shells. Existing controls/motion retained."""
import bpy, math, json
from pathlib import Path
out=Path(__file__).resolve().parents[1]/'assets'/'blender'/'server-room';out.mkdir(parents=True,exist_ok=True)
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
for kind,w,d,h in [('rack-frame',2.7,3,5),('ups',2.8,2.5,2.8),('pdu',2.2,2.2,2.5),('air-handler',3.5,3,3)]:
 bpy.ops.object.select_all(action='SELECT');bpy.ops.object.delete(use_global=False)
 steel=mat('Small IT room steel',(.40,.48,.53),.67,.34)
 paint=mat('Server-room graphite',(.075,.12,.15),.45,.42)
 silver=mat('Satin metal trim',(.60,.67,.69),.74,.30)
 white=mat('UPS light powder coat',(.81,.84,.83),.34,.33)
 if kind=='rack-frame':
  for sx in [-1,1]:
   for sy in [-1,1]:
    box('Radiused upright',(sx*w*.46,sy*d*.44,h*.5),(w*.065,d*.065,h-.12),steel,.025)
   box('Folded side panel',(sx*w*.48,0,.14+(h-.30)*.5),(w*.038,d*.78,h-.30),paint,.025)
   for j in range(10):box('Side lower ventilation',(sx*w*.502,-d*.30+j*d*.067,h*.18),(.015,d*.035,h*.10),silver,.004)
  box('Rounded top plate',(0,0,h-.06),(w,d,.14),steel,.035)
  box('Rounded base plate',(0,0,.11),(w,d,.14),steel,.035)
  for sx in [-1,1]:
   for sy in [-1,1]:cyl('Leveling foot',(sx*w*.40,sy*d*.38,.045),.07,.05,paint)
 elif kind=='ups':
  box('Compact UPS rounded chassis',(0,0,.14+h*.40),(w*.94,d*.86,h*.80),white,.045)
  for side in [-1,1]:
   for i in range(8):box('UPS side ventilation',(side*w*.477,-d*.28+i*d*.08,h*.32),(.018,.07,.15),paint,.005)
  for side in [-1,1]:box('UPS base foot',(side*w*.35,0,.09),(.14,d*.63,.10),paint,.018)
 elif kind=='pdu':
  box('Compact distribution panel',(0,0,.11+h*.435),(w*.94,d*.84,h*.87),steel,.045)
  for side in [-1,1]:
   for z in [h*.25,h*.62]:box('Panel hinge',(side*w*.43,-d*.49,z),(.055,.07,.11),silver,.009)
   for i in range(6):box('Panel side intake',(side*w*.48,-d*.26+i*d*.10,h*.32),(.018,.07,.14),paint,.004)
 elif kind=='air-handler':
  box('Compact precision cooling chassis',(0,0,.12+h*.455),(w*.92,d*.88,h*.91),steel,.055)
  for side in [-1,1]:
   box('Cooling service handle',(side*w*.31,-d*.50,h*.56),(.04,.06,h*.13),silver,.009)
   for i in range(8):box('Cooling side ventilation',(side*w*.465,-d*.28+i*d*.08,h*.34),(.018,.07,h*.23),paint,.005)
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
