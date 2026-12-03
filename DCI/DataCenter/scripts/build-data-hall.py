"""Data Hall fixed frame, CRAH shell and tray mounting detail; moving parts stay host-owned."""
import bpy, math, json
from pathlib import Path
out=Path(__file__).resolve().parents[1]/'assets'/'blender'/'hall';out.mkdir(parents=True,exist_ok=True)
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
for kind,w,d,h in [('rack-frame',3,3,6),('air-handler',4.5,3.5,4),('cable-tray',7,2,4.9)]:
 bpy.ops.object.select_all(action='SELECT');bpy.ops.object.delete(use_global=False)
 steel=mat('Brushed frame steel',(.42,.52,.59),.72,.30)
 paint=mat('Graphite coated enclosure',(.10,.17,.22),.50,.42)
 silver=mat('Aluminium trim',(.62,.70,.73),.78,.27)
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
 elif kind=='air-handler':
  box('Rounded CRAH chassis',(0,0,.12+h*.455),(w*.92,d*.88,h*.91),steel,.065)
  for side in [-1,1]:
   for z in [h*.24,h*.67]:box('Service hinge',(side*w*.40,-d*.49,z),(.07,.08,.18),silver,.012)
   for j in range(10):box('Side intake rib',(side*w*.465,-d*.28+j*d*.06,h*.34),(.02,d*.032,h*.28),paint,.006)
  for sx in [-1,1]:box('Service handle',(sx*w*.31,-d*.50,h*.55),(.05,.07,h*.14),silver,.015)
 elif kind=='cable-tray':
  # End brackets and suspension detail only; the host owns open rails/rungs/cables.
  length=w*.92;depth=d*.72;level=h*.70
  for x in [-length*.40,length*.40]:
   for sy in [-1,1]:
    box('Tray mounting cleat',(x,sy*depth*.54,level),(.12,.08,.23),silver,.012)
    cyl('Cleat fastener',(x,sy*depth*.54,level+.14),.028,.035,steel)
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
