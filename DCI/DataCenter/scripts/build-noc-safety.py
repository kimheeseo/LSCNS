"""NOC/Safety static consoles/workbenches and suppression vessel bodies; original operators/displays/valves remain."""
import bpy, math, json
from pathlib import Path
out=Path(__file__).resolve().parents[1]/'assets'/'blender'/'ops';out.mkdir(parents=True,exist_ok=True)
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
for kind,w,d,h in [('noc',7,5,3),('security',5,5,3),('desk',7,3,3),('maintenance',7,3,3),('fire',4,4,4)]:
 bpy.ops.object.select_all(action='SELECT');bpy.ops.object.delete(use_global=False)
 steel=mat('Ops brushed steel',(.40,.50,.56),.68,.33)
 dark=mat('Ops graphite',(.05,.085,.11),.30,.52)
 top=mat('Worktop finish',(.37,.27,.17),.12,.48)
 silver=mat('Silver trim',(.62,.69,.72),.75,.29)
 red=mat('Suppression vessel red',(.49,.16,.21),.42,.38)
 if kind=='noc':
  box('Rounded NOC worktop',(0,d*.14,.20+h*.08),(w*.84,d*.25,h*.16),top,.06)
  box('Console front panel',(0,d*.27,.09+h*.155),(w*.86,.09,h*.31),dark,.035)
  for side in [-1,1]:
   box('Console pedestal',(side*w*.32,d*.14,.20),(w*.10,d*.20,.30),steel,.035)
   box('Monitor support',(side*w*.20,d*.04,h*.40),(.05,.06,h*.18),silver,.012)
 elif kind=='security':
  box('Rounded reception worktop',(0,-d*.10,.18+h*.07),(w*.78,d*.29,h*.14),top,.06)
  box('Reception front panel',(0,-d*.25,.08+h*.15),(w*.80,.10,h*.30),dark,.04)
  for side in [-1,1]:box('Counter support',(side*w*.30,-d*.10,.19),(w*.12,d*.22,.25),steel,.025)
 elif kind in ['desk','maintenance']:
  box('Rounded workbench surface',(0,0,.63),(w*.86,d*.72,.18),steel,.055)
  box('Workbench front',(0,-d*.28,.39),(w*.80,.15,.66),dark,.04)
  for side in [-1,1]:
   box('Workbench leg',(side*w*.35,d*.24,.29),(.09,.09,.54),silver,.018)
   box('Adjustable bench foot',(side*w*.35,d*.24,.055),(.18,.18,.06),dark,.015)
  if kind=='maintenance':
   box('Tool drawer face',(-w*.24,-d*.31,.46),(w*.26,.035,.16),steel,.012)
   box('Tool drawer handle',(-w*.24,-d*.335,.46),(w*.11,.03,.025),silver,.009)
 elif kind=='fire':
  radius=min(w,d)*.12
  for i in range(4):
   x=-w*.32+i*w*.21
   cyl('Smooth pressure vessel',(x,0,.13+h*.345),radius,h*.69,red)
   bpy.ops.mesh.primitive_uv_sphere_add(segments=24,ring_count=12,location=(x,0,.13+h*.68))
   o=bpy.context.object;o.name='Rounded vessel shoulder';o.scale=(radius,radius,h*.05);o.data.materials.append(red)
   bpy.ops.object.transform_apply(location=False,rotation=False,scale=True)
   cyl('Vessel neck',(x,0,h*.79),radius*.28,h*.08,steel)
   for z in [h*.27,h*.61]:ring('Vessel restraint strap',(x,0,z),radius+.018,.027,silver)
   box('Bottle retaining foot',(x,0,.11),(radius*1.9,radius*1.3,.08),dark,.025)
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
