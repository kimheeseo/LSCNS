"""NOC/Safety static consoles/workbenches and suppression vessel bodies; original operators/displays/valves remain."""
import bpy, math, json
from pathlib import Path
out=Path(__file__).resolve().parents[1]/'assets'/'blender'/'campus';out.mkdir(parents=True,exist_ok=True)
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
for kind,w,d,h in [('visitor-center',11,5,3),('portal',9,3,3),('scanner',8,3.5,3),('reception',4.2,2.2,1.8),('identity-camera',2.6,2.4,3.8),('mantrap-trim',4,4,3),('parking-detail',12,8,3.6)]:
 bpy.ops.object.select_all(action='SELECT');bpy.ops.object.delete(use_global=False)
 steel=mat('Brushed aluminium',(.48,.58,.63),.72,.32)
 dark=mat('Graphite powder coat',(.06,.105,.14),.24,.48)
 light=mat('Pale architectural cladding',(.68,.73,.74),.32,.48)
 if kind=='visitor-center':
  box('Bevelled visitor building',(0,0,.06+h*.415),(w*.96,d*.90,h*.83),light,.065)
  for x in [-w*.45,w*.45]:box('Corner reveal',(x,-d*.457,h*.43),(.055,.035,h*.76),dark,.009)
  for x in [-w*.25,0,w*.25]:box('Facade mullion',(x,d*.462,h*.46),(.055,.055,h*.68),steel,.012)
  box('Roof parapet',(0,0,h*.91),(w*.99,d*.94,.12),steel,.03)
 elif kind=='portal':
  for x in [-w*.34,w*.34]:
   box('Rounded portal column',(x,0,.06+h*.455),(w*.13,d*.42,h*.91),steel,.045)
   box('Column base shoe',(x,0,.10),(w*.16,d*.47,.16),dark,.025)
  box('Portal header',(0,0,h*.86+.11),(w*.88,d*.44,.22),steel,.04)
 elif kind=='scanner':
  # Preserve scanner tunnel opening, conveyor, curtains and operational display.
  box('Scanner rounded roof',(0,0,.68+h*.53-.09),(w*.54,d*.82,.18),light,.05)
  box('Scanner lower chassis',(0,0,.76),(w*.54,d*.82,.16),dark,.035)
  for x in [-w*.24,w*.24]:box('Scanner tunnel side',(x,0,.68+h*.265),(w*.06,d*.82,h*.53),light,.04)
  for x in [-w*.20,w*.20]:box('Scanner support foot',(x,0,.34),(.14,d*.70,.60),steel,.025)
 elif kind=='reception':
  box('Rounded reception worktop',(0,0,.63),(w*.86,d*.72,.18),steel,.05)
  box('Reception modesty panel',(0,d*.28,.39),(w*.80,.15,.66),dark,.03)
  for x in [-w*.34,w*.34]:box('Desk leg',(x,-d*.22,.28),(.09,.09,.52),steel,.018)
 elif kind=='identity-camera':
  box('Rounded camera upright',(0,0,.12+h*.36),(w*.15,d*.15,h*.72),steel,.045)
  box('Camera head housing',(0,d*.08,h*.82),(w*.55,d*.15,h*.20),dark,.035)
 elif kind=='mantrap-trim':
  for x in [-w*.40,w*.40]:
   box('Interlock structural post',(x,0,.05+h*.46),(w*.07,d*.82,h*.92),steel,.035)
   box('Post footplate',(x,0,.09),(w*.10,d*.87,.08),dark,.016)
 elif kind=='parking-detail':
  for x in [-w*.22,w*.22]:
   box('Parking wheel restraint',(x,d*.27,.16),(w*.20,.16,.12),dark,.035)
  for x in [-w*.47,w*.47]:box('Parking edge kerb',(x,0,.16),(.13,d*.92,.20),light,.025)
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
