"""Build Cooling Plant replacement shells/detail; existing controls and pipework remain.\nRun with blender -b --threads 2 --python scripts/build-cooling-plant.py\n"""
import bpy, math, json
from pathlib import Path
out=Path(__file__).resolve().parents[1]/'assets'/'blender'/'cooling';out.mkdir(parents=True,exist_ok=True)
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
for kind,w,d,h in [('cooling-tower',7,7,8),('chiller',5,5,4),('water-tank',6,6,6),('pump-hx',6,4,3),('cdu',5,4,3)]:
 bpy.ops.object.select_all(action='SELECT');bpy.ops.object.delete(use_global=False)
 steel=mat(kind+' stainless steel',(.55,.64,.67),.8,.28)
 dark=mat(kind+' rubber and intake backing',(.025,.05,.065),.1,.7)
 paint=mat(kind+' blue coated steel',(.23,.45,.55),.48,.37)
 brass=mat(kind+' brass fittings',(.55,.37,.15),.78,.29)
 if kind=='cooling-tower':
  box('Fill enclosure with folded edges',(0,0,h*.435),(w*.90,d*.86,h*.53),paint,.085)
  for side in [-1,1]:
   for i in range(14):
    box('Intake louver rolled edge',(-w*.39+i*w*.06,side*d*.48,h*.47),(w*.036,.13,h*.38),steel,.022)
  # Open fan guard: concentric wires and radial supports, leaving host blades visible.
  radius=min(w,d)*.34
  for i in range(1,7):ring('Fan guard ring',(0,0,h*.95+.035),radius*i/6,.018,steel)
  for i in range(8):
   angle=i*math.tau/8
   o=box('Radial fan guard support',(0,0,h*.95+.035),(radius*2,.025,.035),steel,.008);o.rotation_euler.z=angle
  cyl('Fan guard hub',(0,0,h*.95+.035),.14,.08,steel)
  for x in [-w*.43,w*.43]:
   for y in [-d*.40,d*.40]:box('Tower structural corner',(x,y,h*.48),(.10,.10,h*.62),paint)
 elif kind=='chiller':
  box('Folded chiller chassis',(0,0,.14+h*.335),(w*.95,d*.85,h*.67),paint,.065)
  for i in range(23):
   box('Condenser folded fin',(-w*.40+i*w*.8/22,-d*.48,h*.47),(w*.018,.065,h*.34),steel,.009)
  for i in [-1,0,1]:
   x=i*w*.25
   cyl('Compressor casing',(x,0,h*.785),min(w,d)*.13,h*.19,steel)
   ring('Compressor cover seam',(x,0,h*.88),min(w,d)*.12,.018,dark)
  for x in [-w*.28,w*.28]:
   ring('Supply return flange',(x,d*.49,h*.73),.20,.035,brass)
  for x in [-w*.39,w*.39]:
   for y in [-d*.33,d*.33]:box('Isolation mount',(x,y,.11),(.23,.25,.16),dark,.025)
 elif kind=='water-tank':
  radius=min(w,d)*.38
  cyl('Insulated rolled vessel',(0,0,.19+h*.44),radius,h*.88,paint)
  for z in [h*.16,h*.49,h*.78]:ring('Stainless cladding strap',(0,0,z+.025),radius+.018,.026,steel)
  cyl('Upper inspection cover',(0,0,h*.99+.04),radius*.23,.075,steel)
  for i in range(12):
   angle=i*math.tau/12
   cyl('Cover fastener',(radius*.20*math.cos(angle),radius*.20*math.sin(angle),h*.99+.09),.025,.03,brass)
  for angle in [0,math.pi/2,math.pi,math.pi*1.5]:
   o=box('Vertical cladding seam',(radius*math.cos(angle),radius*math.sin(angle),h*.52),(.018,.018,h*.78),steel,.004)
 elif kind=='pump-hx':
  box('Plate exchanger end frame',(-w*.18,0,.34+h*.36),(w*.49,d*.65,h*.72),paint,.055)
  for i in range(19):
   box('Heat exchanger plate edge',(-w*.35+i*w*.031*12/18,d*.35,h*.775),(w*.012,.09,h*.43),steel,.006)
  for x in [w*.25,w*.40]:
   radius=min(w,d)*.16
   cyl('Pump volute',(x,-d*.14,.20+h*.225),radius,h*.45,paint)
   for j in range(8):
    angle=j*math.tau/8
    cyl('Motor cooling rib',(x+.34*math.cos(angle),-d*.14+.34*math.sin(angle),h*.56+.225),.025,.45,steel)
   ring('Pump connection flange',(x,-d*.14,.20+h*.45),radius*.94,.03,steel)
 elif kind=='cdu':
  box('CDU folded enclosure',(0,0,.12+h*.465),(w*.92,d*.90,h*.93),paint,.055)
  for side in [-1,1]:
   for i in range(9):box('Cabinet side louver',(side*w*.465,-d*.27+i*d*.067,h*.39),(.025,.11,.18),dark,.01)
   for z in [h*.24,h*.60]:box('Door hinge',(side*w*.40,d*.49,z),(.09,.08,.16),steel)
  for x in [-w*.25,w*.25]:
   for z in [h*.18,h*.45]:ring('Coolant pipe coupling',(x,-d*.55,z),.16,.035,brass)
   box('Service handle',(x,d*.505,h*.43),(.045,.075,h*.15),steel,.015)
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
