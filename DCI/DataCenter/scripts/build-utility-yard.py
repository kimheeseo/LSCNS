"""Blender Utility Yard shells/detail. Coordinates normalized to existing asset bounds.
Run: blender -b --threads 2 --python scripts/build-utility-yard.py
"""
import bpy, math, json
from pathlib import Path
out=Path(__file__).resolve().parents[1]/'assets'/'blender'/'utility';out.mkdir(parents=True,exist_ok=True)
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
for kind,w,d,h in [('transformer',5,5,4),('switchgear',6,3,4),('generator',8,5,4),('ats',4,3,3),('fuel-tank',5,4,3)]:
 bpy.ops.object.select_all(action='SELECT');bpy.ops.object.delete(use_global=False)
 steel=mat(kind+' brushed steel',(.40,.48,.51),.72,.32)
 dark=mat(kind+' graphite seals',(.035,.048,.056),.15,.72)
 paint=mat(kind+' coated metal',(.30,.39,.44) if kind!='fuel-tank' else (.28,.34,.24),.48,.4)
 ceramic=mat('Ivory ceramic',(.78,.75,.65),.04,.24)
 brass=mat('Terminal brass',(.52,.34,.13),.8,.27)
 if kind=='transformer':
  box('Oil tank rounded seams',(0,0,.34+h*.33),(w*.86,d*.82,h*.66),paint,.08)
  for side in [-1,1]:
   for i in range(11):
    x=-w*.35+i*w*.07
    box('Radiator folded cooling plate',(x,side*d*.447,h*.31+h*.28),(w*.038,.11,h*.56),steel,.025)
   for y in [.12,.62]:
    box('Radiator header',(0,side*d*.447,y*h+.0325),(w*.78,.10,.065),paint)
  for i in [-1,0,1]:
   cyl('Porcelain bushing',(i*w*.23,0,h*.82),.13,h*.2,ceramic)
   for j in range(7):ring('Insulator shed',(i*w*.23,0,h*.735+j*h*.025),.15,.027,ceramic)
   cyl('Terminal',(i*w*.23,0,h*.89+.08),.09,.16,brass)
 elif kind=='generator':
  box('Acoustic enclosure',(0,0,.55+h*.305),(w*.84,d*.78,h*.61),paint,.10)
  for side in [-1,1]:
   for i in range(12):
    o=box('Angled intake louver',(w*.08,side*d*.402,h*.24+i*h*.042),(w*.51,.045,.045),dark,.008)
    o.rotation_euler.x=side*.3
   for x in [-w*.10,w*.27]:
    box('Service panel seam',(x,side*d*.397,h*.48),(.018,.024,h*.40),steel,.005)
   box('Service latch',(w*.29,side*d*.409,h*.52),(.07,.055,.22),steel)
  for x in [-w*.34,w*.34]:
   for y in [-d*.32,d*.32]:box('Vibration isolation pad',(x,y,.20),(.30,.30,.18),dark,.03)
 elif kind=='switchgear':
  box('Metalclad folded shell',(0,0,.08+h*.46),(w*.98,d*.86,h*.92),paint,.07)
  for i in range(5):
   x=-w*.39+i*w*.195
   for z in [.19*h,.68*h]:
    box('Service door hinge',(x-w*.077,d*.48+.04,z),(.06,.045,.18),steel)
   box('Lower louver frame',(x,d*.48+.048,h*.20),(w*.13,.025,h*.09),dark)
   for row in range(4):box('Lower folded vent',(x,d*.48+.069,h*(.17+row*.018)),(w*.12,.025,.018),steel,.005)
 elif kind=='ats':
  box('ATS folded shell',(0,0,.12+h*.43),(w*.96,d*.84,h*.86),paint,.06)
  for x in [-w*.46,w*.46]:
   for z in [h*.25,h*.65]:box('Access hinge',(x,d*.44,z),(.07,.09,.16),steel)
  for side in [-1,1]:
   for j in range(8):box('Side vent',(side*w*.485,-d*.2+j*d*.055,h*.28),(.025,.08,.20),dark,.007)
 elif kind=='fuel-tank':
  r=min(w,d)*.39
  cyl('Rolled fuel vessel',(0,0,.18+h*.425),r,h*.85,paint)
  for z in [.22*h,.48*h,.75*h]:ring('Circumferential weld bead',(0,0,z),r+.007,.018,steel)
  cyl('Inspection manway',(0,0,.18+h*.85+.035),r*.26,.07,steel)
  for i in range(12):
   angle=i*math.tau/12
   cyl('Manway fastener',(r*.22*math.cos(angle),r*.22*math.sin(angle),.18+h*.85+.085),.026,.025,brass)
  # Handrail and ladder at side: labels and animated stack stay untouched.
  for z in [h*.49,h*.68]:ring('Service platform handrail',(0,0,z),r+.10,.025,steel)
  for i in range(10):
   angle=i*math.tau/10
   cyl('Handrail stanchion',((r+.10)*math.cos(angle),(r+.10)*math.sin(angle),h*.585),.025,h*.19,steel)
 # Join by material, then normalize for Three.js x/height/depth scaling.
 for material in list(bpy.data.materials):
  objects=[o for o in bpy.context.scene.objects if o.type=='MESH' and o.data.materials and o.data.materials[0]==material]
  if not objects:continue
  bpy.ops.object.select_all(action='DESELECT')
  for o in objects:o.select_set(True)
  bpy.context.view_layer.objects.active=objects[0];bpy.ops.object.join()
  o=bpy.context.object;bpy.ops.object.transform_apply(location=True,rotation=True,scale=True)
  for v in o.data.vertices:v.co.x/=w;v.co.y/=d;v.co.z/=h
 bpy.ops.wm.save_as_mainfile(filepath=str(out/(kind+'.blend')),compress=True)
 bpy.ops.export_scene.gltf(filepath=str(out/(kind+'.glb')),export_format='GLB',export_yup=True)
 manifest[kind]={'file':kind+'.glb','bytes':(out/(kind+'.glb')).stat().st_size,'nominalDimensions':[w,h,d]}
(out/'manifest.json').write_text(json.dumps(manifest,indent=2)+'\n')
