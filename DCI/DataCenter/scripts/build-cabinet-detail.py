"""Run from DataCenter: blender -b --python scripts/build-cabinet-detail.py"""
import bpy
from pathlib import Path
bpy.ops.object.select_all(action='SELECT')
bpy.ops.object.delete(use_global=False)
out = Path(__file__).resolve().parents[1] / 'assets' / 'blender'
out.mkdir(parents=True, exist_ok=True)
def material(name, color, metal, rough):
    m = bpy.data.materials.new(name); m.diffuse_color = (*color, 1); m.use_nodes = True
    p = m.node_tree.nodes.get('Principled BSDF')
    p.inputs['Base Color'].default_value = (*color, 1)
    p.inputs['Metallic'].default_value = metal; p.inputs['Roughness'].default_value = rough
    return m
steel = material('Brushed stainless hardware', (.48,.54,.57), .85, .3)
paint = material('Graphite folded steel', (.055,.069,.078), .55, .4)
def box(name, pos, size, mat, bevel=.003):
    bpy.ops.mesh.primitive_cube_add(size=1, location=pos)
    o=bpy.context.object; o.name=name; o.dimensions=size
    bpy.ops.object.transform_apply(location=False, rotation=False, scale=True)
    o.data.materials.append(mat)
    mod=o.modifiers.new('Manufactured edge radius','BEVEL'); mod.width=bevel; mod.segments=3
    bpy.context.view_layer.objects.active=o; bpy.ops.object.modifier_apply(modifier=mod.name)
# Side hardware preserves original fronts, labels and controls.
for side in [-1,1]:
    for depth in [-.37,.37]:
        box('Folded corner rail', (side*.472,depth,.49), (.018,.025,.78), paint)
        for height in [.15,.40,.65,.84]:
            bpy.ops.mesh.primitive_cylinder_add(vertices=12, radius=.009, depth=.008,
                location=(side*.484,depth,height), rotation=(0,1.57079632679,0))
            o=bpy.context.object; o.name='Side panel captive fastener'; o.data.materials.append(steel)
    for height in [.17,.80]:
        box('Side service handle', (side*.484,0,height), (.016,.15,.014), steel)
    for i in range(9):
        box('Side ventilation louver', (side*.478,-.24+i*.06,.28), (.012,.032,.055), paint,.002)
# Join by material to keep the supplemental kit to two draw calls.
for mat in [steel,paint]:
    bpy.ops.object.select_all(action='DESELECT')
    objects=[o for o in bpy.context.scene.objects if o.type=='MESH' and o.data.materials[0]==mat]
    for o in objects: o.select_set(True)
    bpy.context.view_layer.objects.active=objects[0]; bpy.ops.object.join()
bpy.ops.wm.save_as_mainfile(filepath=str(out/'cabinet-detail.blend'))
bpy.ops.export_scene.gltf(filepath=str(out/'cabinet-detail.glb'),export_format='GLB',export_yup=True)
print('Cabinet detail exported')
