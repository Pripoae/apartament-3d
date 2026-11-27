#!/usr/bin/env python3
"""Blender Python scene builder (run via: blender --background --python 3d/blender_setup.py -- <blender_dir>).
Imports apartament.glb, configures AMD HIP / HIP-RT (RX 9070 XT) + OpenImageDenoise + EEVEE Next,
upgrades glass/mirror/emissive/PBR materials, adds Nishita Physical Sky + 34 named cameras,
and saves a self-contained apartament.blend ready for native GPU walkthroughs & photorealistic renders."""
import math
import sys
from pathlib import Path
import bpy
from mathutils import Vector

argv = sys.argv[sys.argv.index('--') + 1:] if '--' in sys.argv else []
BDIR = Path(argv[0]) if argv else Path(__file__).resolve().parent.parent / 'blender'
GLB = BDIR / 'apartament.glb'
OUT_BLEND = BDIR / 'apartament.blend'
META_JSON = BDIR / 'meta.json'

import json
meta = json.loads(META_JSON.read_text(encoding='utf-8')) if META_JSON.exists() else {}
CX, CY = meta.get('cx', 6.45), meta.get('cy', 8.48)


def plan_to_blender(px, py, ph=0.0):
    """Plan (x right, y up, h height) -> Three.js W(x-cx, h, -(y-cy)) -> Blender glTF import (x-cx, y-cy, h)!"""
    return Vector((px - CX, py - CY, ph))


def clear_scene():
    # Keep default Blender GUI workspace/windows intact (so opening apartament.blend shows a proper 3D Viewport!), just remove default cube/camera/light
    bpy.ops.wm.read_factory_settings()
    for obj in list(bpy.data.objects):
        bpy.data.objects.remove(obj, do_unlink=True)
    for col in list(bpy.data.collections):
        bpy.data.collections.remove(col)
    for mat in list(bpy.data.materials):
        bpy.data.materials.remove(mat)


def configure_render_engines(scene):
    # 1. Configure Cycles for AMD Radeon RX 9070 XT (HIP / HIP-RT + OpenImageDenoise AI Denoiser)
    scene.render.engine = 'CYCLES'
    scene.cycles.device = 'GPU'
    scene.cycles.samples = 96
    scene.cycles.use_adaptive_sampling = True
    scene.cycles.adaptive_threshold = 0.015
    scene.cycles.use_denoising = True
    try:
        scene.cycles.denoiser = 'OPENIMAGEDENOISE'
        scene.cycles.denoising_input_passes = 'RGB_ALBEDO_NORMAL'
        scene.cycles.denoising_use_gpu = True
    except Exception:
        pass
    scene.cycles.preview_samples = 32
    scene.cycles.use_preview_denoising = True
    try:
        scene.cycles.preview_denoiser = 'OPENIMAGEDENOISE'
    except Exception:
        pass
    scene.cycles.max_bounces = 8
    scene.cycles.diffuse_bounces = 4
    scene.cycles.glossy_bounces = 4
    scene.cycles.transmission_bounces = 8
    scene.cycles.transparent_max_bounces = 8
    scene.cycles.sample_clamp_indirect = 10.0

    # Enable AMD HIP (+ HIP-RT hardware ray tracing on RDNA 4 RX 9070 XT!) and persist to Blender user preferences!
    try:
        cprefs = bpy.context.preferences.addons['cycles'].preferences
        for dev_type in ('HIP', 'OPTIX', 'CUDA', 'ONEAPI', 'METAL'):
            try:
                cprefs.compute_device_type = dev_type
                cprefs.get_devices()
                gpu_devs = [d for d in cprefs.devices if d.type == dev_type]
                if gpu_devs:
                    # Prefer discrete GPU (e.g. RX 9070 XT) and exclude integrated iGPU ('Radeon(TM) Graphics') which bottlenecks HIP tiles!
                    discrete = [d for d in gpu_devs if 'RX ' in d.name or 'PRO ' in d.name or 'RTX ' in d.name or 'GTX ' in d.name or 'Radeon(TM) Graphics' not in d.name]
                    chosen = discrete if discrete else gpu_devs
                    for d in cprefs.devices:
                        d.use = (d in chosen)
                    if hasattr(cprefs, 'use_hiprt'):
                        cprefs.use_hiprt = True
                    try:
                        bpy.ops.wm.save_userpref()
                    except Exception:
                        pass
                    print(f'[Blender] Enabled & saved Cycles GPU backend: {dev_type} ({[d.name for d in chosen]}), HIP-RT={getattr(cprefs, "use_hiprt", "n/a")}', flush=True)
                    break
            except Exception:
                continue
    except Exception as e:
        print(f'[Blender] Cycles GPU setup note: {e}', flush=True)

    # 2. Configure EEVEE Next (default interactive viewport engine: whisper-quiet 120+ FPS, zero heavy mirror probes!)
    for ee_name in ('BLENDER_EEVEE', 'BLENDER_EEVEE_NEXT'):
        try:
            scene.render.engine = ee_name
            break
        except Exception:
            continue
    try:
        if hasattr(scene, 'eevee'):
            ee = scene.eevee
            if hasattr(ee, 'use_raytracing'):
                ee.use_raytracing = False
            if hasattr(ee, 'taa_render_samples'):
                ee.taa_render_samples = 32
            if hasattr(ee, 'taa_samples'):
                ee.taa_samples = 16
            if hasattr(ee, 'use_shadows'):
                ee.use_shadows = True
    except Exception:
        pass

    # 3. Resolution & AgX Filmic Color Management
    scene.render.resolution_x = 1920
    scene.render.resolution_y = 1080
    scene.render.resolution_percentage = 100
    scene.render.image_settings.file_format = 'JPEG'
    scene.render.image_settings.quality = 94
    try:
        scene.view_settings.view_transform = 'AgX'
        for look in ('AgX - Base Contrast', 'None', 'AgX - Medium Low Contrast'):
            try:
                scene.view_settings.look = look
                break
            except Exception:
                continue
    except Exception:
        pass
    scene.view_settings.exposure = -0.65


def setup_nishita_sky(scene):
    world = bpy.data.worlds.new('ApartmentSky')
    scene.world = world
    if hasattr(world, 'use_nodes'):
        world.use_nodes = True
    nt = world.node_tree
    nt.nodes.clear()
    out = nt.nodes.new('ShaderNodeOutputWorld')
    bg = nt.nodes.new('ShaderNodeBackground')
    bg.inputs['Strength'].default_value = 0.42
    sky = nt.nodes.new('ShaderNodeTexSky')
    for st in ('MULTIPLE_SCATTERING', 'SINGLE_SCATTERING', 'NISHITA', 'HOSEK_WILKIE'):
        try:
            sky.sky_type = st
            break
        except Exception:
            continue
    for attr, val in [
        ('sun_disc', True),
        ('sun_size', math.radians(1.2)),
        ('sun_intensity', 1.0),
        ('sun_elevation', math.radians(24.0)),
        ('sun_rotation', math.radians(95.0)),
        ('altitude', 120.0),
        ('air_density', 1.2),
        ('dust_density', 1.4),
        ('ozone_density', 1.0),
    ]:
        if hasattr(sky, attr):
            try:
                setattr(sky, attr, val)
            except Exception:
                pass
    nt.links.new(sky.outputs['Color'], bg.inputs['Color'])
    nt.links.new(bg.outputs['Background'], out.inputs['Surface'])


def upgrade_materials():
    """Upgrade imported glTF materials to crisp native Cycles/EEVEE Principled BSDF, architectural glass, mirrors & glowing LEDs."""
    for mat in bpy.data.materials:
        if not mat.use_nodes or not mat.node_tree:
            continue
        nt = mat.node_tree
        bsdf = next((n for n in nt.nodes if n.type == 'BSDF_PRINCIPLED'), None)
        out = next((n for n in nt.nodes if n.type == 'OUTPUT_MATERIAL'), None)
        if not bsdf or not out:
            continue
        base_col = bsdf.inputs['Base Color'].default_value
        alpha = bsdf.inputs['Alpha'].default_value if 'Alpha' in bsdf.inputs else 1.0
        metal = bsdf.inputs['Metallic'].default_value
        rough = bsdf.inputs['Roughness'].default_value
        em_col = bsdf.inputs['Emission Color'].default_value if 'Emission Color' in bsdf.inputs else (0, 0, 0, 1)
        em_str = bsdf.inputs['Emission Strength'].default_value if 'Emission Strength' in bsdf.inputs else 0.0

        # 1. Architectural glass (transparent panes: termopan balconies, balcony doors, tub screen, shower door)
        # Mix Principled glossy glass with Transparent BSDF on shadow rays so Nishita sun streams straight inside!
        if alpha < 0.72 and not bsdf.inputs['Alpha'].is_linked:
            frosted = alpha > 0.42  # semi-frosted small bathroom shower glass
            nt.nodes.clear()
            out_n = nt.nodes.new('ShaderNodeOutputMaterial')
            lp = nt.nodes.new('ShaderNodeLightPath')
            transp = nt.nodes.new('ShaderNodeBsdfTransparent')
            transp.inputs['Color'].default_value = (0.97, 0.99, 1.0, 1.0)
            glass = nt.nodes.new('ShaderNodeBsdfPrincipled')
            glass.inputs['Base Color'].default_value = (0.94, 0.97, 0.99, 1.0)
            glass.inputs['Roughness'].default_value = 0.24 if frosted else 0.03
            glass.inputs['IOR'].default_value = 1.48
            if 'Transmission Weight' in glass.inputs:
                glass.inputs['Transmission Weight'].default_value = 0.88 if frosted else 0.95
            mix_vis = nt.nodes.new('ShaderNodeMixShader')
            mix_vis.inputs['Fac'].default_value = 0.65 if frosted else 0.35
            nt.links.new(transp.outputs['BSDF'], mix_vis.inputs[1])
            nt.links.new(glass.outputs['BSDF'], mix_vis.inputs[2])
            mix_sh = nt.nodes.new('ShaderNodeMixShader')
            nt.links.new(lp.outputs['Is Shadow Ray'], mix_sh.inputs['Fac'])
            nt.links.new(mix_vis.outputs['Shader'], mix_sh.inputs[1])
            nt.links.new(transp.outputs['BSDF'], mix_sh.inputs[2])
            nt.links.new(mix_sh.outputs['Shader'], out_n.inputs['Surface'])
            continue

        # 2. Pure crisp mirrors (wardrobe doors, hall capsule, bath6, bath7, Room 4 arched mirror)
        if metal >= 0.95 and rough <= 0.08:
            bsdf.inputs['Base Color'].default_value = (0.96, 0.96, 0.95, 1.0)
            bsdf.inputs['Metallic'].default_value = 1.0
            bsdf.inputs['Roughness'].default_value = 0.015
            continue

        # 3. True glowing LED strips, mirror halos, Edison bulbs & chandeliers
        # In glTF export, MeshBasicMaterial(toneMapped:false) arrives as Shadeless/Emission or high-color unlit shader
        em_node = next((n for n in nt.nodes if n.type == 'EMISSION'), None)
        if em_node:
            col = em_node.inputs['Color'].default_value
            lum = col[0] * 0.3 + col[1] * 0.59 + col[2] * 0.11
            if lum > 0.65:
                em_node.inputs['Strength'].default_value = 5.5
            continue
        if em_str > 0.1 and (em_col[0] + em_col[1] + em_col[2]) > 0.5:
            bsdf.inputs['Emission Strength'].default_value = max(em_str * 2.5, 4.5)
            continue

        # 4. Subtle realistic specular / clearcoat tuning on non-metallic glossy ceramics & wood
        if not bsdf.inputs['Roughness'].is_linked and rough < 0.28 and metal < 0.2:
            if 'Coat Weight' in bsdf.inputs:
                bsdf.inputs['Coat Weight'].default_value = 0.35
                bsdf.inputs['Coat Roughness'].default_value = 0.08


def add_cameras(scene):
    cam_col = bpy.data.collections.new('Cameras')
    scene.collection.children.link(cam_col)

    # Import shot list directly from render_photos.py if present so all 34 room angles match 1:1!
    shots = [
        ('01_living_golden_hour', (9.30, 12.25, 1.55), (6.10, 10.25, 1.05), 24),
        ('02_living_dining', (7.20, 10.35, 1.65), (9.80, 11.75, 0.85), 24),
        ('03_kitchen_L', (6.75, 7.05, 1.55), (4.55, 8.75, 1.20), 22),
        ('04_master_bedroom', (6.05, 13.55, 1.55), (6.95, 16.20, 1.25), 22),
        ('05_fiancee_office', (4.05, 2.65, 1.55), (6.85, 1.45, 1.15), 22),
        ('06_my_office', (4.10, 4.15, 1.55), (5.65, 6.20, 1.05), 22),
        ('07_large_bath', (9.78, 14.38, 1.50), (9.65, 16.25, 1.15), 20),
        ('08_small_bath', (7.72, 2.38, 1.48), (8.32, 1.15, 0.92), 20),
        ('09_entryway_mirror', (8.76, 5.56, 1.45), (7.35, 5.56, 1.32), 20),
    ]
    rp_path = Path(__file__).resolve().parent / 'render_photos.py'
    if rp_path.exists():
        import ast
        try:
            tree = ast.parse(rp_path.read_text(encoding='utf-8'))
            for node in tree.body:
                if isinstance(node, ast.Assign) and any(getattr(t, 'id', '') == 'SHOTS' for t in node.targets):
                    raw_shots = ast.literal_eval(node.value)
                    shots = []
                    for fn, grp, cap, cam, tgt, fov, opts in raw_shots:
                        lens = round(10.125 / math.tan(math.radians(fov) / 2), 1)
                        shots.append((fn.replace('.jpg', ''), cam, tgt, lens))
                    break
        except Exception:
            pass

    first_cam = None
    for name, cam_p, tgt_p, lens in shots:
        cdata = bpy.data.cameras.new(name)
        cdata.lens = lens
        cdata.clip_start = 0.05
        cdata.clip_end = 200.0
        cobj = bpy.data.objects.new(name, cdata)
        cam_col.objects.link(cobj)
        loc = plan_to_blender(*cam_p)
        tgt = plan_to_blender(*tgt_p)
        cobj.location = loc
        direction = tgt - loc
        cobj.rotation_euler = direction.to_track_quat('-Z', 'Y').to_euler()
        if first_cam is None:
            first_cam = cobj
    if first_cam:
        scene.camera = first_cam


def tune_imported_lights():
    """Normalize imported glTF point lights to physically plausible Wattage for Cycles & EEVEE (balanced, never blown out)."""
    for obj in bpy.data.objects:
        if obj.type == 'LIGHT':
            if obj.data.type == 'POINT':
                obj.data.energy = min(max(obj.data.energy * 0.25, 10.0), 38.0)
                obj.data.shadow_soft_size = 0.18
            elif obj.data.type == 'SUN':
                # Nishita Sky already provides the physical sun disc; remove duplicate glTF sun if any
                bpy.data.objects.remove(obj, do_unlink=True)


def main():
    clear_scene()
    scene = bpy.context.scene
    if not GLB.exists():
        raise FileNotFoundError(f'Missing {GLB}')
    bpy.ops.import_scene.gltf(filepath=str(GLB))
    upgrade_materials()
    tune_imported_lights()
    setup_nishita_sky(scene)
    configure_render_engines(scene)
    add_cameras(scene)
    # Pack all embedded textures into the .blend file so it opens self-contained anywhere
    try:
        bpy.ops.file.pack_all()
    except Exception:
        pass
    # Configure 3D Viewport: fast clean EEVEE Rendered walkthrough mode (no mirror probes -> buttery smooth 120+ FPS, no overlays!)
    for screen in bpy.data.screens:
        for area in screen.areas:
            if area.type == 'VIEW_3D':
                for space in area.spaces:
                    if space.type == 'VIEW_3D':
                        space.shading.type = 'RENDERED'
                        space.overlay.show_overlays = False
                        space.clip_start = 0.05
                        space.clip_end = 200.0
                        if space.region_3d:
                            space.region_3d.view_perspective = 'CAMERA'
    OUT_BLEND.parent.mkdir(parents=True, exist_ok=True)
    bpy.ops.wm.save_as_mainfile(filepath=str(OUT_BLEND))
    print(f'[Blender] Saved {OUT_BLEND} ({OUT_BLEND.stat().st_size / 1e6:.2f} MB), {len(bpy.data.objects)} objects, {len(bpy.data.cameras)} cameras', flush=True)


if __name__ == '__main__':
    main()
