# Three.js + Blender graphics upgrade

Updated: 2026-12-03 (KST). Stage 1: render quality and Blender asset pipeline.

## Implemented

- High quality DPR ceiling: desktop 2.0 (previously 1.55), narrow viewport 1.5 (previously 1.3). Medium/low adaptive policy retained.
- High quality directional shadow map: 4096 instead of 2048. This increases GPU memory and rendering cost; use Medium on constrained devices.
- Actual Blender-authored supplemental side hardware on UPS, switchgear, ATS and PDU at near/high LOD: folded corner rails, captive fasteners, service handles and ventilation louvers. This is an illustrative detail kit, not manufacturer CAD or a complete equipment replacement.
- Authored `.blend`, exported `.glb`, and reproducible `scripts/build-cabinet-detail.py`. Two meshes/materials, GLB 392,488 bytes. No external textures or Draco decoder required.
- Asynchronous GLTFLoader cache. A missing model retains procedural equipment. Asset identities, interactive fronts, labels, doors, positions, BOM and simulation remain owned by the existing host.
- Asset removal ignores late loads; attached geometry/materials have independent disposal ownership.

## Use

Open `LS_Datacenter_3D.html?engine=three`, then change the top quality control to High. Approach a supported cabinet to see the high LOD detail. Legacy remains the default engine.

## Verification

- 15 Node tests passed: render policy, occlusion, HUD placement, base material preservation, rack picking, equipment description and asynchronous Blender asset lifecycle.
- JavaScript syntax, whitespace and GLB header/mesh/material checks passed.
- Preview opens and the WebGL2-unavailable fallback works. The available browser lacks WebGL2, so rendered appearance, live GLB loading, GPU memory and frame rate are **not visually/performance validated**. No FPS target is claimed.

## Following stages

2. Review this stage on a WebGL2-capable device; tune environment lighting, reflections and contact shadows using before/after views.
3. Author equipment-specific GPU rack/server and optical patch/ODF models, preserving individual component IDs, moving parts and cable-only inspection.
4. Extend equipment-specific models to cooling plant and exterior facilities; assess full tour and mobile performance.

Stage 1 does not complete those later stages.
