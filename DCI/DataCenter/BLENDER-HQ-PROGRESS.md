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

## Zone-by-zone upgrade: Utility Yard (2026-12-03 KST)

Implemented on the existing review branch; not merged into production.

| Equipment | Authored Blender geometry | Existing behavior retained |
| --- | --- | --- |
| Transformer A/B | Rounded oil vessel, folded radiator fins, ceramic insulator sheds, brass terminals | Asset IDs, dimensions, position, nameplates, simulation |
| Switchgear | Rounded metalclad shell, hinges, lower ventilation louvers | Five feeder faces, metering, LEDs, labels |
| Generator | Rounded acoustic enclosure, angled louvers, panel seams, service latch, isolation pads | Radiator tower, exhaust, labels, state |
| ATS | Rounded cabinet, hinges, side ventilation | Source faces, transfer handle, controller and LEDs |
| Fuel tank | Rolled vessel, weld beads, manway bolts, platform handrail | Platform, stack, animated plume and label |

Assets: `assets/blender/utility/` contains five compressed Blender sources, five uncompressed GLBs and a size manifest. The two transformers share one cached source. `scripts/build-utility-yard.py` recreates all five. Geometry uses normalized x/height/depth coordinates; the host applies equipment dimensions. Only high LOD is replaced. Medium and far LOD remain procedural.

`model-review.png` is a Blender Workbench **replacement-geometry-only** review image. It excludes existing labels, controls, exhaust assemblies and the actual Three.js scene; it is not a screenshot of the finished browser tour.

Validation: 17 lifecycle/render-policy/picking/material tests and 5 actual GLB geometry tests passed (22 total). All five GLBs have finite bounded positions and at most five meshes each. Blender rendered the replacement geometry for inspection. Browser appearance, actual WebGL2 model loading and FPS remain unverified in this environment; no full-zone photorealism or FPS claim is made.

Next zone: Cooling Plant (cooling towers, chiller, water storage, pumps/HX and CDU). Following order: Gray Zone → Data Hall → Network/MMR → NOC/Safety → Campus exterior. Utility Yard still needs final browser visual/performance review before release.

## Zone-by-zone upgrade: Cooling Plant (2026-12-03 KST)

| Equipment | Blender replacement and supplemental detail | Preserved host elements |
| --- | --- | --- |
| Cooling towers A/B | Rounded fill enclosure, folded louvers, open concentric fan guard, corner columns | Basin, fan blades/housing, drift eliminators, inlet/outlet |
| Chiller | Rounded chassis, fine condenser fins, compressor cases/seams, flanges, isolation mounts | Opaque coil backing, rear HMI/7.2°C panel, pipes and top fan symbols |
| Water tank | Rolled insulated shell, circular cladding straps, inspection cover/bolts, vertical seams | Foundation, dome, ladder, level gauge, status panel and supply/return pipes |
| Pump/HX | Rounded exchanger frame, fine plate edges, pump volutes, motor cooling ribs, flange rings | Existing motor blocks and layout |
| CDU | Rounded cabinet, side louvers, hinges, pipe couplings and service handles | Service door, controls, labels, manifold and indicators |

Five GLBs, compressed `.blend` sources, a file-size manifest and reproducible `scripts/build-cooling-plant.py` are included. Cooling replacements apply only to `zone === 'cooling'`; Gray Zone CDU remains unchanged. New assets attach after successful load, then hide the replaced static meshes. Failed loads preserve the complete original equipment. Near/high LOD only; original medium/far LOD retained.

Validation: all 29 relevant Node tests passed (lifecycle, zone scoping, failure fallback, picking, render policy, materials, and all 10 actual Utility/Cooling GLBs). JavaScript syntax and diff whitespace checks passed. Blender Workbench review image shows only replacement geometry, without retained host assemblies/labels; it is not a browser screenshot. Actual WebGL2 appearance and FPS remain unverified.

Release: publish Utility Yard and Cooling Plant together to the default GitHub branch as requested. Keep the existing default engine; use `LS_Datacenter_3D.html?engine=three`, select Cooling Plant, approach equipment or select it, and set quality High. Next zone: Gray Zone.

## Zone-by-zone upgrade: Gray Zone (2026-12-03 KST)

| Equipment | Blender geometry | Existing host elements retained |
| --- | --- | --- |
| UPS A/B | Rounded white chassis, circular intake guards, side louvers, service latches | Schneider-style nameplate, green control spine, HMI, power modules, fan details, bypass column |
| Battery bank | Rounded enclosure, module handles/captive screws, side ventilation | Samsung SDI-style nameplates, module fronts/terminals, DC busbars, LEDs and cable exits |
| PDU | Rounded cabinet, feeder hinges, lower louvers, side seams | Feeder doors, breakers/handles, LEDs and load meter |
| Gray CDU | Rounded cabinet, intake vents, hinges, union collars and handles | Door, display, supply/return manifolds, labels and indicators |
| Busway | Rounded aluminium enclosure, joint edges/bolts and extrusion ribs | Top/bottom flanges, phase windows, tap-off breaker/feeder, hangers and nameplate |

Five models cover six assets (UPS A/B share one cached GLB). Gray CDU is built for the host's 5 × 4 × 4 m width/depth/height; Cooling Plant CDU continues using its separate 5 × 4 × 3 m model. The two zones do not cross-load models. Static shell replacement is restricted to Gray Zone high LOD and waits for successful GLB load; original medium/far LOD and failure fallback remain.

Sources and GLBs: `assets/blender/gray/`; regenerate with `blender -b --threads 2 --python scripts/build-gray-zone.py`. Review image shows Blender replacement geometry only, without original labels and control assemblies, not the final browser view. These are educational models, not manufacturer CAD.

Validation: 35 relevant tests passed, including all 15 Utility/Cooling/Gray GLBs, zone routing, retained controls, lifecycle/failure behavior, picking, render policy and material checks. JS syntax and whitespace checks passed. Actual browser WebGL2 appearance and FPS remain unverified; existing browser CI has an OS/Playwright installation incompatibility noted in the previous release.

Publish this zone immediately to `main` and verify the live release marker. View with `LS_Datacenter_3D.html?engine=three&v=20261203-gray-hq4`, choose Gray Zone and High quality, then approach equipment to activate high LOD. Next zone: Data Hall.

## User review fixes: cooling labels and plug-in busduct (2026-12-03 KST)

- The first supplied image shows the chilled-water tank. Its product decal ignored a supplied rotation argument, and the medium LOD omitted tank details. Add explicit decal rotation and independent front/back outward-facing tank nameplates/readouts, using single-sided text to prevent mirrored backs. Preserve full water-tank geometry/nameplates at medium LOD, covering the second image's more distant view.
- Retain the chiller's rear HMI and add a front temperature readout so either approach shows the existing 7.2°C example. No thermal calculation changes.
- Rebuild busway as a long horizontal rail along the existing equipment width, with a narrow, vertically proportioned aluminium enclosure, top/bottom flanges, five illustrative insulated copper layers, an end cutaway, bolted joints, plug-in contacts, tap-off enclosure and hangers. This replaces the earlier tray-like silhouette. The cutaway is an educational inspection representation, not an exposed live installation.
- Add large teal-bordered `부스덕트 · BUSDUCT / PLUG-IN BUSWAY` panels on both viewing sides, matching the supplied readout style. The selected asset's ID, position, bounds, simulation and BOM remain unchanged. Both near and medium LOD have the new procedural assembly; Blender supplies the matching high-LOD rear extrusion/ribs.
- Update Gray Zone Blender generator, busway-only generator, GLB/source and review image. `model-review.png` remains replacement-geometry-only; retained procedural assemblies are not shown there.
- References: user-supplied fourth image and https://www.youtube.com/watch?v=7nvyda7sYSQ . Direct video playback was unavailable. LS Cable official Data-way video index was opened at https://news.lscns.com/?p=3181 . Geometry is illustrative, not manufacturer CAD or a claim of a particular current/voltage rating.
- Validation: 38 related Node tests passed, including actual factory-generated high/medium LOD face normals, independent front/rear labels, rail proportions, copper layers, tap-off and all 15 GLBs. JavaScript syntax and diff checks passed. Live browser appearance/FPS is not verified in this environment.
- Release marker: `20261203-busway-label-v5`. Publish immediately to main and verify live HTML and model manifest.

## Zone-by-zone upgrade: Data Hall (2026-12-04 KST)

- Three Blender model families: fixed rack frames, CRAH chassis and tray mounting brackets. GPU, network, storage, compute, ODF/MMR and client racks in Hall share the normalized fixed-frame model. Rounded uprights/side panels/top/base, lower vents and leveling feet replace fixed geometry only. Doors, server sleds, drives, ToR, optical panels, cassettes, cable paths and their IDs remain host-owned.
- Attach new rack meshes inside the existing `frame` part group, with its existing part ID and descriptor. This preserves selection/highlight ownership and parent visibility. Deferred frame attachment waits until cable-only inspection ends; original visibility is restored before replacing the frame. No additional render loop is created.
- Hall fiber/UTP/power tray assets now have a dedicated `cable-tray` classification instead of using the busway-shaped fallback. Open rails/rungs, hangers, colored illustrative cable runs and outward-facing bilingual product plaques are shown in near/medium LOD. Gray Zone busway is unaffected. Cable counts are illustrative, not a revised BOM/capacity calculation. Existing architectural suspended trays remain separate.
- CRAH gets a rounded enclosure, ventilation detail, hinges/handles and two outward-facing product plaques. Original intake/supply parts remain.
- Sources/GLBs and manifest: `assets/blender/hall/`; regenerate with `scripts/build-data-hall.py`. The three models are illustrative assets, not manufacturer CAD. This stage does not redesign internal GPU boards or optical connectors.

Validation: 57 focused tests plus 2 rack X-ray tests passed (59 total). These cover 18 GLBs, rack frame selection IDs/unchanged moving groups, late-load cable-only isolation, tray classification, prior cooling labels/busway, materials, camera fitting, lifecycle and failure fallback. JS syntax and whitespace checks passed.

Expanded baseline check: `rack-fill.test.mjs` still has four expectation mismatches (network sled count/labels, storage drive count and an expectation of transparent closed doors). Both that test and its only production implementation, `rack-components.mjs`, are byte-for-byte unchanged by this stage, confirming these failures predate this change. Do not report the full repository suite as passing. Actual browser WebGL2 appearance/FPS remain unverified; prior browser CI installation limitations are unchanged.

Release marker `20261204-hall-hq6`; publish immediately to main and verify live HTML/model manifest. Open `LS_Datacenter_3D.html?engine=three&v=20261204-hall-hq6`, choose Data Hall, set High quality and approach/select equipment. Next zone: Network/MMR.

## Zone-by-zone upgrade: Network / MMR (2026-12-04 KST)

- Three new Blender model families in `assets/blender/network/`: normalized fixed rack frame (Core/Spine/Leaf/ODF/cross-connect), rounded carrier/MMR network cabinet, and rounded optical-entry backboard with duct supports. Script: `scripts/build-network-mmr.py`. All 10 original network-zone equipment assets are covered through their existing mechanical/nonmechanical scene branches.
- Frames attach inside the existing selectable `frame` group with the original part ID and keep cable-only deferred-load behavior from Data Hall. Doors, trays, ports, patch cords, optical cassettes, asset positions and simulation/BOM remain unchanged. New models replace only named static shells after successful loading; procedural fallback stays available.
- Add bilingual, outward-facing front/back equipment plaques to nonmechanical network-zone entry/handoff cabinets, retaining them at medium LOD. Correct the existing negative-Z network equipment decal orientation.
- Add independent front/back teal-bordered MMR bay nameplates: 통신사업자 인입, 회선 접속·분계, 광분배·크로스커넥트, 코어 라우터, with existing English bay titles. Each sign retains the exact bay selection tag. Original room partitions, doorway hinges, 128 modeled patch ports and four explanatory optical segments are untouched. New sign textures/materials/geometries are released on rebuild/disposal.

Validation: 71 focused Node tests passed. Includes three actual network GLBs (21 across all zones), Core/Spine/Leaf/ODF/MMR-frame part/motion retention, outward sign normals and bay tags, resource disposal on rebuild, cabinet port retention, existing MMR door/route tests and previous-zone geometry/picking/material/camera tests. JS syntax and whitespace checks passed.

Limitations: this stage does not redesign internal switch ASICs, transceivers, fiber polarity or optical loss. Geometry is educational rather than manufacturer CAD. Actual browser WebGL2 appearance/FPS remain unverified. The four pre-existing `rack-fill.test.mjs` expectation mismatches documented in Data Hall remain outside this focused pass; the complete repository suite is not claimed to pass.

Release marker: `20261204-network-hq7`. Publish immediately to main and verify live HTML and model manifest. Open `LS_Datacenter_3D.html?engine=three&v=20261204-network-hq7`, select Network/MMR, set High quality and approach equipment. Next zone: NOC / Safety.

## Zone-by-zone upgrade: NOC / Safety (2026-12-04 KST)

| Asset | Blender static replacement/detail | Retained host assemblies |
| --- | --- | --- |
| NOC | Rounded wood-finish console, front panel, pedestals, monitor supports | Operators, seats, CCTV/BMS wall canvases, desktop monitors |
| Security | Rounded reception surface/front, support blocks | Operator, chair, incident monitor, phone, forms and event lamp |
| Operations desk | Rounded worktop/front, legs and adjustable feet | Existing monitor/display assemblies |
| Maintenance | Rounded bench/front, legs, tool drawer/handle | Spare cartons, shelf, technician and carrying-box animation |
| Fire suppression | Smooth vessel bodies, rounded shoulders, necks, restraints and retaining feet | Existing four valves and manifold/header |

Five `.blend` sources and GLBs, plus manifest, are in `assets/blender/ops/`; regenerate using `scripts/build-noc-safety.py`. Scope is restricted to asset IDs in `zone === 'ops'`. Only named static meshes are hidden after successful loading; procedural fallback remains. Main/medium LOD retain the five equipment identities, original operator assemblies and bilingual outward-facing product plaques. Other zones' medium-LOD control desks are unchanged.

Place stationary maintenance cartons at y=0.73 above the y=0.72 bench surface instead of leaving them suspended. Move NOC desktop screen faces slightly ahead of their monitor backing. Add explicit texture disposal ownership to the original NOC wall canvases. No changes to worker paths, simulation timing, fire logic, capacities or BOM. Vessel dimensions are illustrative, not a pressure rating or a fire-system engineering design. Existing CCTV/BMS images are educational graphics, not a live feed.

Validation: 83 focused Node tests passed. Includes all 26 zone GLBs, OPS product sign normals/near-medium identity, unchanged input assets, operators/valves/monitor retention, maintenance carton elevation/animation metadata, NOC screen depth/texture ownership and preceding zone lifecycle/picking/camera/route/material regressions. JS syntax and whitespace checks passed. Actual browser WebGL2 appearance/FPS remain unverified. The four pre-existing rack-fill expectations documented in Data Hall remain outside this pass; a full-repository green suite is not claimed.

Release marker: `20261204-ops-hq8`. Publish immediately to main and verify live HTML and model manifest. Open `LS_Datacenter_3D.html?engine=three&v=20261204-ops-hq8`, select NOC/Safety, set High quality and approach equipment. Next and final planned zone: Campus exterior.

## Company server room: airflow representation and graphics (2026-12-04 KST)

Interpretation: a small server room is not defined by the absence of hot/cold airflow regions. Dedicated aisle layout and physical containment are separate choices. Small rooms can use room-, rack- or row-based cooling depending on layout and heat load. This preset illustrates room cooling without dedicated aisle zoning/containment; rack front intake/rear exhaust and exhaust-recirculation management remain relevant. It is not a statement that small rooms cannot use hot/cold aisles.

References reviewed:
- Vertiv, IT cooling for network closets/server rooms/edge sites: https://www.vertiv.com/en-us/solutions/server-room-and-it-cooling/ (room, wall/ceiling and row-based choices).
- Schneider Electric WP288, Practical Guide to Preparing Edge Sites and Installing Micro Data Centers: https://www.se.com/us/en/download/document/SPD_WP288_EN/ .
- Vertiv CRV single-row server-room guidance also mentions cold-aisle width, confirming that small/single-row installations may use aisle concepts: https://www.vertiv.com/4ad7d8/globalassets/products/thermal-management/in-row-cooling/vertiv-liebert-crv-row-based-cooling-unit/liebert-crv-ts-en-emea-273529.pdf .

Changes:
- Suppress Data Hall blue/red aisle paths and HOT/COLD floor stencils in `server-room` mode. Keep them in AI Data Center and On-Premises Hall. Use neutral service-access strips, a room-cooling airflow guide and surface joints that do not imply underfloor air supply. Use the existing seven-unit room-height contract for company-room architecture instead of the large Hall height.
- Guard additional Three.js and legacy visitor-tour aisle overlays against server-room mode. The existing campus visitor tour explicitly switches to AI Data Center; its aisle teaching remains intact.
- Clarify the company profile note: no dedicated aisle zoning/containment in this example, with front intake/rear exhaust and recirculation management. High-density/special layouts may use aisle separation or rack/row cooling.
- Four compact company-specific Blender families (`assets/blender/server-room/`): fixed frame, UPS, PDU and precision-cooling shell. Apply only to `company-*` assets in Hall. Keep original positions, capacities, rack parts, door/sled/cassette motions and simulation/BOM. Add company UPS/PDU/cooling plaques and omit the Data Hall CRAH nameplate from the company cooling unit. Rebuild with `scripts/build-server-room.py`.
- Track ownership of room/aisle canvas textures so repeated mode switches can dispose them in architectural teardown.

Validation: 96 focused tests passed, including server-room architecture with no aisle lanes, unchanged AI/onprem lanes, mode-specific asset routing, outward company equipment plaques, four actual GLBs, existing room-bounds checks, campus-route suppression, and previous-zone regressions. JS syntax and whitespace checks passed. Browser WebGL2 appearance/FPS remain unverified. Four pre-existing rack-fill expectation mismatches remain documented and outside this pass; the full repository suite is not claimed green.

Release marker `20261204-server-room-hq9`; publish immediately to main and verify live HTML and model manifest. Open Three.js and choose 운영 형태 → 회사 서버실, then High quality. Campus exterior remains the next planned zone.


## Campus exterior and rack consistency — 2026-12-04

Release: `20261204-campus-hq10`.

Resolved all four previously documented rack-fill failures. Restored front/rear perforated doors per README: approximately 82% illustrative open area, alpha-tested mesh, retained hinges and handles, no internal raycast interception. Aligned obsolete network count/label assertions with the documented single physical Spine plus expansion (two optical transceivers); retained logical Spine A/B topology. Storage assertions now verify seven shelves with eight independently selectable drives each (56 total). No equipment quantities or topology changed to satisfy tests.

Campus: seven reproducible Blender models cover eight existing assets: visitor center, security gate/metal detector, baggage scanner, reception, identity/locker kiosk, mantrap frame and parking curbs/restraints. Rounded manufactured edges and material batches replace static shells only after successful loading, at both near and medium LOD. Existing doors, authentication readers/LEDs, conveyor/curtains, glass, displays and vehicles remain. Outward-facing teal product plaques identify each asset; corrected the visitor-center facade text direction. Layout, routes, counts and calculations remain unchanged.

Validation: 120 of 123 selected Node checks passed, including all 12 rack-fill checks, a real Three.js canvas/material door check, all seven GLB geometry checks, campus sign normals/LOD identity and retained mantrap leaves, previous-zone regressions. The three failures are pre-existing loading-bay/camera test issues, reproduced unchanged in a clean worktree at base ec799164; they are separate from the four resolved rack failures. Thus a full green repository suite is not claimed. JS syntax/diff checks passed. Browser WebGL2 appearance and FPS remain unverified.


## Visitor navigation, Network labels and entrance context — 2026-12-04

Release: `20261204-tour-fix11`.

- Network/MMR racks retain a single front identity plaque instead of repeating it on the upper shell and door. Network asset names also cover MMR, carrier handoff and ODF; plaques are outward-facing single-sided surfaces, avoiding reversed text through their backs. Distinct bay/part labels remain.
- Cooling Plant and Network/MMR checklist targets start in free orbit observation at a viewport-fitted distance. Walking spawns could fall outside the zone bounds and be reset on every lateral move. The observation camera uses shared drag pan, zoom and WASD/arrows with Q/E height, without room-boundary/collision rollback. No per-frame recenter was added. Other walking stages preserve their limits.
- White Zone entry (stage 5, index 4) retains all campus building zones and equipment context around the mantrap, including the Hall entrance. Other stages retain their existing visibility policy. Gate animation and entry alignment remain unchanged.

Validation: 121 focused Node tests passed. Ten new regression cases execute the actual visitor positioning/movement wrappers at 390/1200 pixel widths, check left/right drag and keyboard displacement without recenter/collision, retain stage-5 Hall/Gray building meshes, and assert one named front plaque per Network rack. Previous zone, GLB, rack motion and gate policy tests passed. Inline JS parsing, module syntax and diff whitespace passed. No full-suite or browser/FPS success is claimed: three previously documented unrelated baseline failures remain excluded, and the local Chromium launcher could not start because its `/usr/lib/chromium/chromium` executable is absent.


## Visitor stages 6/8: single-rack entry and responsive controls — 2026-12-04

Release: `20261204-rack-visit12`.

- Stage 6/8 scene clicks on mechanical racks enter the existing rack-only view, open the door and pause automatic visitor progression. MMR/Carrier handoff now use the existing inspectable network rack component model; original asset IDs, layout and quantities remain. MMR bay/cage scene selections delegate to their associated real rack. Colocation cage itself remains a room/enclosure, not an invented rack.
- Return/Escape from a stage-8 rack restores the same checklist location and stage, instead of sending it to the Hall/first task. The sidebar internal-view button also supports the selected stage-8 rack.
- Root cause of blocked controls: visitor capture guard allowed obsolete `#ls3dRackControls` while the active panel is `#ls3dRackMotionControls`. Both direct and sidebar-dispatched synthetic button clicks are now allowed, while unrelated visitor navigation remains guarded. Retained legacy/fallback rack controls are also allowed.
- Network pinned controls now include switch/connection-module pull/reinstall, next module and optical cassette. MMR/ODF/Carrier are identified as network module racks, rather than compute servers. Simulation pause remains unchanged; manual mechanical interpolation continues on the existing frame loop.

Validation: all 130 focused Node tests passed. Nine added cases execute the actual capture guard, action listener and sidebar runRackAction dispatch; they verify GPU/MMR/Carrier/ODF/Colocation module extraction/reinstallation with paused simulation, a single moving module, door/cassette response and stage-preserving rack entry/exit. Existing navigation, geometry, rack and prior-zone regressions passed. Updated the old network pin expectation to require both switch slide and cassette controls. Inline script parse/module syntax/diff checks passed. Full repository suite and actual browser WebGL/FPS remain unverified; prior unrelated baseline failures are outside this focused suite.


## Hot/cold aisle ceiling overview — 2026-12-04

Release: `20261204-aisle-top13`.

The two existing Hot/Cold Aisle checklist entries (currently server-hall stage 6) now open the same ceiling overview of both lanes and three rack rows. Other scene geometry, buildings, routes and people are hidden while this educational view is active; normal visibility resumes on leaving the aisle entries. The isolated rack views and stage-8 controls remain unchanged.

The overview derives its 15 simplified rack footprints and aisle gaps from existing GPU/storage asset coordinates: row centers -2/7/16, cold lane 2.5 and hot lane 11.5 in world Z. No asset positions, quantities or BOM calculations change. Blue/red fronts and exhaust edges illustrate opposed fronts around the cold aisle and opposed exhausts around the hot aisle; the UI labels this as a concept layout, not a CFD/thermal result. Floor labels identify cold supply/front-to-front and hot return/rear-to-rear. The legacy renderer receives the same footprint-only diagram.

Validation: all 135 focused Node tests passed. Five new checks cover actual rack/aisle gaps, no footprint overlap, phone/desktop ceiling-camera fitting, top-facing lane text, label disposal/rebuild, and execution of both real checklist positioning branches. Previous rack buttons, visitor navigation and zone regressions passed. Inline scripts/module syntax and whitespace passed. Actual browser graphics/FPS remain unverified; the focused suite does not claim full repository CI success.
