# Apartament 3D — 84 m² Full Interior Redesign

An 84 m² 1985 apartment reconstructed millimeter-accurately from a cadastral floorplan (`plan.dxf`) and completely redesigned in a cohesive modern palette of **light matte cashmere (`#e4d3c6`)**, **smoked oak (`#756152`)**, **muted clay (`#947664`)**, and **matte black** hardware.

- **Live Portal (GitHub Pages):** https://pripoae.github.io/apartament-3d/
- **Photorealistic Photo Gallery (No GPU needed):** https://pripoae.github.io/apartament-3d/renders_photoreal/
- **Interactive 3D Walkthrough (Three.js):** https://pripoae.github.io/apartament-3d/3d/apartament3d.html

![Living Room — DSLR Photorealistic Render](renders_photoreal/01_living_sofa_tv.jpg)

---

## Room-by-Room Highlights

| Living Room — Sofa, TV Wall & Balcony | Living Room — Dining Corner & Credenza |
| :---: | :---: |
| ![Living Room Main](renders_photoreal/01_living_sofa_tv.jpg) | ![Living Room Dining](renders_photoreal/02_living_dining_corner.jpg) |

| Custom L-Shaped Kitchen & Enclosed Boiler | Kitchen South Wall — Fold-Down Table & Radiator |
| :---: | :---: |
| ![Kitchen Overview](renders_photoreal/04_kitchen_L_overview.jpg) | ![Kitchen Fold-Down Table](renders_photoreal/06_kitchen_fold_table.jpg) |

| Master Bedroom — Bed Wall & Mirrored Wardrobe | Master Bedroom — Raised TV & 4-Drawer Dresser |
| :---: | :---: |
| ![Master Bedroom Bed](renders_photoreal/07_master_bed_wardrobe.jpg) | ![Master Bedroom TV Console](renders_photoreal/08_master_tv_dresser.jpg) |

| My Office — Desk, Airsoft Rack & 42U Rack | Fiancée's Office — Laptop Setup & Vinsetto |
| :---: | :---: |
| ![My Office Battlestation](renders_photoreal/09_my_office_battlestation.jpg) | ![Fiancée's Office](renders_photoreal/11_fiancee_office_desk.jpg) |

| Large Spa Bathroom | Small Bathroom — Pivoting Shower & Inside Sliding Door |
| :---: | :---: |
| ![Large Bathroom](renders_photoreal/14_large_bath_full.jpg) | ![Small Bathroom](renders_photoreal/16_small_bath_full.jpg) |

| Hallway Cubby — Cat Litter, Shoebox & Chemical Cabinet | Walk-In Pantry & Cordless Vacuum Dock |
| :---: | :---: |
| ![Hallway Cubby Tower](renders_photoreal/18_hallway_cubby_cat_litter.jpg) | ![Walk-In Pantry](renders_photoreal/20_walkin_pantry_vacuum.jpg) |

| Integrated LG WashTower (60×66×165.5 cm) | Modern Small Living Balcony (Enclosed Termopan) |
| :---: | :---: |
| ![LG WashTower](renders_photoreal/19_hallway_laundry_washtower.jpg) | ![Small Living Balcony](renders_photoreal/21_balcony_living_modern.jpg) |

### Key Architectural & Custom Features
- **Living Room (Room 1):** Open doorway portal (no door leaf), floating matte-cashmere TV console with vertical smoked-oak acoustic slats and 77" OLED TV, IKEA BÅRSLÖV L-sectional, animated drop-leaf foldable dining table (`144 × 90 cm` unfolded / `34 cm` folded) with 4 tuck-in chairs, split AC unit, and warm 4-ring LED chandelier.
- **Custom Kitchen (Room 5):** Top-hung hallway sliding door, custom-scribed Shaker cabinetry & veined marble countertop notched flush around both structural window-wall pillars, full countertop-to-ceiling NW corner boiler enclosure hiding all piping, wall-mounted marble fold-down breakfast table (`120 × 60 cm`) with 2 folding chairs on the south wall, and relocated vertical designer radiator.
- **Master Bedroom (Room 2):** Olive-sage & smoked-oak backlit headboard wall, single left nightstand (wardrobe side kept clear), floor-to-ceiling 3-door mirrored sliding wardrobe, raised 55" OLED TV, and enlarged `165 × 44 × 72 cm` 4-drawer + open-cubby storage dresser.
- **Offices (Rooms 3 & 4):** Both equipped with matte-black **JYSK STAUNING `160 × 80 cm`** desks and wall-mounted split AC units. Room 3 features a 34" Odyssey ultrawide, full-tower RGB PC, backlit tactical pegboard airsoft replica rack above the monitor, 42U glass-front server rack, and charcoal/oak LED storage wall. Room 4 features a sleek open aluminum laptop setup on a stand, black rolling **Vinsetto `924-056V80BK`** cabinet, backlit full-height arched mirror with slim floating console, and deep-blue tufted sofa with twin brass sconces.
- **Bathrooms (Rooms 6 & 7):** Large spa bathroom with black-marble accent vanity, soaking tub, backlit capsule mirror, and LED towel niche. Small bathroom with top-hung sliding door tucked **inside** the 11.5 cm north recess, classic floor-standing cistern toilet, relocated black towel radiator, and an animated pivoting glass shower door on the south pillar.
- **Hallway, Walk-In Pantry & Cat Stations (Rooms 8, 9, 11, 12):** Dark-walnut slats & backlit capsule entryway mirror, real single-piece **LG WashTower (`WT1210BBF`)** fitting cleanly inside the structural laundry niche, full-height built-in hallway cubby tower (backlit automatic cat litter alcove → 3-tier fluted shoebox/*pantofar* → closed upper cabinet with lock for cleaning supplies), separate cat smart feeder & water fountain beside the kitchen, and stocked walk-in pantry (`Room 8`) with wall-mounted cordless stick vacuum dock and broom rack.
- **Enclosed Termopan Balconies (Rooms 13 & 14):** Both balconies enclosed with single-row white PVC termopan windows below a solid concrete top lintel beam—cozy pallet L-lounge on the long office balcony and a modern cashmere-and-smoked-oak lounge on the curved living balcony.
- **Electrical & Heating Plan:** 34 curated accessible electrical outlets across all rooms plus central hydronic heating with toggleable concealed floor piping (`🔥 Țevi încălzire`).

---

## Interactive Web Viewer & Native Blender 5.3 Pipeline

### Browser Viewer (`3d/apartament3d.html`)
- **Controls:** Drag to orbit · Right-drag to pan · Scroll to zoom · **Walk (WASD)** for first-person walkthrough · **`E`** opens/closes doors · **`Shift`** hover/click shows furniture specs.
- **Interactive Toggles:** Time-of-Day Sun Slider (`07:00–22:00`), `🍽️ Extinde/Pliază masa` (Living dining table), `🪑 Pliază/Extinde masa buc.` (Kitchen fold-down table), `🚿 Duș baie mică` (Small bathroom pivoting shower), `🔥 Țevi încălzire` (Concealed heating pipe X-ray).
- **On-Demand PBR Rendering:** Uses `AgXToneMapping`, `4× MSAA`, N8AO, procedural PBR bump/roughness maps, real planar `Reflector` mirrors, and 0%-GPU idle rendering.

### Native Blender 5.3 Scene (`blender/apartament.blend`)
Built automatically from the Three.js scene via `3d/build_blender.py` + `3d/blender_setup.py`:
- Configured for **AMD HIP / HIP-RT** GPU rendering (`Cycles` + `OpenImageDenoise`) and smooth real-time **EEVEE** walkthroughs (`Shift + ~` for WASD walk mode).
- Includes 35 pre-placed room cameras, `MULTIPLE_SCATTERING` physical sky, AgX color management, and packed PBR textures.

### Rebuild Commands
```powershell
# Rebuild furniture modules & single-file 3D HTML viewer
apartament-3d\.venv\Scripts\python.exe -X utf8 apartament-3d\3d\gen3d.py apartament-3d\plan.dxf apartament-3d\3d\apartament3d.html

# Re-export GLB and regenerate native Blender 5.3 scene
apartament-3d\.venv\Scripts\python.exe -X utf8 apartament-3d\3d\build_blender.py
```

---

## Credits & Origin
Vector floorplan reconstruction pipeline (`plan.svg`, `plan.dxf`, `plan.dwg`, `docs/`) forked and adapted from [victorrentea/apartament-3d](https://github.com/victorrentea/apartament-3d). All room interiors, custom cabinetry, lighting, rendering pipeline, and photorealistic galleries customized for this apartment.
