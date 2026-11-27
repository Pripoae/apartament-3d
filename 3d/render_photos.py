#!/usr/bin/env python3
"""Render high-resolution (1920x1080) Ultra-quality architectural photos from every room and angle
(including Living Room folding table FOLDED/UNFOLDED and Small Bathroom shower HIDDEN/OPEN)
into apartament-3d/renders/ plus an interactive index.html album for easy sharing."""
import html as html_lib
import json
from pathlib import Path
from playwright.sync_api import sync_playwright

ROOT = Path(__file__).resolve().parent.parent
OUT = ROOT / 'renders'
URL = 'http://localhost:8000/3d/apartament3d.html'

# Each shot: (filename, group_label, caption, cam_xyz, tgt_xyz, fov, opts)
SHOTS = [
    # ---- 1. LIVING ROOM ----
    ('01_living_sofa_tv_day.jpg', 'Living Room', 'Living Room — Main Sofa, Floating TV Console & Vertical Slats (Daylight)',
     (9.60, 12.40, 1.55), (6.45, 10.10, 1.05), 66, {'hour': 15.0, 'table': False}),
    ('02_living_golden_hour.jpg', 'Living Room', 'Living Room — Golden Hour Sunset through Enclosed Termopan Balcony',
     (9.30, 12.25, 1.55), (6.10, 10.25, 1.05), 66, {'hour': 18.0, 'table': False}),
    ('03_living_table_FOLDED.jpg', 'Living Room', 'Living Room — East Dining Corner with Foldable Table FOLDED',
     (7.20, 10.35, 1.65), (10.20, 11.75, 0.85), 66, {'hour': 15.0, 'table': False}),
    ('04_living_table_UNFOLDED.jpg', 'Living Room', 'Living Room — East Dining Corner with Foldable Table UNFOLDED (4 Chairs)',
     (7.20, 10.35, 1.65), (9.65, 11.75, 0.80), 66, {'hour': 15.0, 'table': True}),
    ('05_living_wide_from_balcony.jpg', 'Living Room', 'Living Room — Wide View from Balcony Side (Table Unfolded)',
     (5.65, 10.30, 1.55), (9.30, 11.65, 0.95), 68, {'hour': 15.0, 'table': True}),
    ('06_living_night_cozy.jpg', 'Living Room', 'Living Room — Cozy Night Lighting & 4-Ring LED Chandelier',
     (9.60, 12.40, 1.55), (6.45, 10.10, 1.15), 66, {'hour': 21.5, 'table': False}),

    # ---- 2. KITCHEN ----
    ('07_kitchen_L_overview.jpg', 'Kitchen', 'Kitchen — Full L-Shaped Integrated Shaker Kitchen',
     (6.75, 7.05, 1.55), (4.55, 8.75, 1.20), 68, {'hour': 15.0}),
    ('08_kitchen_sink_and_boiler.jpg', 'Kitchen', 'Kitchen — Under-Window Sink, Espresso Bar & Integrated Boiler Corner',
     (6.35, 7.65, 1.50), (4.15, 8.20, 1.25), 68, {'hour': 15.0}),
    ('09_kitchen_sliding_door.jpg', 'Kitchen', 'Kitchen — Hallway-Mounted Cashmere Sliding Door on Black Track',
     (8.55, 7.00, 1.60), (7.25, 8.35, 1.35), 66, {'hour': 15.0}),

    # ---- 3. MASTER BEDROOM ----
    ('10_master_bedroom_bed_wall.jpg', 'Master Bedroom', 'Master Bedroom — Feature Headboard Wall, Puff 400 Chandelier & Mirrored Wardrobe',
     (6.05, 13.55, 1.55), (6.95, 16.20, 1.25), 68, {'hour': 15.0}),
    ('11_master_bedroom_tv_console.jpg', 'Master Bedroom', 'Master Bedroom — Floating Cashmere TV Console & 55" OLED TV',
     (6.75, 15.85, 1.50), (6.72, 13.20, 0.95), 66, {'hour': 15.0}),
    ('12_master_bedroom_wardrobe.jpg', 'Master Bedroom', 'Master Bedroom — Floor-to-Ceiling 3-Door Mirrored Sliding Wardrobe',
     (5.75, 14.30, 1.55), (8.40, 15.65, 1.30), 68, {'hour': 15.0}),
    ('13_master_bedroom_night.jpg', 'Master Bedroom', 'Master Bedroom — Cozy Night Mode Lighting',
     (6.05, 13.55, 1.55), (6.95, 16.20, 1.30), 68, {'hour': 21.5}),

    # ---- 4. FIANCEE'S OFFICE ----
    ('14_fiancee_office_desk_vinsetto.jpg', "Fiancée's Office", "Fiancée's Office — JYSK STAUNING Black Desk, Backlit Slats & Vinsetto Cabinet",
     (6.25, 2.55, 1.55), (4.95, 0.85, 1.05), 68, {'hour': 15.0}),
    ('15_fiancee_office_mirror_wall.jpg', "Fiancée's Office", "Fiancée's Office — Backlit Arched Mirror, Floating Cashmere Console & Oak Ledges",
     (4.05, 2.65, 1.55), (6.85, 1.45, 1.15), 68, {'hour': 15.0}),
    ('16_fiancee_office_blue_sofa.jpg', "Fiancée's Office", "Fiancée's Office — Deep-Blue Tufted Sofa, Twin Sconces & Mushroom Lamp",
     (5.80, 1.15, 1.50), (5.05, 3.05, 1.10), 68, {'hour': 15.0}),
    ('17_fiancee_office_night_lights.jpg', "Fiancée's Office", "Fiancée's Office — Modern Layered Lighting at Night",
     (4.05, 2.65, 1.60), (6.50, 1.45, 1.25), 68, {'hour': 21.5}),

    # ---- 5. MY OFFICE ----
    ('18_my_office_desk_server_rack.jpg', 'My Office', 'My Office — JYSK STAUNING Black Desk, 34" Ultrawide, PC & 42U Server Rack',
     (4.10, 4.15, 1.55), (5.65, 6.20, 1.05), 68, {'hour': 15.0}),
    ('19_my_office_storage_wall.jpg', 'My Office', 'My Office — Charcoal & Smoked-Oak LED Storage Wall',
     (6.45, 5.45, 1.55), (5.20, 3.85, 1.10), 68, {'hour': 15.0}),
    ('20_my_office_night_rgb.jpg', 'My Office', 'My Office — Night Mode RGB Setup & Glowing Server Rack',
     (4.10, 4.15, 1.55), (5.65, 6.20, 1.05), 68, {'hour': 21.5}),

    # ---- 6. LARGE BATHROOM ----
    ('21_large_bath_full_view.jpg', 'Large Bathroom', 'Large Bathroom — Full Spa View (Black Marble Vanity, Tub & LED Niche)',
     (9.78, 14.38, 1.50), (9.65, 16.25, 1.15), 72, {'hour': 15.0}),
    ('22_large_bath_vanity_mirror.jpg', 'Large Bathroom', 'Large Bathroom — Black Marble Strip, Floating Cashmere Vanity & Capsule Mirror',
     (10.28, 14.65, 1.48), (8.98, 15.58, 1.25), 70, {'hour': 15.0}),
    ('23_large_bath_wc_niche_towels.jpg', 'Large Bathroom', 'Large Bathroom — WC, Warm LED Wall Niche & Black Towel Rack',
     (9.20, 14.70, 1.48), (10.55, 15.25, 1.15), 70, {'hour': 15.0}),

    # ---- 7. SMALL BATHROOM (BOTH SHOWER STATES!) ----
    ('24_small_bath_shower_HIDDEN_top.jpg', 'Small Bathroom', 'Small Bathroom — Top Cutaway: Shower Glass HIDDEN (Full Floor Open)',
     (7.85, 1.28, 3.60), (8.25, 1.28, 0.20), 62, {'hour': 15.0, 'cut': 2.15, 'shower': False}),
    ('25_small_bath_shower_OPEN_top.jpg', 'Small Bathroom', 'Small Bathroom — Top Cutaway: Shower Glass OPEN (In-Use Mode)',
     (7.85, 1.28, 3.60), (8.25, 1.28, 0.20), 62, {'hour': 15.0, 'cut': 2.15, 'shower': True}),
    ('26_small_bath_shower_HIDDEN_eye.jpg', 'Small Bathroom', 'Small Bathroom — Eye Level: Shower HIDDEN (Sink, Classic Tank WC & Relocated Radiator)',
     (7.72, 2.38, 1.48), (8.32, 1.15, 0.92), 72, {'hour': 15.0, 'cut': 2.70, 'shower': False}),
    ('27_small_bath_shower_OPEN_eye.jpg', 'Small Bathroom', 'Small Bathroom — Eye Level: Shower OPEN (Pivoting Glass & Rain Shower)',
     (7.72, 2.38, 1.48), (8.05, 1.05, 1.05), 72, {'hour': 15.0, 'cut': 2.70, 'shower': True}),

    # ---- 8. ENTRYWAY & HALLWAY ----
    ('28_hallway_entryway_mirror.jpg', 'Entryway & Hallway', 'Entryway — Walnut Slats, Backlit Capsule Mirror, Floating Console & Brass Sconce',
     (8.76, 5.56, 1.45), (7.35, 5.56, 1.32), 74, {'hour': 21.5}),
    ('29_hallway_corridor.jpg', 'Entryway & Hallway', 'Hallway — Full Corridor (Mirror, Fluted Shoe Cabinet & Sliding Doors)',
     (8.10, 3.20, 1.55), (8.10, 7.60, 1.25), 66, {'hour': 15.0}),
    ('30_hallway_laundry_niche.jpg', 'Entryway & Hallway', 'Hallway — Stacked Washer & Dryer Laundry Niche',
     (8.40, 13.45, 1.45), (9.85, 13.40, 1.15), 66, {'hour': 15.0}),

    # ---- 9. ENCLOSED BALCONIES & OVERVIEWS ----
    ('31_balcony_living_enclosed.jpg', 'Balconies & Overviews', 'Living Balcony — Enclosed Curved Termopan Balcony & Pallet Lounge (Golden Hour)',
     (4.62, 10.05, 1.45), (4.62, 12.10, 1.05), 68, {'hour': 18.0}),
    ('32_balcony_long_enclosed.jpg', 'Balconies & Overviews', 'Long Office Balcony — Full Enclosed Termopan Balcony & Dual Lounges (Golden Hour)',
     (2.88, 5.45, 1.50), (2.82, 1.50, 1.05), 68, {'hour': 18.0}),
    ('33_overview_dollhouse_3d.jpg', 'Balconies & Overviews', 'Full Apartment — 3D Cutaway Dollhouse Overview',
     (1.20, 3.20, 11.50), (7.00, 8.60, 0.50), 50, {'hour': 15.0, 'cut': 2.15, 'table': True, 'shower': False}),
    ('34_overview_top_floorplan.jpg', 'Balconies & Overviews', 'Full Apartment — Top-Down 3D Floorplan Overview',
     (7.00, 8.60, 18.50), (7.00, 8.61, 0.00), 50, {'hour': 15.0, 'cut': 2.15, 'table': True, 'shower': False}),
]


def write_album(out_dir: Path):
    groups = {}
    for fn, grp, cap, *_ in SHOTS:
        groups.setdefault(grp, []).append((fn, cap))
    sections = []
    for grp, items in groups.items():
        cards = '\n'.join(
            f'<figure onclick="openLb(\'{html_lib.escape(fn)}\',\'{html_lib.escape(cap)}\')">'
            f'<img loading="lazy" src="{html_lib.escape(fn)}" alt="{html_lib.escape(cap)}">'
            f'<figcaption>{html_lib.escape(cap)}</figcaption></figure>'
            for fn, cap in items
        )
        sections.append(f'<section><h2>{html_lib.escape(grp)}</h2><div class="grid">{cards}</div></section>')
    page = f"""<!doctype html>
<html lang="en">
<head>
<meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>Apartament 3D — Full Render Gallery</title>
<style>
  body {{ margin: 0; padding: 28px; background: #14171c; color: #eceae4; font: 15px/1.45 system-ui, sans-serif; }}
  h1 {{ margin: 0 0 6px; font-size: 26px; font-weight: 650; }}
  .sub {{ opacity: .7; margin: 0 0 28px; }}
  h2 {{ margin: 32px 0 14px; font-size: 18px; color: #e4d3c6; border-bottom: 1px solid #2b303a; padding-bottom: 6px; }}
  .grid {{ display: grid; grid-template-columns: repeat(auto-fill, minmax(360px, 1fr)); gap: 16px; }}
  figure {{ margin: 0; background: #1d2129; border: 1px solid #2c313c; border-radius: 10px; overflow: hidden; cursor: zoom-in; transition: transform .15s, border-color .15s; }}
  figure:hover {{ transform: translateY(-2px); border-color: #c8a180; }}
  img {{ width: 100%; aspect-ratio: 16/9; object-fit: cover; display: block; }}
  figcaption {{ padding: 10px 12px; font-size: 13px; color: #d8d4cc; }}
  #lb {{ position: fixed; inset: 0; background: rgba(0,0,0,.9); display: none; flex-direction: column; align-items: center; justify-content: center; z-index: 50; padding: 20px; cursor: zoom-out; }}
  #lb img {{ max-width: 95vw; max-height: 86vh; width: auto; height: auto; border-radius: 8px; box-shadow: 0 12px 50px rgba(0,0,0,.7); }}
  #lb p {{ margin: 12px 0 0; color: #eceae4; font-size: 15px; }}
</style>
</head>
<body>
<h1>Apartament 3D — Photo Gallery ({len(SHOTS)} Renders)</h1>
<p class="sub">1920 × 1080 Ultra PBR renders · Click any image to view full screen</p>
{''.join(sections)}
<div id="lb" onclick="this.style.display='none'"><img id="lbi" alt=""><p id="lbc"></p></div>
<script>function openLb(s,c){{document.getElementById('lbi').src=s;document.getElementById('lbc').textContent=c;document.getElementById('lb').style.display='flex';}}addEventListener('keydown',e=>{{if(e.key==='Escape')document.getElementById('lb').style.display='none';}});</script>
</body></html>"""
    (out_dir / 'index.html').write_text(page, encoding='utf-8')


def main():
    OUT.mkdir(parents=True, exist_ok=True)
    with sync_playwright() as pw:
        browser = pw.chromium.launch(
            channel='chrome',
            headless=True,
            args=['--enable-gpu', '--ignore-gpu-blocklist', '--use-angle=d3d11']
        )
        page = browser.new_page(viewport={'width': 1920, 'height': 1080}, device_scale_factor=1)
        page.goto(URL, wait_until='domcontentloaded', timeout=60000)
        page.wait_for_function(
            "() => window.__ready && window.__furnitureReady && window.__furnitureLivingReady "
            "&& window.__furnitureBedroom3Ready && window.__furnitureBedroom4Ready "
            "&& window.__furnitureKitchenReady && window.__furnitureBath7Ready "
            "&& window.__furnitureExtrasReady && window.__furnitureBalconiesReady "
            "&& window.__furnitureHeatingReady",
            timeout=60000
        )
        # Hide all HUD / gallery / tooltips for clean shareable architectural photos
        page.add_style_tag(content='#ui,#prodwrap,#cam,#fps,#ptip,#gal,#lightbox,#ptbar{display:none!important}')
        page.wait_for_timeout(1800)  # let initial mirror discovery & shaders compile

        for idx, (fn, grp, cap, cam, tgt, fov, opts) in enumerate(SHOTS, 1):
            page.evaluate(
                """([cam, tgt, fov, opts]) => {
                    const { camera, orbit, W, markShadowsDirty } = window.__app;
                    const cutIn = document.getElementById('cut');
                    const cutVal = opts.cut ?? 2.7;
                    if (cutIn) { cutIn.value = cutVal; cutIn.oninput(); cutIn.dispatchEvent(new Event('input')); }
                    if (opts.hour != null && window.__setSunHour) window.__setSunHour(opts.hour);
                    if (opts.table != null && window.__setDiningTable) window.__setDiningTable(opts.table, true);
                    if (opts.shower != null && window.__setSmallShower) window.__setSmallShower(opts.shower, true);
                    camera.fov = fov;
                    camera.updateProjectionMatrix();
                    camera.position.copy(W(cam[0], cam[1], cam[2]));
                    orbit.target.copy(W(tgt[0], tgt[1], tgt[2]));
                    orbit.update();
                    markShadowsDirty();
                }""",
                [list(cam), list(tgt), fov, opts]
            )
            # Let shadows, mirrors, and Full-Res Ultra N8AO + Bloom settle cleanly for 4 frames
            page.evaluate("() => new Promise(r => requestAnimationFrame(() => requestAnimationFrame(() => requestAnimationFrame(() => requestAnimationFrame(r)))))")
            page.wait_for_timeout(160)
            out_path = OUT / fn
            page.screenshot(path=str(out_path), type='jpeg', quality=93)
            print(f'[{idx:02d}/{len(SHOTS)}] {fn}', flush=True)

        browser.close()
    write_album(OUT)
    print(f'\nDONE! Saved {len(SHOTS)} Full-HD renders + album to {OUT}')


if __name__ == '__main__':
    main()
