#!/usr/bin/env python3
"""Generate the comprehensive multi-tab Excel workbook (.xlsx), print-ready executive PDF (.pdf),
and exact Markdown BOM payload for Calea Crângași nr. 21, Bl. 12, Et. 7, Ap. 25 (84 m² / 77.58 m² usable).
Single source of truth: 100% itemized Romanian products, real 2026 RON prices, EUR equivalents (1 EUR = 5.00 RON),
and verified direct Romanian retailer links (Dedeman, Leroy Merlin, Romstal, IKEA RO, eMAG, Altex, JYSK, Verman)."""
import base64
import html as html_lib
import json
from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from playwright.sync_api import sync_playwright

ROOT = Path(__file__).resolve().parent.parent
OUT_DIR = Path(__file__).resolve().parent
XLSX_PATH = OUT_DIR / 'Calea_Crangasi_Ap25_Renovation_Budget.xlsx'
PDF_PATH = OUT_DIR / 'Calea_Crangasi_Ap25_Renovation_Budget.pdf'
HTML_PATH = OUT_DIR / 'Calea_Crangasi_Ap25_Renovation_Budget_preview.html'
EUR_RATE = 5.00

# ==============================================================================
# MASTER ROMANIAN BOM — Single Source of Truth for Excel, PDF & Markdown Report
# Item tuple:
#   (name, spec_brand, phase, qty, unit, unit_ron, retailer_label, url, notes)
# Phases:
#   "Phase 1 - Shell"          (Demolition, walls, floors, doors, electrical, plumbing, heating)
#   "Phase 2 - Move-In"        (Kitchen, built-in appliances, WashTower, bed, wardrobe, living sofa/rug)
#   "Phase 3 - Post Move-In"   (Spring 3x ACs, hallway closets, consoles, pantry, office decor)
#   "Phase 3 - Optional Tech"  (Roborock, Petkit, Dyson, 77"+55" OLEDs, Wi-Fi 7)
#   "Deferred (2028+ PS6)"     (Balcony termopane, RUNNEN decking, balcony lounges)
#   "Already Owned (Ref)"      (Existing Office 3/4 desks, PC, monitors, Vinsetto, laptop, 42U rack)
# ==============================================================================
CATEGORIES = [
    {
        'sheet': '01_Labor_Demolition',
        'short': 'Labor & Demolition',
        'title': "1. Labor (Manoperă) & Demolition — Bucharest (Uncle's Crew Rate)",
        'bucket': 'Labor (Family Rate)',
        'note': "Calibrated to uncle's €8,500–€10,000 family quote (~25–30% below open Bucharest market of ~€14,500–€16,500). Excludes Nini/Vali heating & ANRE gas (Tab 07).",
        'items': [
            ('Full Gut Demolition & Stripping (de la placă)', 'Strip 1980s lambriu, hall closets, arch, old tiles, parquet, doors (~220 debris bags)', 'Phase 1 - Shell', 1, 'lump', 6500, 'Crew Quote', '', 'Included in uncle quote; verify rubble bags'),
            ('Rubble Disposal / Haul-Away (Evacuare Moloz)', '220–250 debris bags; 3–4 dump trips Sector 6 (0 RON if uncle dubă hauls free)', 'Phase 1 - Shell', 1, 'est.', 1500, 'Sector 6 Dump', '', 'Confirm with uncle before Day 1'),
            ('Wall Straightening, Plaster, Glet & Paint Labor', '295 m² total (218 m² net walls + 77.6 m² ceilings): MP75, 2–3× glet, sand, 2–3× Savana paint', 'Phase 1 - Shell', 295, 'm²', 44, 'Crew Quote', '', 'NO interior wall polystyrene on RC concrete!'),
            ('Drywall Soffits, LED Niches & Curtain Pockets Labor', 'Rigips moisture-resistant niches (2 baths), Master PAX soffit, hidden pelmets, riser boxing', 'Phase 1 - Shell', 1, 'lump', 2500, 'Crew Quote', '', 'Included in uncle quote'),
            ('Screed, Waterproofing, Tiling & SPC Herringbone Labor', '65 m² thin self-leveling screed + 2-bath CL51 + 58 m² rectified porcelain + 68 m² SPC herringbone', 'Phase 1 - Shell', 1, 'lump', 12000, 'Crew Quote', '', 'NO heavy 5–7 cm sand-cement screed on Et. 7!'),
            ('Complete Electrical & Cat6A Rough-In / Trim Labor', 'Full Al→Cu rewire, 36M panel, 59 outlets, 14 switches (2 bedside Master), 9× Cat6A, LEDs & fixtures', 'Phase 1 - Shell', 1, 'lump', 7500, 'Crew Quote', '', 'NO deep horizontal chases in 1985 RC shear walls'),
            ('Complete Plumbing Rough-In & Fixture Mounting Labor', '2 bathrooms + kitchen + WashTower niche piping, tub, screen, showers, vanities, WCs', 'Phase 1 - Shell', 1, 'lump', 5500, 'Crew Quote', '', 'Call block plumber for main ghenă riser shutoff'),
            ('Interior/Sliding Door Mounting & Wall Slats Labor', 'Mount 5 hinged Porta Doors + 2 top-hung sliding tracks + walnut acoustic slats in 4 rooms', 'Phase 1 - Shell', 1, 'lump', 1750, 'Crew Quote', '', 'Confirm door hanging included in uncle quote'),
        ],
    },
    {
        'sheet': '02_Walls_Ceilings_Slats',
        'short': 'Walls, Drywall & Slats',
        'title': '2. Walls, Ceilings, Drywall (Rigips), Paint, Acoustic Slats & Mirrors',
        'bucket': 'Materials',
        'note': 'Surface area from DXF: ~295 m² (77.6 m² ceilings + 218 m² net walls). Retail Dedeman/eMAG prices shown (uncle B2B cuts construction depot items by ~12–18%).',
        'items': [
            ('Base Wall Plaster — Knauf MP75 (25 kg)', 'Mechanized/manual gypsum plaster for leveling 1985 concrete & BCA walls (~35 bags)', 'Phase 1 - Shell', 35, 'bags', 42, 'Dedeman', 'https://www.dedeman.ro/ro/tencuieli-cu-aplicare-mecanizata/c/631', 'Covers 218 m² net walls'),
            ('Finish Skim Coat — Ceresit CT 127 (20 kg)', 'Ultra-fine white finish glet for 295 m² walls + ceilings (~22 bags)', 'Phase 1 - Shell', 22, 'bags', 59, 'Dedeman', 'https://www.dedeman.ro/ro/gleturi/c/152', '2 smooth coats before paint'),
            ('Primer, Fiberglass Mesh, Corner Beads & Consumables', 'Ceresit CT17 deep primer, alkali-resistant mesh, aluminum corner beads, masking, rollers', 'Phase 1 - Shell', 1, 'lot', 2400, 'Dedeman', 'https://www.dedeman.ro/ro/ceresit/s/5311', 'All wall prep consumables'),
            ('Ceiling Paint — Savana Teflon White 15L + Amorsă 4L', 'Washable matte white superlavabilă + primer pack (2 sets for 77.6 m² ceilings + primer coat)', 'Phase 1 - Shell', 2, 'sets', 490, 'Dedeman', 'https://www.dedeman.ro/ro/vopsea-superlavabila-savana-cu-teflon-15l-amorsa-4l/p/5005457', 'Bright matte white ceilings'),
            ('Wall Paint — Savana Teflon Tinted Cashmere #E4D3C6 (12L)', 'Computer-tinted warm matte cashmere washable paint (3×12L buckets + olive-sage Master accent)', 'Phase 1 - Shell', 3, 'buckets', 395, 'Dedeman', 'https://www.dedeman.ro/ro/vopsea-superlavabila-interior-savana-cu-teflon-alb-12l/p/5009432', 'Tint at Dedeman desk to #E4D3C6 + sage 2.5L'),
            ('Drywall System — Rigips Green/Standard Boards & Profiles', '12× 12.5 mm boards (moisture-resistant green for baths), CD/UD steel profiles, Uniflott filler', 'Phase 1 - Shell', 1, 'lot', 3100, 'Dedeman', 'https://www.dedeman.ro/ro/gips-carton/c/55', 'Bath niches, PAX ceiling soffit, curtain pelmets'),
            ('Acoustic Dark-Walnut Wall Slats — MDF Nuc 2400×600×21 mm', 'Felt-backed dark walnut slats (#582818): Living TV wall, Master headboard, Entryway, Office 4', 'Phase 1 - Shell', 14, 'panels', 239, 'Dedeman', 'https://www.dedeman.ro/ro/riflaj-decorativ-tip-panou-acustic-mdf-nuc-2400-x-600-x-21-mm/p/4025886', 'Covers all 4 accent zones from 3D model'),
            ('Backlit Architectural Capsule Mirror — Entryway', 'Full-height backlit capsule LED mirror (50×100 / tall halo, 3-tone touch LED, IP44)', 'Phase 1 - Shell', 1, 'pc', 549, 'eMAG', 'https://www.emag.ro/oglinda-pentru-baie-led-futura-model-capsula-50x100-cm-lumina-led-ambientala-rama-neagara-vopsita-buton-on-off-iluminare-in-3-nuante-protectie-ip44-f-1050/pd/DBTGM83BM/', 'Mounted over walnut entryway slats'),
            ('Backlit Full-Height Arched LED Mirror — Office 4', '170×60 cm floor-to-wall arched mirror w/ warm perimeter LED halo (Fiancée Office gallery wall)', 'Phase 3 - Post Move-In', 1, 'pc', 1100, 'eMAG', 'https://www.emag.ro/search/oglinda+arc+led', 'East accent wall beside cashmere console'),
        ],
    },
    {
        'sheet': '03_Floors_Tiles',
        'short': 'Floors & Ceramic Tiles',
        'title': '3. Floors (SPC Herringbone), Screed, Waterproofing & Porcelain Tiles',
        'bucket': 'Materials',
        'note': 'Continuous waterproof SPC Click Herringbone across Living, Master, 2 Offices, Hol 11 & Oficiu 12 (~61 m² net / 68 m² gross). Large Bath stays 100% bare tile.',
        'items': [
            ('Self-Leveling Screed — Ceresit CN 68 (25 kg)', 'Thin leveling coat for 65 m² (~36 bags @ 4–5 mm) — avoids 8.5-ton dead load on Et. 7!', 'Phase 1 - Shell', 36, 'bags', 92, 'Dedeman', 'https://www.dedeman.ro/ro/sapa-autonivelanta-ceresit-cn-68-interior-25-kg/p/5009284', 'Verify slab flatness after stripping parquet'),
            ('Bathroom Liquid Waterproofing — Ceresit CL 51 + Tape', 'Flexible waterproof membrane (4×5 kg buckets = 20 kg) + corner sealing tape CL 152 (2 wet rooms)', 'Phase 1 - Shell', 4, 'buckets', 165, 'Dedeman', 'https://www.dedeman.ro/ro/hidroizolatie-flexibila-impermeabila-ceresit-cl-51-5-kg/p/5000606', 'Mandatory Et. 7 leak protection'),
            ('Flexible Porcelain Adhesive — Ceresit CM 16 (25 kg)', 'C2TE flexible adhesive for 60×60 / 60×120 rectified porcelain tiles (20 bags for ~58 m²)', 'Phase 1 - Shell', 20, 'bags', 80, 'Dedeman', 'https://www.dedeman.ro/ro/adeziv-flexibil-pentru-gresie-si-faianta-ceresit-cm-16-interior/-exterior-gri-25-kg/p/4000331', 'High-bond flexible adhesive'),
            ('Flexible Grout & Sanitary Silicone Lot (Ceresit CE 40)', 'Anti-mold travertine-beige grout + anthracite grout (Nero Marquina) + neutral silicone', 'Phase 1 - Shell', 1, 'lot', 650, 'Dedeman', 'https://www.dedeman.ro/ro/adeziv-ceresit/s/19741', 'Covers both baths + kitchen'),
            ('SPC Click Herringbone Oak — Barlinek Stejar Arden (5.4+1 mm)', 'Class 34 waterproof SPC Herringbone satin oak w/ integrated IXPE underlay (68 m² gross incl. 12% waste)', 'Phase 1 - Shell', 68, 'm²', 115, 'Dedeman', 'https://www.dedeman.ro/ro/parchet-spc-vinil-compozit-5-4-1-mm-barlinek-print-film-herringbone-sp3hms-stejar-arden-clasa-34/p/4031550', 'Continuous across all living/hall/bedroom zones'),
            ('Waterproof Baseboards & Matte-Black Tile Transitions', '75 lm matte-white/oak duropolymer baseboards + black aluminum threshold profiles & corners', 'Phase 1 - Shell', 75, 'lm', 17, 'Dedeman', 'https://www.dedeman.ro/ro/parchet-spc-vinil-compozit-5-4-1-mm-barlinek-print-film-herringbone-sp3hms-stejar-arden-clasa-34/p/4031550', 'Clean edge along SPC & tile junctions'),
            ('Cream-Travertine Rectified Porcelain — Neo Travertino (54 m²)', '60×60 / 60×120 rectified cream-travertine porcelain (39 m² bath walls + 15 m² bath/kitchen floors)', 'Phase 1 - Shell', 54, 'm²', 95, 'Dedeman', 'https://www.dedeman.ro/ro/gresie-exterior/-interior-portelanata-neo-travertino-crema-60-x-120-cm-crem-mata-rectificata-aspect-travertin/p/4030572', 'Big Bath, Small Bath & Kitchen floor'),
            ('Black Marble Accent Slabs — White Nero Marble (4 m²)', '60×60 / 60×120 rectified Nero Marquina veined black marble porcelain behind Big Bath vanity', 'Phase 1 - Shell', 4, 'm²', 245, 'Dedeman', 'https://www.dedeman.ro/ro/gresie-exterior/-interior-portelanata-white-nero-marble-60-x-60-cm-negru-lucioasa-rectificata-aspect-marmura/p/4025846', 'Luxury spa accent wall behind mirror'),
            ('Kitchen White Backsplash Tiles (~3.5 m²)', 'Glossy/matte white ceramic backsplash between marble-look countertop & upper Shaker cabinets', 'Phase 1 - Shell', 4, 'm²', 80, 'Dedeman', 'https://www.dedeman.ro/ro/gresie-exterior/-interior-portelanata-rectificata-travertino-glass-60-x-60-cm-bej-lucioasa/p/4018871', 'Easy-clean zone behind hob & sink'),
            ('Balcony Acacia Decking — IKEA RUNNEN (0.81 m²/pack)', 'Interlocking solid acacia outdoor decking tiles (14 packs = 11.3 m² for Balconies 13 & 14)', 'Deferred (2028+ PS6)', 14, 'packs', 100, 'IKEA RO', 'https://www.ikea.com/ro/ro/p/runnen-podea-de-exterior-acacia-60518486/', 'DEFERRED until after Sector 6 #124 rehab'),
        ],
    },
    {
        'sheet': '04_Doors_Windows',
        'short': 'Doors & Windows',
        'title': '4. Matte-Black Armored Entrance Door, Cashmere Interior/Sliding Doors & Termopan',
        'bucket': 'Materials',
        'note': 'Living Room hall doorway stays an open portal (0 door leaf). Order Porta Doors Cașmir Mat immediately after closing (4–6 week factory lead time).',
        'items': [
            ('Matte-Black Armored Steel Entrance Door — Megadoor Prestige 1 Lux', '88×200 cm Negru Perlat steel armored entrance door, dual security locks, steel frame + delivery/mount', 'Phase 1 - Shell', 1, 'set', 2350, 'Dedeman', 'https://www.dedeman.ro/ro/usa-interior-metalica-megadoor-prestige-1-lux-m41-stanga-negru-perlat-88-x-200-cm/p/6047214', 'Upgrade to Maco U2 Class 3 adds ~1,850 RON'),
            ('5× Hinged Matte-Cashmere Interior Doors — Porta Doors', 'Porta Doors Uni Color / Porta Line Cașmir Mat w/ adjustable wall frames (Master, 2 Offices, Big Bath, Pantry)', 'Phase 1 - Shell', 5, 'sets', 1750, 'Verman (Porta RO)', 'https://www.verman.ro/usi-de-interior', 'Order Day 1 (4–6 week lead time)'),
            ('5× Matte-Black Rosette Magnetic Door Handle Sets', 'Matte-black square/round rosette lever handles (WC thumb-turn for Big Bath, standard for 4 rooms)', 'Phase 1 - Shell', 5, 'sets', 115, 'Dedeman', 'https://www.dedeman.ro/ro/manere-tip-rozeta/c/3525', 'Matches black faucets & switches'),
            ('2× Matte-Cashmere Sliding Door Leaves (Kitchen & Small Bath)', 'Cashmere matte slab leaves (no hinged frame) for Kitchen hall & Small Bath inside-recess sliding doors', 'Phase 1 - Shell', 2, 'leaves', 1250, 'Verman (Porta RO)', 'https://www.verman.ro/usi-de-interior', 'Frees Room 9 hallway cubby clearance'),
            ('2× Top-Hung Matte-Black Steel Sliding Rail Kits (Loft 2m / L183)', 'Powder-coated black steel rail, quiet ball-bearing rollers, floor guide, stops & flush pulls', 'Phase 1 - Shell', 2, 'kits', 490, 'Dedeman', 'https://www.dedeman.ro/ro/sistem-culisare-usa-interior-loft-otel-2-m-100-kg/p/6065029', 'Small Bath mounted inside 11.5 cm north recess'),
            ('PVC Termopan Balcony Glazing (2 Balconies, ~15 m²)', 'Salamander Streamline / Rehau Synego 5–7 chamber white glazing + structural top beam', 'Deferred (2028+ PS6)', 15, 'm²', 1000, 'Local Termopan RO', 'https://www.dedeman.ro/ro/usi-si-ferestre/c/40', 'DEFERRED — Bl. 12 is #124/1129 in PS6 rehab!'),
        ],
    },
    {
        'sheet': '05_Electrical_Cat6A_Lights',
        'short': 'Electrical, Cat6A & Lights',
        'title': '5. Complete Electrical Rewire (59 Outlets + 14 Switches), Cat6A & All Lighting',
        'bucket': 'Materials',
        'note': 'Replaces 1985 aluminum wiring 100%. Includes 9× Cat6A shielded runs to Office 3, dual matte-black Master Bedroom bedside Master Switches & all 20+ lighting fixtures.',
        'items': [
            ('Copper Power Cable — CYY-F 3×2.5 mm² (4×100 m Rolls)', 'Flame-retardant copper power cable for 59 sockets, appliances, ACs, WashTower & separate Office 3/4 circuits', 'Phase 1 - Shell', 4, 'rolls', 620, 'Leroy Merlin / Dedeman', 'https://www.dedeman.ro/ro/rola-cablu-electric-cyy-f-600/-1000-3-x-2-5-mmp-100-m-cupru/p/1073161', '400 m total for 4-room dedicated circuits'),
            ('Copper Lighting Cable — CYY-F 3×1.5 mm² (2.5×100 m Rolls)', 'Flame-retardant copper lighting cable for chandeliers, sconces, bath LEDs & master kill switches', 'Phase 1 - Shell', 2.5, 'rolls', 410, 'Dedeman', 'https://www.dedeman.ro/ro/rola-cablu-electric-cyy-f-3-x-1-5-mmp-100-m-cupru/p/1073159', '250 m total across all rooms'),
            ('Induction Hob Cable (3×4/6 mm²), Copex & 75× Wall Boxes', '25 m heavy-duty 3×6 mm² hob feed + 300 m copex conduit + 75× Legrand/Gewiss flush boxes + Wago clips', 'Phase 1 - Shell', 1, 'lot', 1150, 'Dedeman', 'https://www.dedeman.ro/ro/doza-aparat-legrand-031301-clasic-2-module/p/1009977', 'Zero exposed wires anywhere'),
            ('36M Flush Breaker Panel — Schneider Easy9 + RCBOs + Relay', 'Schneider EZ9EUB312 36M panel + 4× Type A 30 mA RCBOs + 14× MCBs + SPD surge + Sinotimer 63A voltage relay + impulse relay', 'Phase 1 - Shell', 1, 'set', 2450, 'Dedeman', 'https://www.dedeman.ro/ro/tablou-electric-schneider-electric-easy-9-ez9eub312-incastrat-36-module-ip40/p/1087510', 'Protects PCs, OLEDs, WashTower & boiler'),
            ('59× Flush Schuko Outlets — Schneider Sedna Design White', 'SDD111021 standard + SDD211023 IP44 bath/kitchen outlets + matching 1-to-5 gang frames (Tab 11 coords)', 'Phase 1 - Shell', 59, 'pcs', 32, 'Dedeman', 'https://www.dedeman.ro/ro/priza-schuko-simpla-schneider-sedna-sdd111021-incastrat-contact-de-protectie-alb/p/1076840', 'Exact count from 3D model (all 59 flush)'),
            ('12× White Switches + 2× Black Double Bedside Master Switches', '12× Schneider Sedna White (SDD111101) + 2× Graphite/Black Master Bedside Switches (SDN0100170 + LED)', 'Phase 1 - Shell', 14, 'pcs', 37, 'Dedeman', 'https://www.dedeman.ro/ro/intrerupator-simplu-schneider-electric-sedna-sdn0100170-incastrat-grafit/p/1036013', 'Bedside Master switches kill all bedroom lights'),
            ('Cat6A Shielded Star Network — Digitus U/FTP 100 m + Keystones', '100 m+ Cat6A copper roll + 9× RJ45 keystone wall outlets + patch panel/copex terminating in Office 3', 'Phase 1 - Shell', 1, 'set', 1050, 'eMAG', 'https://www.emag.ro/cablu-de-retea-digitus-cat6a-u-ftp-lungime-100-m-gri-dk-1623-a-p-1/pd/DWRPVGMBM/', '10 Gbps ready for Meta Quest 3 PCVR & NAS'),
            ('24V COB Warm LED Strips, Black Alu Profiles & MeanWell Drivers', '6×5m Hoff/Arelux 24V COB strips + 15×2m Arelux PRF005/PRF007 black profiles + 4× 24V flicker-free drivers', 'Phase 1 - Shell', 1, 'lot', 1650, 'Dedeman', 'https://www.dedeman.ro/ro/banda-led-dublu-adeziva-pentru-interior-hoff-cob-24-v-36-w-3000-lm-lumina-neutra-5-m-ip20/p/1073377', 'TV wall, kitchen, bath niches, nightstand, cubby'),
            ('Living Room 4-Ring Sculptural Black LED Chandelier', 'Suspended matte-black aluminum 4-ring LED chandelier Ø20/40/60/80 cm, dimmable warm-neutral', 'Phase 1 - Shell', 1, 'pc', 780, 'eMAG', 'https://www.emag.ro/lustra-led-suspendata-cu-4-inele-o20-x-40-x-60-x-80cm-aluminiu-negru-avi-4364/pd/DS29N4YBM/', 'Centerpiece over Living Room coffee table'),
            ('Master Bedroom Feather Cloud Chandelier (Puff 400)', 'Warm diffused feather/cloud pendant chandelier for Master Bedroom center ceiling', 'Phase 1 - Shell', 1, 'pc', 690, 'eMAG', 'https://www.emag.ro/search/lustre+pt+dormitor', 'Soft cozy warm bedroom ambiance'),
            ('Office 4 Gold 2-Ring Chandelier + Office 3 & Kitchen Pendants', '3 modern ceiling LED fixtures (2-ring gold in Fiancée Office, linear/ring in Office 3 & Kitchen)', 'Phase 1 - Shell', 3, 'pcs', 385, 'eMAG', 'https://www.emag.ro/search/lustra+led', 'Matches 3D model ceiling fixtures'),
            ('2× Bathroom IP44 Matte-Black Square Ceiling LEDs (30×30 cm)', 'Moisture-proof IP44 square warm-white flush LED ceiling panels (Big Bath & Small Bath)', 'Phase 1 - Shell', 2, 'pcs', 185, 'eMAG', 'https://www.emag.ro/search/plafoniere+led+baie', 'Crisp even bathroom illumination'),
            ('11× Architectural Matte-Black & Satin-Brass Wall Sconces', 'Directional & linear LED sconces: Living, Master, Office 4 gallery wall (2), Big Bath, Entryway, Balcony', 'Phase 1 - Shell', 11, 'pcs', 165, 'eMAG', 'https://www.emag.ro/aplica-de-perete-led-led-orientabila-negru-cu-auriu-o140x75mm-36988/pd/DZLJX4YBM/', 'All 11 wall sconces mapped in 3D viewer'),
            ('Office 3 Accent Wall Light — IKEA VARMBLIXT LED Ring Ø50 cm', 'Sculptural matte-white circular LED wall sconce (exact catalog SKU 60531464 from furniture.json)', 'Phase 3 - Post Move-In', 1, 'pc', 349, 'IKEA RO', 'https://www.ikea.com/ro/ro/p/varmblixt-aplica-led-alb-metal-cerc-60531464/', 'Exact product in Office 3 3D model'),
            ('Floor & Table Accent Lamps (3-Globe Floor + 2× Opal Mushroom)', 'Office 4 3-globe black/gold floor lamp (420 RON) + 2× opal LED mushroom lamps (420 RON) + Living lamp (220 RON)', 'Phase 2 - Move-In', 4, 'pcs', 265, 'eMAG', 'https://www.emag.ro/veioza-led-ciuperca-lampa-de-birou-dimabila-alba-822565177474/pd/D5FH483BM/', 'Master nightstand, Office 4 corner & Living'),
        ],
    },
    {
        'sheet': '06_Plumbing_Bathrooms',
        'short': 'Plumbing & Bathrooms',
        'title': '6. Plumbing Pipes, Valves & Both Bathrooms (Big Spa Bath + Small Bath)',
        'bucket': 'Materials',
        'note': 'Includes updated 228 cm Big Bath shower column, 150 cm tub screen, 42 cm hollow acrylic tub, Small Bath 90° folding black glass enclosure & 242 cm ceiling rain head.',
        'items': [
            ('Hot/Cold Supply Pipes — PPR Composite & PEX + Angle Valves', 'Aquatherm PPR 20/25 mm + PEX 16×2 mm + fittings, 12× black/chrome shutoff valves & insulation (2 baths+kitchen+laundry)', 'Phase 1 - Shell', 1, 'lot', 2450, 'Romstal', 'https://www.romstal.ro/teava-ppr-verde-cu-fibra-compozita-aquatherm-pn-20-bar-l-4m-d-25mm-outlet-149020', 'Place WashTower valves BESIDE Debara 10 riser'),
            ('PVC/PP Drainage Pipes, Siphons & Double WashTower Trap', 'Ø32/40/50/110 mm PP waste pipes, bends, main riser tees, Geberit/Alca siphons + double laundry siphon', 'Phase 1 - Shell', 1, 'lot', 1350, 'Dedeman', 'https://www.dedeman.ro/ro/obiecte-si-instalatii-sanitare/c/1427', 'Complete waste piping for 2 baths + kitchen'),
            ('Small Bath Linear Floor Drain — TECE Linus 2 / Komfort 70 cm', 'Stainless-steel tile-ready linear shower drain w/ odor trap & waterproofing flange', 'Phase 1 - Shell', 1, 'pc', 490, 'Dedeman', 'https://www.dedeman.ro/ro/rigola-dus-cu-gratar-din-otel-inoxidabil-tece-linus-2-inox-70-cm/p/3045300', 'Centered in Small Bath walk-in shower floor'),
            ('Big Bath: 170×70 Acrylic Soaking Tub — West Elegancia + Siphon', '170×70 cm hollow acrylic rectangular tub w/ steel frame support + automatic pop-up drain/overflow', 'Phase 1 - Shell', 1, 'set', 1570, 'Dedeman', 'https://www.dedeman.ro/ro/cada-baie-dreptunghiulara-west-elegancia-acril-170-x-70-cm-suport-inclus/p/3003702', 'Built-in tiled apron matching cream travertine'),
            ('Big Bath: 150 cm Matte-Black Tempered Glass Tub Screen', 'Sanotechnik / Rea 6–8 mm Easy-Clean tempered glass bath screen w/ matte-black wall profile', 'Phase 1 - Shell', 1, 'pc', 920, 'Dedeman', 'https://www.dedeman.ro/ro/sisteme-de-dus-si-alte-componente/c/3239', 'Extended 150 cm height for 190 cm user'),
            ('Big Bath: Elevated 228 cm Matte-Black Rain Shower Column', 'Matte-black thermostatic/mixer shower column w/ tub spout, hand shower & tall riser set to 228 cm', 'Phase 1 - Shell', 1, 'set', 1150, 'Dedeman', 'https://www.dedeman.ro/ro/baterie-dus-neagra/s/1604', 'Tall-user overhead clearance verified'),
            ('Big Bath: Floating 80 cm Vanity + Black Top + Vessel Basin', 'Savini Due Linea/Terra 80 suspended 2-drawer vanity + black marble-look countertop + ceramic vessel sink', 'Phase 1 - Shell', 1, 'set', 1850, 'Dedeman', 'https://www.dedeman.ro/ro/set-baie-lavoar-blat-console-sertar-savini-due-linea-80-alb/-gri/p/3040706-3040697-3040704-3040709', 'Custom cashmere wrap/front option available'),
            ('Big Bath: Matte-Black Basin Mixer — Grohe Start 235502432', 'Monocomandă tall/standard matte-black brass basin faucet + matching matte-black pop-up waste', 'Phase 1 - Shell', 1, 'set', 495, 'Dedeman', 'https://www.dedeman.ro/ro/baterie-baie-pentru-lavoar-grohe-start-235502432-montaj-stativ-monocomanda-finisaj-negru-mat/p/3048968', 'Matches black shower & door handles'),
            ('Big Bath: Backlit Capsule LED Mirror (50×100 cm, IP44)', 'Black-rimmed capsule bathroom mirror w/ ambient 3-tone touch LED backlight & defogger', 'Phase 1 - Shell', 1, 'pc', 549, 'eMAG', 'https://www.emag.ro/oglinda-pentru-baie-led-futura-model-capsula-50x100-cm-lumina-led-ambientala-rama-neagara-vopsita-buton-on-off-iluminare-in-3-nuante-protectie-ip44-f-1050/pd/DBTGM83BM/', 'Centered over Nero Marquina accent wall'),
            ('Big Bath: Rimless WC + Concealed Cistern — Grohe Solido Set', 'Grohe Solido Rimless 39418000 w/ soft-close seat, black flush plate + black TP holder/brush/ladder rack', 'Phase 1 - Shell', 1, 'set', 1890, 'Dedeman', 'https://www.dedeman.ro/ro/rezervor-wc-incastrat-vas-wc-capac-set-grohe-solido-rimless-39418000-6-9-l-clapeta-actionare-inclusa/p/3034267', 'Clean floating look, bare travertine floor'),
            ('Small Bath: 2-Piece 90° Folding Matte-Black Glass Shower Screen', '80×80×200 cm black-framed bi-fold tempered glass corner shower enclosure (folds flat over niche!)', 'Phase 1 - Shell', 1, 'set', 1750, 'eMAG', 'https://www.emag.ro/paravan-de-dus-pentagonal-belform-infinity-1-usa-batanta-geam-6mm-cu-dungi-negre-profil-negru-mat-80x80x200-cm-27cb2834/pd/DLXN6FMBM/', 'Custom/Belform bi-fold clears SW pillar'),
            ('Small Bath: Concealed Black Thermostatic Mixer + 242 cm Ceiling Rain Head', 'Hansgrohe/Ferro recessed matte-black thermostatic valve + 28×28 cm ceiling-drop black rain head & hand shower', 'Phase 1 - Shell', 1, 'set', 1580, 'eMAG', 'https://www.emag.ro/baterie-dus-termostatata-montaj-incastrat-negru-mat-hansgrohe-select-han15763670/pd/D1Q0Y1MBM/', 'Dead-center 242 cm overhead ceiling drop'),
            ('Small Bath: Compact 60 cm Vanity + Black Grohe Faucet + LED Mirror', 'Savini Due Linea 60 suspended vanity w/ open lower shelf + basin + Grohe black mixer + backlit LED mirror', 'Phase 1 - Shell', 1, 'set', 1985, 'Dedeman', 'https://www.dedeman.ro/ro/set-baie-lavoar-blat-console-sertar-savini-due-linea-60-alb/p/3040706-3040696-3040704-3040707', 'Clears inside-recess sliding door cleanly'),
            ('Small Bath: Classic Floor-Standing Close-Coupled Ceramic WC', 'White ceramic floor-mounted WC w/ exposed tank, dual chrome flush & soft-close lid', 'Phase 1 - Shell', 1, 'set', 790, 'Dedeman', 'https://www.dedeman.ro/ro/vase-wc/c/1087', 'Matches Small Bath 3D render exactly'),
        ],
    },
    {
        'sheet': '07_Heating_AC',
        'short': 'Heating & AC (Nini/Vali)',
        'title': '7. Central Heating (Boiler, 8 Radiators, Pipes, ANRE Gas) & 3× Split Inverter ACs',
        'bucket': 'Heating & HVAC',
        'note': 'Heating install handled by friends Nini & Vali (250 RON/radiator + 450 RON boiler + 350 RON ISCIR = saves ~€1,100 vs Bucharest market). AC copper buried in Phase 1; units mounted Spring.',
        'items': [
            ('Condensing Gas Boiler 30 kW — Ariston Clas One Wi-Fi + Flue', '30 kW condensing gas boiler w/ coaxial wall flue (+20 cm slack for PS6 facade) — handles 2 showers at once', 'Phase 1 - Shell', 1, 'unit', 5199, 'Altex / Leroy Merlin', 'https://altex.ro/centrala-termica-pe-gaz-in-condensare-ariston-clas-one-30kw-wi-fi-kit-evacuare-inclus-model-2022/cpd/TRM3302124/', 'Hidden inside NW Kitchen boiler cabinet'),
            ('3× Vertical Designer Radiators — Kermi Verteo 1800 / 1600', 'Living (52×180), Kitchen (44×160 south wall) & Hallway (44×160 beside black entrance door)', 'Phase 1 - Shell', 3, 'pcs', 1350, 'Romstal', 'https://www.romstal.ro/calorifer-otel-kermi-verteo-line-alim-inf-centrala-22-1800x500-2258-w.html', 'Architectural slim vertical profile'),
            ('3× Flat-Panel Steel Radiators Type 22K (Master + 2 Offices)', 'Master Bedroom (115×60), Office 3 (90×60) & Office 4 (90×60) under-window flat panels', 'Phase 1 - Shell', 3, 'pcs', 540, 'Romstal', 'https://www.romstal.ro/marea-renovare-calorifere', 'Concealed wall/floor feed'),
            ('2× Matte-Black Bathroom Ladder Towel Radiators', 'Big Bath + Small Bath (38×110 cm SE niche) matte-black electrostatic-coated ladder warmers', 'Phase 1 - Shell', 2, 'pcs', 490, 'Dedeman', 'https://www.dedeman.ro/ro/calorifere-de-baie/c/1412', 'Connected to central boiler'),
            ('8× Matte-Black Thermostatic Valve Sets — Lazzarini 34N 9077', '8× tur/retur 3/4" EK matte-black valve bodies + matching matte-black thermostatic heads (34N 9116)', 'Phase 1 - Shell', 8, 'sets', 215, 'Romstal', 'https://www.romstal.ro/set-robineti-calorifer-tur-termostatabil-retur-negru-mat-lazzarini-d-3-4-ek.html', 'One set per radiator'),
            ('Heating Distribution Piping — Romstal PEX-a 16×2 mm EVOH + Manifold', '160 m 3-layer oxygen-barrier PEX-a coil + 8-way brass manifold + press fittings & thermal sleeves', 'Phase 1 - Shell', 1, 'lot', 1850, 'Romstal', 'https://www.romstal.ro/teava-pex-a-incalzire-in-pardoseala-romstal-300-alba-colac-240m-cu-bariera-oxigen-3-straturi-pn-10-bar-d-16x2mm.html', 'Completely concealed inside screed/chases'),
            ('Nini & Vali Heating Installation Labor + Mandatory ISCIR PIF', 'Friend rate: 7×250 RON radiators (1,750) + boiler mount (450) + ISCIR startup/warranty (350)', 'Phase 1 - Shell', 1, 'lot', 2550, 'Friend Rate (ISCIR)', '', 'Open Bucharest market is ~7,500 RON'),
            ('ANRE Gas Line (11–12 m Steel Pipe) + RADET Disconnection', 'Mandatory ANRE firm: stairwell-to-kitchen steel pipe + gas detector + solenoid valve + Termoenergetica disconnect', 'Phase 1 - Shell', 1, 'lot', 6800, 'ANRE Bucharest', '', 'Required legal permits & gas safety'),
            ('Concealed AC Pre-Piping Rough-In (3× Refrigerant + Drains)', '3× insulated copper line sets + wall condensate drains buried before glet (+50 cm slack for PS6!)', 'Phase 1 - Shell', 3, 'runs', 500, 'Dedeman', 'https://www.dedeman.ro/ro/climatizare/c/333', 'Zero visible plastic trunking on walls'),
            ('Living Room AC 12,000 BTU Inverter — Gree Muse Wi-Fi', 'A++/A+ split inverter AC w/ Wi-Fi & 3m install kit (mounted high over Living sofa corner)', 'Phase 3 - Post Move-In', 1, 'unit', 2399, 'Altex', 'https://altex.ro/aer-conditionat-gree-muse-12000btu-a-a-wi-fi-functie-incalzire-inverter-kit-instalare-inclus-alb/cpd/AERGWH12AFB/', 'Buy & mount in Spring'),
            ('2× Office ACs 9,000 BTU Inverter — Gree Wi-Fi + 3× Mount Labor', '2× Gree 9,000 BTU (Office 3 & Office 4 @ 1,999 RON ea) + Spring mounting labor for all 3 ACs (1,500 RON)', 'Phase 3 - Post Move-In', 1, 'pack', 5498, 'eMAG / Altex', 'https://www.emag.ro/aparate_aer_conditionat/brand/gree/c', 'Plugs into Phase 1 buried copper lines'),
        ],
    },
    {
        'sheet': '08_Furniture_Custom_IKEA',
        'short': 'Furniture (Custom + IKEA)',
        'title': '8. Custom Millwork (Carpenter), IKEA & Romanian Retail Furniture + Decor',
        'bucket': 'Furniture',
        'note': 'Hybrid strategy: Custom Bucharest carpenter for pillar-notched Kitchen, Coat Closet, Room 9 Cubby & Bath Cabinet + exact IKEA/eMAG pieces matching 3D renders.',
        'items': [
            ('Custom L-Shaped Shaker Kitchen (~5.52 lm) — Bucharest Carpenter', 'Egger U702 Cashmere PAL/MDF înfoliat notched around NW/SW pillars, enclosed boiler tower, marble HPL top, Blum soft-close', 'Phase 2 - Move-In', 1, 'set', 18500, 'Custom Atelier RO', '', 'Includes full-height boiler tower & corner cabinetry'),
            ('Kitchen Wall Fold-Down Table (120×60) + 2× Folding Chairs', 'Matching marble HPL drop-leaf on black steel folding brackets (550 RON) + 2× IKEA FRÖSVI/TERJE folding chairs (200 RON)', 'Phase 2 - Move-In', 1, 'set', 750, 'IKEA RO / Dedeman', 'https://www.ikea.com/ro/ro/cat/scaune-pliante-25222/', 'Folds flush to 7 cm on south kitchen wall'),
            ('Master Bedroom: 200 cm Mirrored Wardrobe — IKEA PAX + AULI', 'PAX 200×60×236 dark/cashmere frame + 3× AULI mirror sliding doors + KOMPLEMENT drawers/rails (w/ drywall top soffit)', 'Phase 2 - Move-In', 1, 'set', 6490, 'IKEA RO', 'https://www.ikea.com/ro/ro/p/pax-mehamn-auli-dulap-usi-glisante-gri-inchis-2-fete-verde-deschis-oglinda-s19551723/', 'Saves ~5,000 RON vs bespoke 268 cm carpenter'),
            ('Master Bedroom: 160×200 Cashmere Bouclé Bed — Velanto/Armetos', 'Upholstered cream-bouclé 160×200 bed w/ tall padded headboard, slatted lift & storage box', 'Phase 2 - Move-In', 1, 'pc', 2650, 'eMAG', 'https://www.emag.ro/pat-tapitat-armetos-boucle-160x200-mirjan-24-crema-191x225x93-cm-5903211546464/pd/DP62782BM/', 'Matches Master Bedroom DSLR renders'),
            ('Master Bedroom: 160×200 Orthopedic Mattress + Terracotta Bedding', 'Pocket-spring/memory orthopedic mattress 160×200 (1,650 RON) + cream linen bedding & terracotta/espresso throw/pillows (650 RON)', 'Phase 2 - Move-In', 1, 'set', 2300, 'eMAG', 'https://www.emag.ro/paturi/filter/dimensiune-cm-f7186,160-x-200-v-3853799/saltea-inclusa-f9824,da-v-10543473/c', 'Rated for 190 cm / 130 kg + partner comfort'),
            ('Master Floating Fluted Nightstand + Floor-to-Ceiling Linen Curtains', 'Floating cashmere micro-fluted nightstand w/ oak top (650 RON) + IKEA MATILDA/DYTÅG sheer/linen curtains & ceiling tracks (4 rooms, 1,450 RON)', 'Phase 2 - Move-In', 1, 'lot', 2100, 'IKEA RO', 'https://www.ikea.com/ro/ro/p/dytag-draperii-2buc-alb-rjns-20466719/', 'Full ceiling-to-floor drapery across all windows'),
            ('Master Bedroom: 165×44×72 cm 4-Drawer Media Dresser', 'Matte-cashmere dresser w/ smoked-oak top & 2 open charger niches facing bed (IKEA BESTÅ / custom)', 'Phase 3 - Post Move-In', 1, 'pc', 1850, 'IKEA RO', 'https://www.ikea.com/ro/ro/cat/bufete-besta-55026/', 'Sits cleanly below 55" OLED TV'),
            ('Living Room Sofa — IKEA BÅRSLÖV 3-Seat + Chaise (Beige/Grey)', 'Exact catalog SKU 80541594 convertible sectional sofa w/ under-chaise storage (Tibbleby bej/gri)', 'Phase 2 - Move-In', 1, 'pc', 3499, 'IKEA RO', 'https://www.ikea.com/ro/ro/p/barsloev-canapea-extensibila-3locuri-sezlong-tibbleby-bej-gri-80541594/', 'Exact product & price from furniture.json'),
            ('Living Room Rug — IKEA TVERSTED Short-Pile Beige (200×300 cm)', 'Exact catalog SKU 40560805 warm textured beige rug anchoring Living sofa & coffee table', 'Phase 2 - Move-In', 1, 'pc', 1399, 'IKEA RO', 'https://www.ikea.com/ro/ro/p/tversted-covor-fir-scurt-bej-40560805/', 'Exact product & price from furniture.json'),
            ('Living Room: 224 cm Floating TV Console + 110 cm Fluted Credenza', 'Wall-hung matte-cashmere IKEA BESTÅ 224 cm console (robot vac clearance, 2,150 RON) + fluted oak/cashmere credenza (1,250 RON)', 'Phase 3 - Post Move-In', 1, 'set', 3400, 'IKEA RO', 'https://www.ikea.com/ro/ro/cat/ansamble-de-depozitare-besta-55023/', 'Zero legs — Roborock cleans underneath'),
            ('Living Room: Round Smoked-Oak Coffee Table Ø80 cm + Pillows/Decor', 'Ø80 cm round oak drum/modern coffee table (390 RON) + taupe/clay cushions, throw & ceramic vases (200 RON)', 'Phase 2 - Move-In', 1, 'set', 590, 'eMAG', 'https://www.emag.ro/masuta-de-cafea-rotunda-pentru-living-sau-birou-diametrul-80-cm-inaltime-30-cm-stejar-k80stejar/pd/DCRRTZBBM/', 'Matches Living Room DSLR render'),
            ('Living Room: Drop-Leaf Folding Dining Table + 4× Folding Chairs', 'IKEA NORDEN / NORDVIKEN 144×90 folding dining table (1,299 RON) + 4× IKEA FRÖSVI/TERJE folding chairs (400 RON)', 'Phase 3 - Post Move-In', 1, 'set', 1699, 'IKEA RO', 'https://www.ikea.com/ro/ro/p/nordviken-masa-cu-extensie-plianta-alb-50368717/', 'Animated fold-out dining table in 3D model'),
            ('Wall Art: IKEA BLODFLÄDER + PJÄTTERYD + Textured Relief Canvases', 'BLODFLÄDER 118×78 (299 RON) + PJÄTTERYD 118×78 (119.90 RON) + Office 4 90×70 white relief & Master art (480 RON)', 'Phase 3 - Post Move-In', 1, 'lot', 899, 'IKEA RO', 'https://www.ikea.com/ro/ro/p/blodflaeder-tablou-sena-la-giverny-20601915/', 'Exact Living art SKUs from furniture.json'),
            ('Entryway: 100×45×268 cm Full-Height Closed Fluted Coat Closet', 'Custom Egger Cashmere double-door floor-to-ceiling wardrobe w/ tall matte-black handles (north pillar bay)', 'Phase 3 - Post Move-In', 1, 'set', 4200, 'Custom Atelier RO', '', 'Hides coats & shoes completely out of sight'),
            ('Entryway: Floating Rounded Walnut Console + Jute-Cashmere Runner', 'Slim rounded floating walnut drawer console under capsule mirror (650 RON) + woven entry runner (250 RON)', 'Phase 3 - Post Move-In', 1, 'set', 900, 'IKEA RO', 'https://www.ikea.com/ro/ro/cat/unitati-de-depozitare-de-baza-besta-700226/', 'Keys/wallet drop zone by front door'),
            ('Hallway Room 9: Full-Height Cat/Shoebox/Chemical Cubby Tower', 'Custom 86×50×266 cm unit: backlit bottom Petkit alcove + 3-tier fluted shoebox + locked top chemical cabinet', 'Phase 3 - Post Move-In', 1, 'set', 3900, 'Custom Atelier RO', '', 'Built flush inside freed Room 9 niche'),
            ('Big Bath: 58×28×78 cm Laundry Consumables Cabinet', 'Custom moisture-resistant cashmere cabinet w/ Nero Marquina look top for detergent/pods beside WC', 'Phase 3 - Post Move-In', 1, 'pc', 950, 'Custom Atelier RO', '', 'Fits cleanly beside Big Bath WC'),
            ('Walk-In Pantry (Room 8): IKEA BOAXEL L-Shaped Floor-to-Ceiling Shelves', 'Complete steel wall-mounted L-shelving system + modular pantry baskets, jars & broom/mop rack', 'Phase 3 - Post Move-In', 1, 'set', 1650, 'IKEA RO', 'https://www.ikea.com/ro/ro/p/boaxel-combinatie-dulap-antracit-s89548973/', 'Organizes full Room 8 walk-in pantry'),
            ('Office 3 Decor: 156 cm Charcoal/Oak Storage Wall + Rug + Hanging Pothos', 'IKEA BESTÅ charcoal/walnut 156 cm storage (2,100 RON) + 200×150 oat rug (550 RON) + IKEA CHILISTRÅN (70) + FEJKA Pothos (50)', 'Phase 3 - Post Move-In', 1, 'lot', 2770, 'IKEA RO', 'https://www.ikea.com/ro/ro/p/chilistran-ghiveci-suspendat-interior-exterior-alb-70492264/', 'Exact IKEA hanging planter SKUs included'),
            ('Office 4 Furniture: Deep-Blue Convertible Sofa + Bouclé Swivel Chair + Rug', 'Mebligo 148×87 dark-blue sofa bed (1,450) + Davik cream bouclé swivel chair (1,390) + cashmere console/oak shelves (750) + side table (280) + cream rug (580)', 'Phase 3 - Post Move-In', 1, 'lot', 4450, 'eMAG', 'https://www.emag.ro/canapea-2-persoane-mebligo-functie-de-somn-albastru-inchis-148x87cm-5902560236675/pd/DL0WM5YBM/', 'Chair URL: emag.ro/fotoliu-rotativ-davik-boucle-crem-487724/pd/DSMJW73BM/'),
            ('Balconies 13 & 14 Lounge Furniture (Armchair + Pallet L-Sofas + Lights)', 'Living Balcony cashmere lounge chair, oak table, olive planter + Long Balcony pallet sofas, anthracite cushions & Edison lights', 'Deferred (2028+ PS6)', 1, 'lot', 3650, 'eMAG / Dedeman', 'https://www.emag.ro/search/perne+paleti+antracit', 'DEFERRED until after PS6 #124 rehab'),
        ],
    },
    {
        'sheet': '09_Appliances_SmartTech',
        'short': 'Appliances & Smart Tech',
        'title': '9. Appliances (Essential Move-In), Kitchen Sink/Faucet & Optional Smart Tech',
        'bucket': 'Appliances & Tech',
        'note': 'Phase 2 = Day-1 living essentials (WashTower + built-in kitchen pack). Phase 3 Optional Tech = track eMAG/Altex promo sales after moving in.',
        'items': [
            ('LG WashTower WT1210BBF (Integrated 12 kg Wash / 10 kg Dry)', 'Monolithic 60×66×165.5 cm washer + heat-pump dryer tower w/ central control panel — fits structural hallway niche!', 'Phase 2 - Move-In', 1, 'unit', 7499, 'eMAG', 'https://www.emag.ro/masina-de-spalat-rufe-cu-uscator-lg-spalare-12-kg-uscare-10-kg-1400-rpm-steam-turbowash-360-clasa-a-c-negru-negru-wt1210bbf/pd/DZHWM1YBM/', 'Track eMAG/Altex promos (~7,499–7,999 RON)'),
            ('Built-In Fridge-Freezer — Bosch Series 4 LowFrost/NoFrost', 'Integrated 177 cm built-in fridge-freezer combi w/ VitaFresh drawers inside Shaker tall tower', 'Phase 2 - Move-In', 1, 'unit', 3199, 'Altex', 'https://altex.ro/aparate-frigorifice-incorporabile/cpl/filtru/brand-3334/bosch/', 'Fits standard 60 cm tall kitchen column'),
            ('Built-In Multifunction Oven — Bosch Series 4 Black Glass', 'Electric built-in oven w/ 3D Hotair, EcoClean/Pyrolytic & sleek black glass facade', 'Phase 2 - Move-In', 1, 'unit', 1899, 'Altex', 'https://altex.ro/cuptoare-incorporabile/cpl/filtru/brand-3334/bosch/', 'Flush black glass matches matte-black hardware'),
            ('Built-In 60 cm Induction Hob — Bosch Series 4 4-Zone Touch', '4-zone PowerBoost induction cooktop (dedicated 3×6 mm² circuit included in Tab 05)', 'Phase 2 - Move-In', 1, 'unit', 1699, 'Altex', 'https://altex.ro/plite-incorporabile/cpl/filtru/brand-3334/bosch/', 'Fast, flush black glass surface'),
            ('Built-In 60 cm Dishwasher — Bosch Series 4 (13–14 Sets, SMV)', 'Fully integrated 60 cm dishwasher w/ AquaStop & silent EcoSilence Drive', 'Phase 2 - Move-In', 1, 'unit', 2499, 'Altex', 'https://altex.ro/masini-spalat-vase-electrocasnice/cpl/filtru/brand-3334/bosch/', 'Hidden behind Shaker cashmere door front'),
            ('Kitchen Range Hood — 60 cm Angled Matte-Black Glass', 'High-suction 600+ m³/h angled black glass / telescopic built-in hood', 'Phase 2 - Move-In', 1, 'unit', 1150, 'Altex', 'https://altex.ro/hote-incorporabile/cpl/', 'Vents cleanly above induction hob'),
            ('Kitchen Black Granite Sink (Livinox H300) + Black Faucet + Bin', 'Livinox H300 Nero 79×50 cm composite granite sink (790) + Grohe/Ferro black swan-neck faucet (380) + siphon & pull-out bin (220)', 'Phase 2 - Move-In', 1, 'set', 1390, 'Dedeman', 'https://www.dedeman.ro/ro/chiuveta-bucatarie-compozit-granit-livinox-h300-nero-neagra-cuva-stanga/-dreapta-79-x-50-cm/p/3032085', 'Faucet: dedeman.ro/p/3048987 or p/3050236'),
            ("Countertop Espresso Machine — De'Longhi Magnifica S", 'Automatic bean-to-cup espresso machine ECAM 22.112.B (Kitchen coffee corner in 3D render)', 'Phase 2 - Move-In', 1, 'unit', 1449, 'eMAG', 'https://www.emag.ro/espressoare/brand/delonghi/c', 'Exact black automatic espresso machine in render'),
            ('Robot Vacuum & Mop Station — Roborock Qrevo Edge / Master', 'LiDAR robot vacuum + spinning mops + auto-empty dustbag & clean/dirty water dock (36×46×56 cm)', 'Phase 3 - Optional Tech', 1, 'unit', 4599, 'Altex', 'https://altex.ro/aspirator-robot-roborock-qrevo-edge-t-qrevoedget-0-25l-autonomie-max-180-min-functie-mop-lidar-alb/cpd/QREVOEDGET/', 'Dedicated hallway dock + relocated side outlet'),
            ('Automatic Cat Litter Box (Petkit PuraMax 2) + Smart Feeder/Fountain', 'Self-cleaning smart litter box (1,759 RON) + automatic dry feeder & filtered water fountain (540 RON)', 'Phase 3 - Optional Tech', 1, 'set', 2299, 'Altex / eMAG', 'https://altex.ro/litiere/cpl/filtru/brand-3334/petkit/', 'Fits Room 9 backlit alcove & kitchen hall wall'),
            ('Cordless Stick Vacuum — Dyson V12 Slim Detect (Pantry Dock)', 'Lightweight cordless laser stick vacuum wall-mounted on dedicated Pantry Room 8 charging outlet', 'Phase 3 - Optional Tech', 1, 'unit', 2399, 'eMAG', 'https://www.emag.ro/aspiratoare/brand/dyson/c', 'Budget alt: Bosch Unlimited 7 (~999 RON)'),
            ('Living Room 77" Cinema TV — LG OLED evo 77C5ELB (195 cm)', '4K 144Hz OLED evo Cinema TV mounted flush on walnut TV slat wall (172×98 cm)', 'Phase 3 - Optional Tech', 1, 'unit', 9999, 'Altex', 'https://altex.ro/televizor-oled-evo-smart-lg-77c5elb-ultra-hd-4k-hdr-195cm/cpd/OLED77C5ELB/', '0 RON if reusing existing TV initially'),
            ('Master Bedroom 55" TV — LG OLED evo 55C5ELB (139 cm)', '4K OLED evo TV wall-mounted facing Master Bed (center 148 cm high, 124×71 cm)', 'Phase 3 - Optional Tech', 1, 'unit', 4699, 'Altex', 'https://altex.ro/televizor-oled-evo-smart-lg-55c5elb-ultra-hd-4k-hdr-139cm/cpd/OLED55C5ELB/', '0 RON if reusing existing TV initially'),
            ('Wi-Fi 7 PCVR & 2.5G LAN Networking Kit', '2× Wi-Fi 7 Tri-Band Mesh Routers (Meta Quest 3 PCVR) + 8-port 2.5G managed switch (Office 3 hub)', 'Phase 3 - Optional Tech', 1, 'set', 3900, 'eMAG', 'https://www.emag.ro/search/router+wifi+7', 'Connects all 9× Phase 1 Cat6A wall ports'),
        ],
    },
    {
        'sheet': '10_Owned_Office_Ref',
        'short': 'Owned Office Gear (Ref)',
        'title': '10. Already-Owned Office Gear & Deferred 42U Rack (Full From-Scratch Reference)',
        'bucket': 'Already Owned (Ref)',
        'note': 'Included so you have 100% of every real Romanian product & link visible in the 3D model! Counted in "100% From-Scratch Total" and EXCLUDED from your actual renovation cash outlay.',
        'items': [
            ('2× Matte-Black Office Desks — JYSK STAUNING 80×160 cm', 'Exact SKU 3601336 matte-black desks in My Office (3) & Fiancée Office (4) — promo 350 / reg 599 RON', 'Already Owned (Ref)', 2, 'pcs', 599, 'JYSK RO', 'https://jysk.ro/birou/birouri/birou-stauning-80x160-negru?article=3601336', 'Exact URL from bedroom3/4 furniture.json'),
            ('Office 3 Ergonomic Mesh Chair w/ Headrest (Black)', 'Tall-user ergonomic mesh office chair supporting 190 cm / 130 kg comfortably', 'Already Owned (Ref)', 1, 'pc', 1200, 'eMAG', 'https://www.emag.ro/search/scaun+ergonomic+mesh+negru', 'Already owned — 0 RON cash outlay'),
            ('Office 3 Gaming/Workstation Desktop PC (i5-14400F / RTX 5060)', 'Exact full-tower RGB glass PC from bedroom3-extras/furniture.json', 'Already Owned (Ref)', 1, 'pc', 5800, 'eMAG', 'https://www.emag.ro/sistem-desktop-pc-gaming-a-powered-by-msi-cu-procesor-intelr-coretm-i5-14400f-pana-la-4-7ghz-16gb-ddr4-1tb-ssd-msi-geforce-rtxtm-5060-8g-shadow-2x-oc-8gb-gddr7-no-os-black-emag-lynx04intel-14400f5060-/pd/D6PX6Y7BM/', 'Exact URL & price from furniture.json'),
            ('2× Samsung Odyssey G5 34" Curved UWQHD 165 Hz Monitors', 'Exact LC34G55TWWRXEN 34" 1000R ultrawide monitors (Office 3 & Office 4)', 'Already Owned (Ref)', 2, 'pcs', 1264, 'eMAG', 'https://www.emag.ro/monitor-gaming-curbat-led-va-samsung-odyssey-34-wqhd-165hz-1ms-hdr10-1000r-free-sync-premium-display-port-hdmi-lc34g55twwrxen/pd/DSV19TMBM/', 'Exact URL & price from furniture.json'),
            ('Office 3 Peripherals (Redragon K530 + Logitech G502 + HyperX + Pad)', 'Redragon Draconic K530 (160) + Logitech G502 Hero (200) + HyperX Cloud Alpha (250) + LUVLU RGB Pad (63)', 'Already Owned (Ref)', 1, 'set', 673, 'eMAG', 'https://www.emag.ro/mouse-gaming-logitech-g502-hero-25-600-dpi-negru-910-005470/pd/D077JCBBM/', 'Exact SKUs from bedroom3-extras/furniture.json'),
            ('Office 4 Mobile Filing Cabinet — Vinsetto 924-056V80BK (80×40×66)', 'Black 2-drawer + 2-open-shelf office cabinet on locking casters beside Fiancée desk', 'Already Owned (Ref)', 1, 'pc', 549, 'eMAG', 'https://www.emag.ro/dulap-pentru-birou-vinsetto-pal-2-sertare-2-rafturi-deschise-80x40x66cm-negru-924-056v80bk/pd/DF7P0LYBM/', 'Exact model 924-056V80BK from 3D model'),
            ('Office 4 Aluminum Laptop + Ergonomic Stand + Wireless Peripherals', 'Reference replacement value for Fiancée Office laptop workstation', 'Already Owned (Ref)', 1, 'set', 4500, 'eMAG', 'https://www.emag.ro/laptopuri/c', 'Already owned — 0 RON cash outlay'),
            ('Office 3 42U 19" Glass-Door Server Rack + UPS + Airsoft Pegboard', '42U glass-door network rack, UPS & backlit tactical pegboard wall (owned/deferred separately)', 'Already Owned (Ref)', 1, 'lot', 3500, 'eMAG', 'https://www.emag.ro/search/rack+server+42u', 'Already owned / separate homelab budget'),
        ],
    },
]


def load_electrical_coords():
    """Extract live exact coordinates of all sockets & switches from apartament3d.html."""
    txt = (ROOT / '3d' / 'apartament3d.html').read_text(encoding='utf-8')
    idx = txt.index('{"H":')
    data, _ = json.JSONDecoder().raw_decode(txt, idx)

    def guess_room(x, y):
        if x < 3.45:
            return 'Long Balcony (14)'
        if x < 5.20 and y > 9.40:
            return 'Small Balcony (13)'
        if y > 13.00 and x < 8.80:
            return 'Master Bedroom (2)'
        if y > 13.80 and x >= 8.80:
            return 'Large Bathroom (6)'
        if y > 12.90 and x >= 9.40:
            return 'Laundry Niche (12)'
        if y >= 9.40:
            return 'Living Room (1)'
        if y >= 6.80 and x < 7.20:
            return 'Kitchen (5)'
        if y >= 8.20 and x >= 9.00:
            return 'Walk-In Pantry (8)'
        if y >= 3.55 and x < 7.20:
            return 'My Office (3)'
        if y < 3.55 and x < 7.20:
            return "Fiancée's Office (4)"
        if y < 2.50 and x >= 7.20:
            return 'Small Bathroom (7)'
        if 2.55 <= y <= 3.45 and x >= 8.30:
            return 'Hallway Cubby (9)'
        return 'Hallway / Entry (11)'

    def facing(nx, ny):
        if nx > 0.5:
            return 'West wall (facing East)'
        if nx < -0.5:
            return 'East wall (facing West)'
        if ny > 0.5:
            return 'South wall (facing North)'
        return 'North wall (facing South)'

    rows = []
    for idx_s, sw in enumerate(data['switches'], 1):
        x, y, nx, ny = sw[0], sw[1], sw[2], sw[3]
        h = sw[4] if len(sw) > 4 else 1.05
        kind = 'Master Bedside Switch (2-Gang Black + LED)' if (len(sw) > 5 and sw[5] == 'master') else 'Wall Light Switch'
        rows.append((f'SW-{idx_s:02d}', kind, guess_room(x, y), round(x * 100), round(y * 100), round(h * 100), facing(nx, ny)))
    for idx_o, sk in enumerate(data['sockets'], 1):
        x, y, nx, ny, h = sk
        note = 'High AC Power Outlet' if h >= 2.0 else ('Counter / Vanity / Table Height' if h >= 0.80 else ('Bedside / Sofa Height' if h >= 0.45 else 'Standard Low Outlet'))
        rows.append((f'OUT-{idx_o:02d}', note, guess_room(x, y), round(x * 100), round(y * 100), round(h * 100), facing(nx, ny)))
    return rows


def compute_totals():
    phase_order = [
        'Phase 1 - Shell',
        'Phase 2 - Move-In',
        'Phase 3 - Post Move-In',
        'Phase 3 - Optional Tech',
        'Deferred (2028+ PS6)',
        'Already Owned (Ref)',
    ]
    phase_ron = {p: 0.0 for p in phase_order}
    cat_ron = []
    total_items = 0
    for cat in CATEGORIES:
        s = 0.0
        for item in cat['items']:
            _, _, ph, qty, _, unit_ron, _, _, _ = item
            line = round(qty * unit_ron)
            s += line
            phase_ron[ph] += line
            total_items += 1
        cat_ron.append((cat, s))
    return phase_order, phase_ron, cat_ron, total_items


def build_excel(elec_rows):
    wb = openpyxl.Workbook()
    f_title = Font(name='Calibri', size=15, bold=True, color='FFFFFF')
    f_sub = Font(name='Calibri', size=10, italic=True, color='E4D3C6')
    f_hdr = Font(name='Calibri', size=10, bold=True, color='FFFFFF')
    f_sec = Font(name='Calibri', size=11, bold=True, color='1B1F26')
    f_body = Font(name='Calibri', size=10, color='1F242D')
    f_bold = Font(name='Calibri', size=10, bold=True, color='1B1F26')
    f_note = Font(name='Calibri', size=9, italic=True, color='5A4A3F')
    f_link = Font(name='Calibri', size=9, underline='single', color='1155CC')
    f_tot = Font(name='Calibri', size=11, bold=True, color='FFFFFF')

    fill_dark = PatternFill('solid', fgColor='1B1F26')
    fill_oak = PatternFill('solid', fgColor='6D5A4B')
    fill_cash = PatternFill('solid', fgColor='F3EAE3')
    fill_zebra = PatternFill('solid', fgColor='F9F7F5')
    fill_white = PatternFill('solid', fgColor='FFFFFF')
    fill_green = PatternFill('solid', fgColor='E3F4EA')
    fill_amber = PatternFill('solid', fgColor='FEF3DC')
    fill_blue = PatternFill('solid', fgColor='E6F0FA')
    fill_grey = PatternFill('solid', fgColor='ECEEF1')
    fill_owned = PatternFill('solid', fgColor='EFEAF6')

    thin = Side(border_style='thin', color='D5CFC8')
    med = Side(border_style='medium', color='6D5A4B')
    b_cell = Border(left=thin, right=thin, top=thin, bottom=thin)
    b_tot = Border(top=med, bottom=med, left=thin, right=thin)

    EUR_FMT = '€#,##0'
    RON_FMT = '#,##0" RON"'

    # ------------------------------------------------------------------
    # TAB 0: EXECUTIVE SUMMARY & CASHFLOW DASHBOARD
    # ------------------------------------------------------------------
    ws0 = wb.active
    ws0.title = '00_Summary_Cashflow'
    ws0.views.sheetView[0].showGridLines = True

    ws0.merge_cells('A1:I1')
    ws0['A1'] = 'APARTAMENT 3D — CALEA CRÂNGAȘI NR. 21, BL. 12, AP. 25 (84 m²) — MASTER ROMANIAN BOM & BUDGET'
    ws0['A1'].font = f_title; ws0['A1'].fill = fill_dark; ws0['A1'].alignment = Alignment(horizontal='left', vertical='center', indent=1)
    ws0.row_dimensions[1].height = 30

    ws0.merge_cells('A2:I2')
    ws0['A2'] = '100% Itemized Real Romanian Retail Prices (Dedeman, Leroy Merlin, Romstal, IKEA RO, eMAG, Altex, JYSK, Verman) + Clickable Links + Family Labor Rate'
    ws0['A2'].font = f_sub; ws0['A2'].fill = fill_dark; ws0['A2'].alignment = Alignment(horizontal='left', vertical='center', indent=1)
    ws0.row_dimensions[2].height = 20

    params = [
        ('EUR / RON Exchange Rate (Editable):', EUR_RATE, '0.00', 'Real Liquid Renovation Pool (EUR):', 41200, EUR_FMT),
        ('Upfront Cash Post-Closing (EUR):', 35500, EUR_FMT, 'Uncle Quoted Core (Labor+Mat+Furn):', 40000, EUR_FMT),
        ('Nico Savings During Closing/Reno (EUR):', 5700, EUR_FMT, 'Open Bucharest Market Labor Uplift:', 5500, EUR_FMT),
    ]
    for r_idx, (l1, v1, fmt1, l2, v2, fmt2) in enumerate(params, 4):
        ws0.merge_cells(start_row=r_idx, start_column=1, end_row=r_idx, end_column=2)
        ws0.cell(r_idx, 1, l1).font = f_bold; ws0.cell(r_idx, 1).fill = fill_cash
        c1 = ws0.cell(r_idx, 3, v1); c1.font = f_bold; c1.number_format = fmt1; c1.fill = fill_amber
        ws0.merge_cells(start_row=r_idx, start_column=5, end_row=r_idx, end_column=7)
        ws0.cell(r_idx, 5, l2).font = f_bold; ws0.cell(r_idx, 5).fill = fill_cash
        c2 = ws0.cell(r_idx, 8, v2); c2.font = f_bold; c2.number_format = fmt2; c2.fill = fill_green
        for col in (1, 2, 3, 5, 6, 7, 8):
            ws0.cell(r_idx, col).border = b_cell
        ws0.row_dimensions[r_idx].height = 20

    ws0.merge_cells('A8:I8')
    ws0['A8'] = 'CATEGORY ROLLUP (LIVE DYNAMIC LINKS TO ALL 10 BOM TABS)'
    ws0['A8'].font = f_sec; ws0['A8'].fill = fill_cash
    ws0.row_dimensions[8].height = 22

    sum_hdrs = ['Category Tab', 'Cost Bucket', 'Items', 'Total (RON)', 'Total (EUR)', 'Actual Paid (RON)', 'Variance (RON)', 'Share %', 'Notes']
    for col, h in enumerate(sum_hdrs, 1):
        c = ws0.cell(9, col, h)
        c.font = f_hdr; c.fill = fill_oak; c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True); c.border = b_cell
    ws0.row_dimensions[9].height = 24

    cat_total_rows = {cat['sheet']: 6 + len(cat['items']) for cat in CATEGORIES}
    tot_r = 10 + len(CATEGORIES)

    r = 10
    for idx_c, cat in enumerate(CATEGORIES):
        sh = cat['sheet']
        tr = cat_total_rows[sh]
        fill = fill_owned if sh == '10_Owned_Office_Ref' else (fill_zebra if idx_c % 2 else fill_white)
        ws0.cell(r, 1, cat['short']).font = f_bold
        ws0.cell(r, 2, cat['bucket']).font = f_body
        ws0.cell(r, 3, len(cat['items'])).font = f_body
        ws0.cell(r, 4, f"='{sh}'!G{tr}").number_format = RON_FMT
        ws0.cell(r, 5, f"='{sh}'!H{tr}").number_format = EUR_FMT
        ws0.cell(r, 6, f"='{sh}'!I{tr}").number_format = RON_FMT
        ws0.cell(r, 7, f"=F{r}-D{r}").number_format = RON_FMT
        ws0.cell(r, 8, f"=D{r}/$D${tot_r}").number_format = '0.0%'
        ws0.cell(r, 9, cat['note'][:94] + ('…' if len(cat['note']) > 94 else '')).font = f_note
        for col in range(1, 10):
            c = ws0.cell(r, col)
            c.fill = fill; c.border = b_cell
            if col in (3, 4, 5, 6, 7, 8):
                c.alignment = Alignment(horizontal='right', vertical='center')
        ws0.row_dimensions[r].height = 20
        r += 1

    # Grand Total 100% From-Scratch (Tabs 01..10)
    ws0.cell(tot_r, 1, '100% FROM-SCRATCH GRAND TOTAL (ALL 10 TABS)').font = f_tot
    ws0.cell(tot_r, 2, 'Everything in 3D').font = f_tot
    ws0.cell(tot_r, 3, f'=SUM(C10:C{tot_r-1})').font = f_tot
    ws0.cell(tot_r, 4, f'=SUM(D10:D{tot_r-1})').number_format = RON_FMT
    ws0.cell(tot_r, 5, f'=SUM(E10:E{tot_r-1})').number_format = EUR_FMT
    ws0.cell(tot_r, 6, f'=SUM(F10:F{tot_r-1})').number_format = RON_FMT
    ws0.cell(tot_r, 7, f'=SUM(G10:G{tot_r-1})').number_format = RON_FMT
    ws0.cell(tot_r, 8, 1.0).number_format = '0.0%'
    ws0.cell(tot_r, 9, 'Every pipe, cable, tile, appliance, furniture & owned office gear!').font = f_sub
    for col in range(1, 10):
        c = ws0.cell(tot_r, col)
        c.fill = fill_dark; c.border = b_tot
        if col in (3, 4, 5, 6, 7, 8):
            c.font = f_tot; c.alignment = Alignment(horizontal='right', vertical='center')
    ws0.row_dimensions[tot_r].height = 24

    # Section B: Phase-by-Phase Cash-Flow Rollup (Dynamic SUMIF across all 10 tabs!)
    pr0 = tot_r + 2
    ws0.merge_cells(f'A{pr0}:I{pr0}')
    ws0[f'A{pr0}'] = 'PHASED CASH-FLOW BREAKDOWN (DYNAMIC SUMIF ACROSS ALL 10 TABS)'
    ws0[f'A{pr0}'].font = f_sec; ws0[f'A{pr0}'].fill = fill_cash
    ws0.row_dimensions[pr0].height = 22

    ph_hdrs = ['Execution Phase', 'Funding Source', 'Items', 'Total (RON)', 'Total (EUR)', 'Actual Paid (RON)', 'Share %', 'Cash Fit', 'What Gets Built']
    for col, h in enumerate(ph_hdrs, 1):
        c = ws0.cell(pr0 + 1, col, h)
        c.font = f_hdr; c.fill = fill_oak; c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True); c.border = b_cell
    ws0.row_dimensions[pr0 + 1].height = 24

    phases_meta = [
        ('Phase 1 - Shell', 'Upfront Cash (€35.5k)', fill_green, 'Demolition, walls, floors, 2 baths, 7 doors + armored door, rewire, Cat6A, heating, AC pre-pipe'),
        ('Phase 2 - Move-In', 'Remaining Cash + €5.7k', fill_green, 'Custom Shaker kitchen, Bosch built-in pack, LG WashTower, Master bed/PAX, Living BÅRSLÖV/rug'),
        ('Phase 3 - Post Move-In', 'Monthly Income (Zero Debt)', fill_blue, 'Spring 3× Gree ACs, Entryway coat closet, Room 9 cubby, Living console/dining, Pantry, Office decor'),
        ('Phase 3 - Optional Tech', 'eMAG / Altex Promos', fill_amber, 'Roborock Qrevo, Petkit PuraMax 2, Dyson V12, LG 77"+55" OLEDs, Wi-Fi 7 PCVR gear'),
        ('Deferred (2028+ PS6)', 'After Sector 6 #124 Rehab', fill_grey, 'Both balcony termopane, IKEA RUNNEN decking & balcony lounge furniture'),
        ('Already Owned (Ref)', '€0 Out-of-Pocket', fill_owned, 'Existing JYSK STAUNING desks, PC, 2× Odyssey 34", chairs, Vinsetto, laptop & 42U rack'),
    ]

    def sumif_all(phase_name, col_l):
        parts = [f"SUMIF('{c['sheet']}'!$C$6:$C${cat_total_rows[c['sheet']]-1},\"{phase_name}\",'{c['sheet']}'!${col_l}$6:${col_l}${cat_total_rows[c['sheet']]-1})" for c in CATEGORIES]
        return '=' + '+'.join(parts)

    def countif_all(phase_name):
        parts = [f"COUNTIF('{c['sheet']}'!$C$6:$C${cat_total_rows[c['sheet']]-1},\"{phase_name}\")" for c in CATEGORIES]
        return '=' + '+'.join(parts)

    pr = pr0 + 2
    p1_row = pr
    for ph_name, fund, pfill, desc in phases_meta:
        ws0.cell(pr, 1, ph_name).font = f_bold
        ws0.cell(pr, 2, fund).font = f_body
        ws0.cell(pr, 3, countif_all(ph_name)).font = f_body
        ws0.cell(pr, 4, sumif_all(ph_name, 'G')).number_format = RON_FMT
        ws0.cell(pr, 5, sumif_all(ph_name, 'H')).number_format = EUR_FMT
        ws0.cell(pr, 6, sumif_all(ph_name, 'I')).number_format = RON_FMT
        ws0.cell(pr, 7, f'=D{pr}/$D${tot_r}').number_format = '0.0%'
        ws0.cell(pr, 8, 'Core Cash' if 'Phase 1' in ph_name or 'Phase 2' in ph_name else ('Already Owned' if 'Owned' in ph_name else 'Later / Promo')).font = f_body
        ws0.cell(pr, 9, desc).font = f_note
        for col in range(1, 10):
            ws0.cell(pr, col).fill = pfill; ws0.cell(pr, col).border = b_cell
            if col in (3, 4, 5, 6, 7):
                ws0.cell(pr, col).alignment = Alignment(horizontal='right', vertical='center')
        ws0.row_dimensions[pr].height = 21
        pr += 1

    # Key Executive Subtotals
    mi_r = pr
    ws0.cell(mi_r, 1, 'MOVE-IN READY TOTAL (PHASE 1 + PHASE 2)').font = f_tot
    ws0.cell(mi_r, 2, 'vs. €41,200 Cash Pool').font = f_tot
    ws0.cell(mi_r, 3, f'=C{p1_row}+C{p1_row+1}').font = f_tot
    ws0.cell(mi_r, 4, f'=D{p1_row}+D{p1_row+1}').number_format = RON_FMT
    ws0.cell(mi_r, 5, f'=E{p1_row}+E{p1_row+1}').number_format = EUR_FMT
    ws0.cell(mi_r, 6, f'=F{p1_row}+F{p1_row+1}').number_format = RON_FMT
    ws0.cell(mi_r, 7, f'=D{mi_r}/$D${tot_r}').number_format = '0.0%'
    ws0.cell(mi_r, 8, f'=$H$4-E{mi_r}').number_format = '+€#,##0;-€#,##0;€0'
    ws0.cell(mi_r, 9, 'Before uncle 12–18% B2B depot discounts (saves ~€2,500–€3,500!)').font = f_sub
    for col in range(1, 10):
        c = ws0.cell(mi_r, col)
        c.fill = fill_dark; c.border = b_tot
        if col in (3, 4, 5, 6, 7, 8):
            c.font = f_tot; c.alignment = Alignment(horizontal='right', vertical='center')
    ws0.row_dimensions[mi_r].height = 24

    net_r = mi_r + 1
    ws0.cell(net_r, 1, 'TOTAL NEW OUT-OF-POCKET (PHASES 1 + 2 + 3 + TECH, NO OWNED/PS6)').font = f_bold
    ws0.cell(net_r, 2, 'Complete Apartment New').font = f_bold
    ws0.cell(net_r, 3, f'=SUM(C{p1_row}:C{p1_row+3})').font = f_bold
    ws0.cell(net_r, 4, f'=SUM(D{p1_row}:D{p1_row+3})').number_format = RON_FMT
    ws0.cell(net_r, 5, f'=SUM(E{p1_row}:E{p1_row+3})').number_format = EUR_FMT
    ws0.cell(net_r, 6, f'=SUM(F{p1_row}:F{p1_row+3})').number_format = RON_FMT
    ws0.cell(net_r, 7, f'=D{net_r}/$D${tot_r}').number_format = '0.0%'
    ws0.cell(net_r, 8, 'Excl. PS6 & Owned').font = f_bold
    ws0.cell(net_r, 9, 'Every new pipe, tile, cabinet, AC, OLED & smart device').font = f_note
    for col in range(1, 10):
        c = ws0.cell(net_r, col)
        c.fill = fill_cash; c.border = b_cell
        if col in (3, 4, 5, 6, 7):
            c.font = f_bold; c.alignment = Alignment(horizontal='right', vertical='center')
    ws0.row_dimensions[net_r].height = 22

    widths0 = [42, 22, 8, 16, 14, 16, 15, 14, 50]
    for i, w in enumerate(widths0, 1):
        ws0.column_dimensions[get_column_letter(i)].width = w
    ws0.freeze_panes = 'A10'
    ws0.page_setup.orientation = ws0.ORIENTATION_LANDSCAPE
    ws0.page_setup.fitToWidth = 1; ws0.page_setup.fitToHeight = 0; ws0.sheet_properties.pageSetUpPr.fitToPage = True

    # ------------------------------------------------------------------
    # TABS 1–10: DETAILED ROMANIAN BOM WORKSHEETS (WITH CLICKABLE LINKS!)
    # ------------------------------------------------------------------
    cat_hdrs = [
        'Item / Scope', 'Exact Romanian Product / Model Spec', 'Phase',
        'Qty', 'Unit', 'Unit Price (RON)', 'Total (RON)', 'Total (EUR)',
        'Actual Paid (RON)', 'Romanian Store Link', 'Notes / 3D Placement'
    ]
    cat_widths = [34, 46, 21, 7, 8, 14, 15, 13, 15, 22, 34]

    for cat in CATEGORIES:
        ws = wb.create_sheet(cat['sheet'])
        ws.merge_cells('A1:K1')
        ws['A1'] = cat['title']
        ws['A1'].font = f_title; ws['A1'].fill = fill_dark; ws['A1'].alignment = Alignment(horizontal='left', vertical='center', indent=1)
        ws.row_dimensions[1].height = 28

        ws.merge_cells('A2:K2')
        ws['A2'] = f"Bucket: {cat['bucket']}  |  {cat['note']}"
        ws['A2'].font = f_sub; ws['A2'].fill = fill_dark; ws['A2'].alignment = Alignment(horizontal='left', vertical='center', indent=1)
        ws.row_dimensions[2].height = 20

        ws.row_dimensions[3].height = 7
        ws.merge_cells('A4:K4')
        ws['A4'] = 'Click Column J links to open Romanian store pages directly. Enter real receipts in Column I ("Actual Paid RON") to track live variance on Tab 00!'
        ws['A4'].font = f_note; ws['A4'].fill = fill_cash
        ws.row_dimensions[4].height = 18

        for col, h in enumerate(cat_hdrs, 1):
            c = ws.cell(5, col, h)
            c.font = f_hdr; c.fill = fill_oak; c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True); c.border = b_cell
        ws.row_dimensions[5].height = 24

        row = 6
        for idx_i, (name, spec, phase, qty, unit, unit_ron, retailer, url, notes) in enumerate(cat['items']):
            fill = fill_owned if 'Owned' in phase else (fill_grey if 'Deferred' in phase else (fill_amber if 'Optional' in phase else (fill_zebra if idx_i % 2 else fill_white)))
            ws.cell(row, 1, name).font = f_bold
            ws.cell(row, 2, spec).font = f_body
            ws.cell(row, 3, phase).font = f_body
            ws.cell(row, 4, qty).font = f_body
            ws.cell(row, 5, unit).font = f_body
            ws.cell(row, 6, unit_ron).number_format = RON_FMT
            ws.cell(row, 7, f'=ROUND(D{row}*F{row},0)').number_format = RON_FMT
            ws.cell(row, 8, f"=G{row}/'00_Summary_Cashflow'!$C$4").number_format = EUR_FMT
            ws.cell(row, 9, 0).number_format = RON_FMT
            c_link = ws.cell(row, 10, retailer)
            if url:
                c_link.hyperlink = url
                c_link.font = f_link
            else:
                c_link.font = f_note
            ws.cell(row, 11, notes).font = f_note
            for col in range(1, 12):
                c = ws.cell(row, col)
                c.fill = fill; c.border = b_cell
                if col in (1, 2, 11):
                    c.alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)
                elif col in (3, 4, 5, 10):
                    c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
                else:
                    c.alignment = Alignment(horizontal='right', vertical='center')
            ws.row_dimensions[row].height = 30
            row += 1

        ws.cell(row, 1, f'SUBTOTAL — {cat["short"].upper()}').font = f_tot
        ws.cell(row, 7, f'=SUM(G6:G{row-1})').number_format = RON_FMT
        ws.cell(row, 8, f'=SUM(H6:H{row-1})').number_format = EUR_FMT
        ws.cell(row, 9, f'=SUM(I6:I{row-1})').number_format = RON_FMT
        for col in range(1, 12):
            c = ws.cell(row, col)
            c.fill = fill_dark; c.border = b_tot
            if col in (7, 8, 9):
                c.font = f_tot; c.alignment = Alignment(horizontal='right', vertical='center')
        ws.row_dimensions[row].height = 24

        for i, w in enumerate(cat_widths, 1):
            ws.column_dimensions[get_column_letter(i)].width = w
        ws.freeze_panes = 'A6'
        ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
        ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 0; ws.sheet_properties.pageSetUpPr.fitToPage = True

    # ------------------------------------------------------------------
    # TAB 11: CONTRACTOR ELECTRICAL COORDINATE SHEET (LIVE FROM 3D MODEL!)
    # ------------------------------------------------------------------
    wse = wb.create_sheet('11_Outlet_Switch_Coords')
    wse.merge_cells('A1:G1')
    wse['A1'] = f'ELECTRICIAN PRINT-OUT — ALL {len(elec_rows)} OUTLETS & SWITCHES (EXACT 3D MODEL COORDINATES)'
    wse['A1'].font = f_title; wse['A1'].fill = fill_dark; wse['A1'].alignment = Alignment(horizontal='left', vertical='center', indent=1)
    wse.row_dimensions[1].height = 28

    wse.merge_cells('A2:G2')
    wse['A2'] = 'Hand directly to electrician! Plan coordinates (cm) match plan.dxf & apartament3d.html. Height = center above finished floor.'
    wse['A2'].font = f_sub; wse['A2'].fill = fill_dark; wse['A2'].alignment = Alignment(horizontal='left', vertical='center', indent=1)
    wse.row_dimensions[2].height = 20

    ehdrs = ['Code', 'Type / Purpose', 'Room', 'Plan X (cm)', 'Plan Y (cm)', 'Height (cm)', 'Wall & Orientation']
    for col, h in enumerate(ehdrs, 1):
        c = wse.cell(4, col, h)
        c.font = f_hdr; c.fill = fill_oak; c.alignment = Alignment(horizontal='center', vertical='center'); c.border = b_cell
    wse.row_dimensions[4].height = 22

    for idx_e, erow in enumerate(elec_rows, 5):
        is_master = 'Master' in erow[1]
        fill = fill_amber if is_master else (fill_zebra if idx_e % 2 else fill_white)
        for col, val in enumerate(erow, 1):
            c = wse.cell(idx_e, col, val)
            c.font = f_bold if (col == 1 or is_master) else f_body
            c.fill = fill; c.border = b_cell
            c.alignment = Alignment(horizontal='center' if col in (1, 4, 5, 6) else 'left', vertical='center')
        wse.row_dimensions[idx_e].height = 19

    for i, w in enumerate([10, 38, 22, 13, 13, 13, 28], 1):
        wse.column_dimensions[get_column_letter(i)].width = w
    wse.freeze_panes = 'A5'
    wse.page_setup.orientation = wse.ORIENTATION_LANDSCAPE
    wse.page_setup.fitToWidth = 1; wse.page_setup.fitToHeight = 0; wse.sheet_properties.pageSetUpPr.fitToPage = True

    wb.save(XLSX_PATH)
    print(f'SAVED EXCEL: {XLSX_PATH} ({XLSX_PATH.stat().st_size // 1024} KB, {len(wb.sheetnames)} tabs)')


def img_b64(rel_path):
    p = ROOT / rel_path
    if not p.exists():
        return ''
    return 'data:image/jpeg;base64,' + base64.b64encode(p.read_bytes()).decode('ascii')


def build_pdf(elec_rows):
    phase_order, phase_ron, cat_ron, total_items = compute_totals()
    p1 = phase_ron['Phase 1 - Shell']
    p2 = phase_ron['Phase 2 - Move-In']
    p3 = phase_ron['Phase 3 - Post Move-In']
    opt = phase_ron['Phase 3 - Optional Tech']
    dfd = phase_ron['Deferred (2028+ PS6)']
    own = phase_ron['Already Owned (Ref)']

    move_in_ron = p1 + p2
    new_all_ron = p1 + p2 + p3 + opt
    full_reno_ron = new_all_ron + dfd
    scratch_ron = full_reno_ron + own

    room_counts = {}
    for code, kind, room, x, y, h, wall in elec_rows:
        rc = room_counts.setdefault(room, {'outlets': 0, 'switches': 0, 'master': 0})
        if code.startswith('OUT'):
            rc['outlets'] += 1
        elif 'Master' in kind:
            rc['master'] += 1
        else:
            rc['switches'] += 1

    hero_img = img_b64('renders_photoreal/01_living_sofa_tv.jpg')
    kit_img = img_b64('renders_photoreal/04_kitchen_L_overview.jpg')
    bath_img = img_b64('renders_photoreal/14_large_bath_full.jpg')
    sbath_img = img_b64('renders_photoreal/16_small_bath_ultra.jpg')

    cat_tables_html = []
    for cat, c_ron in cat_ron:
        rows_html = []
        for name, spec, phase, qty, unit, unit_ron, retailer, url, notes in cat['items']:
            line_ron = round(qty * unit_ron)
            line_eur = line_ron / EUR_RATE
            badge_cls = 'b-p1' if 'Phase 1' in phase else ('b-p2' if 'Phase 2' in phase else ('b-p3' if 'Post Move' in phase else ('b-opt' if 'Optional' in phase else ('b-own' if 'Owned' in phase else 'b-def'))))
            qty_str = f'{qty:g} {unit}'
            link_html = f'<a href="{html_lib.escape(url)}" target="_blank">{html_lib.escape(retailer)} ↗</a>' if url else f'<span class="muted">{html_lib.escape(retailer)}</span>'
            rows_html.append(
                f'<tr>'
                f'<td><strong>{html_lib.escape(name)}</strong><div class="spec">{html_lib.escape(spec)}</div></td>'
                f'<td><span class="badge {badge_cls}">{html_lib.escape(phase.replace("Phase ", "P"))}</span></td>'
                f'<td class="num">{qty_str}</td>'
                f'<td class="num">{int(round(unit_ron)):,}</td>'
                f'<td class="num"><strong>{int(line_ron):,} RON</strong><div class="spec">€{int(round(line_eur)):,}</div></td>'
                f'<td class="lnk">{link_html}</td>'
                f'</tr>'
            )
        cat_tables_html.append(f'''
        <section class="cat-block">
          <div class="cat-hdr">
            <div>
              <h2>{html_lib.escape(cat['title'])}</h2>
              <p class="cat-sub">{html_lib.escape(cat['note'])}</p>
            </div>
            <div class="cat-tot">{int(c_ron):,} RON<span>€{int(round(c_ron / EUR_RATE)):,}</span></div>
          </div>
          <table>
            <thead><tr><th style="width:45%">Item &amp; Exact Romanian Spec</th><th style="width:13%">Phase</th><th class="num" style="width:9%">Qty</th><th class="num" style="width:9%">Unit RON</th><th class="num" style="width:12%">Total</th><th style="width:12%">RO Link</th></tr></thead>
            <tbody>{"".join(rows_html)}</tbody>
          </table>
        </section>
        ''')

    elec_room_rows = ''.join(
        f'<tr><td><strong>{html_lib.escape(rm)}</strong></td><td class="num">{v["outlets"]}</td><td class="num">{v["switches"]}</td><td class="num">{v["master"] if v["master"] else "—"}</td></tr>'
        for rm, v in sorted(room_counts.items())
    )

    html_doc = f'''<!doctype html>
<html lang="en">
<head>
<meta charset="utf-8">
<title>Calea Crângași Ap. 25 — Master Romanian BOM &amp; Cost Calculation (2026)</title>
<style>
  @page {{ size: A4; margin: 12mm 11mm 13mm 11mm; }}
  * {{ box-sizing: border-box; }}
  body {{ margin: 0; font: 8.8pt/1.36 "Segoe UI", system-ui, -apple-system, sans-serif; color: #1f242d; background: #fff; -webkit-print-color-adjust: exact; print-color-adjust: exact; }}
  a {{ color: #1155cc; text-decoration: none; font-weight: 600; }}
  .cover-banner {{ background: #1b1f26; color: #fff; border-radius: 10px; overflow: hidden; margin-bottom: 12px; display: grid; grid-template-columns: 1.3fr 1fr; }}
  .cover-left {{ padding: 16px 18px; display: flex; flex-direction: column; justify-content: center; }}
  .eyebrow {{ font-size: 7.3pt; text-transform: uppercase; letter-spacing: .12em; color: #d4b89e; font-weight: 700; margin-bottom: 4px; }}
  h1 {{ margin: 0 0 6px; font-size: 16.5pt; line-height: 1.15; letter-spacing: -.02em; }}
  .cover-sub {{ margin: 0; font-size: 8.2pt; color: #d2ccc4; }}
  .cover-img {{ width: 100%; height: 100%; object-fit: cover; display: block; min-height: 142px; }}
  .kpis {{ display: grid; grid-template-columns: repeat(4, 1fr); gap: 8px; margin-bottom: 12px; }}
  .kpi {{ background: #f6f1ec; border: 1px solid #dfd3c8; border-radius: 8px; padding: 8px 10px; }}
  .kpi.dark {{ background: #1b1f26; border-color: #1b1f26; color: #fff; }}
  .kpi.green {{ background: #e8f5ee; border-color: #b7dfc7; }}
  .kpi-lbl {{ font-size: 6.9pt; text-transform: uppercase; letter-spacing: .04em; opacity: .78; font-weight: 700; }}
  .kpi-val {{ font-size: 12.2pt; font-weight: 800; margin: 2px 0; }}
  .kpi-sub {{ font-size: 7.2pt; opacity: .82; }}
  .photo-strip {{ display: grid; grid-template-columns: repeat(3, 1fr); gap: 8px; margin-bottom: 12px; }}
  .photo-card {{ border-radius: 7px; overflow: hidden; border: 1px solid #ddd6ce; background: #faf8f6; }}
  .photo-card img {{ width: 100%; height: 105px; object-fit: cover; object-position: center 60%; display: block; }}
  .photo-card span {{ display: block; padding: 4px 7px; font-size: 7.2pt; font-weight: 600; color: #4a3e35; }}
  h2 {{ margin: 0 0 2px; font-size: 10.5pt; color: #1b1f26; }}
  h3 {{ margin: 8px 0 4px; font-size: 9.5pt; color: #5b493c; text-transform: uppercase; letter-spacing: .04em; }}
  .box {{ border: 1px solid #ddd3ca; border-radius: 8px; padding: 9px 11px; margin-bottom: 10px; background: #fcfaf8; break-inside: avoid; }}
  .box.warn {{ background: #fff8eb; border-color: #e6c68a; }}
  .box ul {{ margin: 4px 0 0; padding-left: 15px; }}
  .box li {{ margin-bottom: 2.5px; font-size: 8.1pt; }}
  table {{ width: 100%; border-collapse: collapse; margin-bottom: 6px; font-size: 7.8pt; }}
  th {{ background: #6d5a4b; color: #fff; text-align: left; padding: 4.5px 5px; font-weight: 650; font-size: 7.3pt; }}
  td {{ padding: 4px 5px; border-bottom: 1px solid #e7e1db; vertical-align: top; }}
  tr:nth-child(even) td {{ background: #faf8f6; }}
  tr.tot-row td {{ background: #1b1f26 !important; color: #fff; font-weight: 700; border: 0; padding: 5.5px; }}
  tr.sub-row td {{ background: #f3eae3 !important; color: #1b1f26; font-weight: 700; padding: 5px; }}
  .num {{ text-align: right; white-space: nowrap; font-variant-numeric: tabular-nums; }}
  .lnk {{ text-align: center; white-space: nowrap; font-size: 7.3pt; }}
  .muted {{ color: #6d665f; }}
  .spec {{ font-size: 7pt; color: #5c5752; margin-top: 1px; }}
  .badge {{ display: inline-block; padding: 1.5px 5px; border-radius: 99px; font-size: 6.5pt; font-weight: 700; white-space: nowrap; }}
  .b-p1 {{ background: #dff2e7; color: #155c35; }}
  .b-p2 {{ background: #e3effa; color: #1b4b7a; }}
  .b-p3 {{ background: #efe8f8; color: #4c2d7c; }}
  .b-opt {{ background: #fef0d3; color: #8a5600; }}
  .b-def {{ background: #e8eaee; color: #4b5260; }}
  .b-own {{ background: #ece5f5; color: #5b3b8c; }}
  .cat-block {{ margin-bottom: 11px; }}
  .cat-hdr {{ display: flex; justify-content: space-between; align-items: flex-end; gap: 10px; border-bottom: 2px solid #6d5a4b; padding-bottom: 3px; margin-bottom: 4px; break-after: avoid; }}
  .cat-sub {{ margin: 0; font-size: 7.4pt; color: #5b524a; }}
  .cat-tot {{ text-align: right; font-weight: 800; font-size: 10pt; color: #1b1f26; white-space: nowrap; }}
  .cat-tot span {{ display: block; font-size: 7.3pt; font-weight: 600; color: #6d5a4b; }}
  .page-break {{ page-break-before: always; break-before: page; }}
  .grid2 {{ display: grid; grid-template-columns: 1.1fr 1fr; gap: 10px; }}
</style>
</head>
<body>
  <div class="cover-banner">
    <div class="cover-left">
      <div class="eyebrow">100% Itemized Romanian Product BOM &amp; Real Cost Calculation (2026)</div>
      <h1>Calea Crângași nr. 21, Bl. 12, Ap. 25</h1>
      <p class="cover-sub">84 m² Total (77.58 m² Usable) · {total_items} Line Items w/ Direct Romanian Retailer Links (Dedeman, Romstal, IKEA RO, eMAG, Altex, JYSK, Verman) · 1 EUR = 5.00 RON</p>
    </div>
    <img class="cover-img" src="{hero_img}" alt="Living Room DSLR Render">
  </div>

  <div class="kpis">
    <div class="kpi green">
      <div class="kpi-lbl">Move-In Ready (P1 + P2)</div>
      <div class="kpi-val">{int(move_in_ron):,} RON</div>
      <div class="kpi-sub">€{int(round(move_in_ron/EUR_RATE)):,} retail (~€{int(round((move_in_ron-14000)/EUR_RATE)):,} w/ B2B!)</div>
    </div>
    <div class="kpi">
      <div class="kpi-lbl">Full New Apt (P1–P3 + Tech)</div>
      <div class="kpi-val">{int(new_all_ron):,} RON</div>
      <div class="kpi-sub">€{int(round(new_all_ron/EUR_RATE)):,} (excl. PS6 &amp; owned)</div>
    </div>
    <div class="kpi">
      <div class="kpi-lbl">With Balconies (PS6 2028+)</div>
      <div class="kpi-val">{int(full_reno_ron):,} RON</div>
      <div class="kpi-sub">€{int(round(full_reno_ron/EUR_RATE)):,} incl. termopan + decks</div>
    </div>
    <div class="kpi dark">
      <div class="kpi-lbl">100% From-Scratch Total</div>
      <div class="kpi-val">{int(scratch_ron):,} RON</div>
      <div class="kpi-sub">€{int(round(scratch_ron/EUR_RATE)):,} incl. owned office gear</div>
    </div>
  </div>

  <div class="photo-strip">
    <div class="photo-card"><img src="{kit_img}" alt="Kitchen"><span>Custom Shaker Kitchen &amp; Boiler Tower</span></div>
    <div class="photo-card"><img src="{bath_img}" alt="Large Bath"><span>Large Bath — 228 cm Shower &amp; Soaking Tub</span></div>
    <div class="photo-card"><img src="{sbath_img}" alt="Small Bath"><span>Small Bath — 90° Folding Glass &amp; 242 cm Rain Head</span></div>
  </div>

  <h3>1. Complete Phased Cost Summary (Real Romanian Retail Prices + Family Labor Rate)</h3>
  <table>
    <thead>
      <tr><th>Execution Phase</th><th>Funding / Scope</th><th class="num">Total (RON)</th><th class="num">Total (EUR)</th><th class="num">% of Scratch</th></tr>
    </thead>
    <tbody>
      <tr><td><strong>Phase 1 — Turnkey Shell, Heating, Baths, Doors, Electrical &amp; Cat6A</strong></td><td>Upfront Cash (€35.5k)</td><td class="num"><strong>{int(p1):,} RON</strong></td><td class="num"><strong>€{int(round(p1/EUR_RATE)):,}</strong></td><td class="num muted">{p1/scratch_ron*100:.1f}%</td></tr>
      <tr><td><strong>Phase 2 — Move-In Core (Shaker Kitchen, Bosch Pack, WashTower, Bed, PAX, Sofa)</strong></td><td>Remaining Cash + €5.7k Savings</td><td class="num"><strong>{int(p2):,} RON</strong></td><td class="num"><strong>€{int(round(p2/EUR_RATE)):,}</strong></td><td class="num muted">{p2/scratch_ron*100:.1f}%</td></tr>
      <tr class="tot-row"><td>MOVE-IN READY SUBTOTAL (PHASE 1 + PHASE 2 — RETAIL PRICES)</td><td>With uncle 12–18% B2B depot discount: ~€{int(round((move_in_ron-14000)/EUR_RATE)):,}</td><td class="num">{int(move_in_ron):,} RON</td><td class="num">€{int(round(move_in_ron/EUR_RATE)):,}</td><td class="num">{move_in_ron/scratch_ron*100:.1f}%</td></tr>
      <tr><td><strong>Phase 3 — Spring 3× Gree ACs, Entry Closet, Room 9 Cubby, Consoles &amp; Decor</strong></td><td>Post-Move-In Monthly Surplus</td><td class="num">{int(p3):,} RON</td><td class="num">€{int(round(p3/EUR_RATE)):,}</td><td class="num muted">{p3/scratch_ron*100:.1f}%</td></tr>
      <tr><td><strong>Phase 3 — Optional Smart Tech &amp; Cinema OLEDs (Roborock, Petkit, Dyson, 77"+55")</strong></td><td>eMAG / Altex Promo Hunting</td><td class="num">{int(opt):,} RON</td><td class="num">€{int(round(opt/EUR_RATE)):,}</td><td class="num muted">{opt/scratch_ron*100:.1f}%</td></tr>
      <tr class="sub-row"><td>TOTAL NEW OUT-OF-POCKET (ALL NEW RENOVATION + FURNITURE + TECH)</td><td>Excludes Deferred Balconies &amp; Owned Office Gear</td><td class="num">{int(new_all_ron):,} RON</td><td class="num">€{int(round(new_all_ron/EUR_RATE)):,}</td><td class="num">{new_all_ron/scratch_ron*100:.1f}%</td></tr>
      <tr><td><strong>Deferred (2028+ After PS6 #124 Rehab) — 2× Balcony Termopan, RUNNEN &amp; Lounges</strong></td><td>Wait for Sector 6 Facade Crew</td><td class="num">{int(dfd):,} RON</td><td class="num">€{int(round(dfd/EUR_RATE)):,}</td><td class="num muted">{dfd/scratch_ron*100:.1f}%</td></tr>
      <tr><td><strong>Already Owned Office Gear &amp; 42U Rack (Reference Value)</strong></td><td>€0 Actual Cash Required</td><td class="num">{int(own):,} RON</td><td class="num">€{int(round(own/EUR_RATE)):,}</td><td class="num muted">{own/scratch_ron*100:.1f}%</td></tr>
      <tr class="tot-row"><td>100% FROM-SCRATCH GRAND TOTAL (EVERY SINGLE ITEM IN 3D MODEL)</td><td>Open Bucharest market labor (no uncle/Nini): +~27,500 RON (+€5,500)</td><td class="num">{int(scratch_ron):,} RON</td><td class="num">€{int(round(scratch_ron/EUR_RATE)):,}</td><td class="num">100.0%</td></tr>
    </tbody>
  </table>

  <div class="grid2">
    <div class="box warn">
      <h2>Key Cost Notes &amp; Labor Comparison</h2>
      <ul>
        <li><strong>Family Rate vs. Open Bucharest Market:</strong> Uncle's crew (~50,250 RON / €10,050) + Nini/Vali heating (2,550 RON / €510) save <strong>~27,500–35,000 RON (€5,500–€7,000)</strong> compared to hiring a standard Bucharest turnkey firm.</li>
        <li><strong>Uncle's B2B Depot Discount (12–18%):</strong> Applying B2B trade pricing on ~95,000 RON of Dedeman/Romstal materials trims another <strong>~12,000–16,000 RON (€2,400–€3,200)</strong> off Phase 1+2, bringing real Move-In cash right inside your €41,200 pool!</li>
        <li><strong>Zero Structural Compromise:</strong> Thin CN68 self-leveling screed (no 8.5t heavy screed on Et. 7), no interior wall polystyrene, no deep horizontal RC chases, +50 cm AC &amp; +20 cm flue slack for PS6 #124.</li>
      </ul>
    </div>
    <div class="box">
      <h2>Electrician Summary ({len(elec_rows)} Exact Points)</h2>
      <table>
        <thead><tr><th>Room</th><th class="num">Outlets</th><th class="num">Switches</th><th class="num">Master</th></tr></thead>
        <tbody>{elec_room_rows}</tbody>
      </table>
    </div>
  </div>

  <div class="page-break"></div>
  <h3 style="margin-top:0">2. Complete 10-Category Romanian Bill of Materials (Clickable Store Links)</h3>
  {"".join(cat_tables_html)}
</body>
</html>'''

    HTML_PATH.write_text(html_doc, encoding='utf-8')
    with sync_playwright() as p:
        browser = p.chromium.launch(channel='chrome', headless=True)
        page = browser.new_page(viewport={'width': 1100, 'height': 1550})
        page.goto(HTML_PATH.resolve().as_uri(), wait_until='load', timeout=60000)
        page.pdf(
            path=str(PDF_PATH),
            format='A4',
            print_background=True,
            display_header_footer=True,
            header_template='<div></div>',
            footer_template='<div style="width:100%;font-size:8px;color:#7a726a;font-family:Segoe UI,sans-serif;display:flex;justify-content:space-between;padding:0 11mm;"><span>Calea Crângași Ap. 25 — 100% Itemized Romanian BOM &amp; Cost Spec (2026)</span><span>Page <span class="pageNumber"></span> of <span class="totalPages"></span></span></div>',
            margin={'top': '11mm', 'bottom': '13mm', 'left': '10mm', 'right': '10mm'},
        )
        browser.close()
    HTML_PATH.unlink(missing_ok=True)
    print(f'SAVED PDF:   {PDF_PATH} ({PDF_PATH.stat().st_size // 1024} KB)')
    print('=== EXACT PYTHON-VERIFIED TOTALS ===')
    for ph in phase_order:
        v = phase_ron[ph]
        print(f'  {ph:<28s}: {int(v):>9,} RON  |  EUR {int(round(v/EUR_RATE)):>7,}')
    print(f'  {"MOVE-IN (P1+P2)":<28s}: {int(move_in_ron):>9,} RON  |  EUR {int(round(move_in_ron/EUR_RATE)):>7,}')
    print(f'  {"ALL NEW (P1+P2+P3+TECH)":<28s}: {int(new_all_ron):>9,} RON  |  EUR {int(round(new_all_ron/EUR_RATE)):>7,}')
    print(f'  {"WITH PS6 BALCONIES":<28s}: {int(full_reno_ron):>9,} RON  |  EUR {int(round(full_reno_ron/EUR_RATE)):>7,}')
    print(f'  {"100% FROM-SCRATCH TOTAL":<28s}: {int(scratch_ron):>9,} RON  |  EUR {int(round(scratch_ron/EUR_RATE)):>7,}')
    print(f'  TOTAL LINE ITEMS: {total_items}')


def export_markdown_bom(md_path: Path):
    phase_order, phase_ron, cat_ron, total_items = compute_totals()
    p1 = phase_ron['Phase 1 - Shell']
    p2 = phase_ron['Phase 2 - Move-In']
    p3 = phase_ron['Phase 3 - Post Move-In']
    opt = phase_ron['Phase 3 - Optional Tech']
    dfd = phase_ron['Deferred (2028+ PS6)']
    own = phase_ron['Already Owned (Ref)']
    move_in_ron = p1 + p2
    new_all_ron = p1 + p2 + p3 + opt
    full_reno_ron = new_all_ron + dfd
    scratch_ron = full_reno_ron + own

    lines = [
        '# Calea Crângași Ap. 25 (84 m²) — 100% Complete Romanian Bill of Materials & Cost Calculation (2026)',
        '',
        '> [!IMPORTANT]',
        f'> Every single pipe, copper cable meter, breaker, flush Schuko outlet, switch, drywall sheet, plaster/glet bag, tile, door, radiator, AC unit, bathroom fixture, custom carpenter cabinet, IKEA/eMAG furniture piece, appliance, lighting fixture, and office item visible in the **3D model** and **Canon EOS R5 DSLR renders** is itemized below with **real 2026 Romanian retail prices (1 EUR = 5.00 RON)** and **direct clickable Romanian store links** (`Dedeman`, `Leroy Merlin`, `Romstal`, `IKEA RO`, `eMAG`, `Altex`, `JYSK RO`, `Verman/Porta`).',
        '',
        '## Executive Cost Rollup (Python-Verified Exact Math)',
        '',
        '| Scope / Budget Tier | Total (RON) | Total (EUR) | What Is Included |',
        '|---|---:|---:|---|',
        f'| **Phase 1 — Turnkey Shell, Heating, Baths, Doors, Electrical & Cat6A** | **{int(p1):,} RON** | **€{int(round(p1/EUR_RATE)):,}** | Full gut demolition, uncle labor, walls/slats, SPC herringbone, tiles, 2 baths, 7+1 doors, copper rewire, 59 outlets, 14 switches, Cat6A, 30 kW boiler, 8 radiators, ANRE gas, AC pre-pipe |',
        f'| **Phase 2 — Move-In Core Essentials** | **{int(p2):,} RON** | **€{int(round(p2/EUR_RATE)):,}** | Custom L-shaped Shaker kitchen + fold-down table, full Bosch built-in pack, granite sink/faucet, espresso machine, LG WashTower, Master PAX+AULI & bouclé bed, Living IKEA BÅRSLÖV & TVERSTED rug |',
        f'| **MOVE-IN READY SUBTOTAL (Phase 1 + Phase 2 — Retail)** | **{int(move_in_ron):,} RON** | **€{int(round(move_in_ron/EUR_RATE)):,}** | *With uncle 12–18% B2B depot discount (~14,000 RON saved): **~{int(move_in_ron-14000):,} RON (~€{int(round((move_in_ron-14000)/EUR_RATE)):,})** — right inside your €41,200 cash pool!* |',
        f'| **Phase 3 — Post-Move-In (Spring ACs, Hallway Closets, Consoles & Decor)** | {int(p3):,} RON | €{int(round(p3/EUR_RATE)):,} | 3× Gree Inverter ACs + mount, Entryway coat closet, Room 9 cat/shoe cubby, Living console/dining table, Master dresser, Pantry BOAXEL, Office 3/4 decor |',
        f'| **Phase 3 — Optional Smart Tech & Cinema OLEDs** | {int(opt):,} RON | €{int(round(opt/EUR_RATE)):,} | Roborock Qrevo Edge, Petkit PuraMax 2 + feeder/fountain, Dyson V12, LG OLED 77" + 55", Wi-Fi 7 PCVR gear |',
        f'| **TOTAL NEW OUT-OF-POCKET (Everything New, Excl. PS6 & Owned)** | **{int(new_all_ron):,} RON** | **€{int(round(new_all_ron/EUR_RATE)):,}** | Full apartment finished 100% identically to renders (without redoing balconies early or re-buying your office gear) |',
        f'| **Deferred (2028+ After Sector 6 #124 Thermal Rehab)** | {int(dfd):,} RON | €{int(round(dfd/EUR_RATE)):,} | Both balcony PVC termopane (`15 m²`), IKEA RUNNEN acacia decking (`14 packs`), balcony lounge sofas & lights |',
        f'| **Already Owned Office Gear & 42U Rack (Reference Value)** | {int(own):,} RON | €{int(round(own/EUR_RATE)):,} | 2× JYSK STAUNING desks, gaming PC, 2× Samsung Odyssey 34", peripherals, Vinsetto cabinet, laptop, ergonomic chair, 42U rack |',
        f'| **100% FROM-SCRATCH GRAND TOTAL (Every Single Item in 3D Model)** | **{int(scratch_ron):,} RON** | **€{int(round(scratch_ron/EUR_RATE)):,}** | **Family labor rate** (`52,800 RON` Uncle + Nini/Vali). *If hiring open Bucharest turnkey market labor instead: add ~`27,500 RON` (`+€5,500`) → **{int(scratch_ron+27500):,} RON (€{int(round((scratch_ron+27500)/EUR_RATE)):,})**.* |',
        '',
        '## Category Summary',
        '',
        '| # | Category | Items | Total (RON) | Total (EUR) |',
        '|---:|---|---:|---:|---:|',
    ]
    for idx_c, (cat, c_ron) in enumerate(cat_ron, 1):
        lines.append(f'| {idx_c:02d} | **{cat["short"]}** | {len(cat["items"])} | {int(c_ron):,} RON | €{int(round(c_ron/EUR_RATE)):,} |')
    lines.append(f'| — | **TOTAL ({total_items} Line Items)** | **{total_items}** | **{int(scratch_ron):,} RON** | **€{int(round(scratch_ron/EUR_RATE)):,}** |')
    lines.append('')
    lines.append('---')
    lines.append('')

    for cat, c_ron in cat_ron:
        lines.append(f'## {cat["title"]}')
        lines.append(f'> {cat["note"]} **Category Subtotal: {int(c_ron):,} RON (€{int(round(c_ron/EUR_RATE)):,})**')
        lines.append('')
        lines.append('| Item | Exact Romanian Product / Spec | Phase | Qty | Unit RON | Total RON | Total EUR | Romanian Link |')
        lines.append('|---|---|---|---:|---:|---:|---:|---|')
        for name, spec, phase, qty, unit, unit_ron, retailer, url, notes in cat['items']:
            line_ron = round(qty * unit_ron)
            line_eur = round(line_ron / EUR_RATE)
            link_md = f'[{retailer}]({url})' if url else retailer
            lines.append(f'| **{name}** | {spec} | {phase} | {qty:g} {unit} | {int(round(unit_ron)):,} | **{int(line_ron):,}** | €{int(line_eur):,} | {link_md} |')
        lines.append('')

    md_path.write_text('\n'.join(lines), encoding='utf-8')
    print(f'SAVED MD SCRATCH: {md_path}')


if __name__ == '__main__':
    elec_rows = load_electrical_coords()
    build_excel(elec_rows)
    build_pdf(elec_rows)
    export_markdown_bom(OUT_DIR / 'ROMANIAN_MASTER_BOM.md')
