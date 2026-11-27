#!/usr/bin/env python3
"""Generate the comprehensive multi-tab Excel workbook (.xlsx) and print-ready executive PDF (.pdf)
for the Calea Crângași nr. 21, Bl. 12, Et. 7, Ap. 25 (84 m²) apartment renovation budget."""
import base64
import html as html_lib
import json
import os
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
# MASTER DATA — Single Source of Truth for BOTH Excel & PDF (100% synced!)
# Each category has:
#   sheet_name, title, subtitle, note, items:
#   (item_name, spec_brand_store, phase, qty, unit, eur_low, eur_high, status_notes)
# Phases:
#   "Phase 1 - Shell"          (Turnkey shell, heating, doors, baths, rough-in)
#   "Phase 2 - Move-In"        (Kitchen, built-in appliances, WashTower, bed, wardrobe, sofa)
#   "Phase 3 - Post Move-In"   (Spring AC, hallway closets, consoles, non-owned office decor)
#   "Phase 3 - Optional Tech"  (Robot vac, cat tech, stick vac, OLED TVs, networking)
#   "Deferred (2028+ PS6)"     (Balconies after Sector 6 #124 thermal rehab / 42U rack)
# ==============================================================================
CATEGORIES = [
    {
        'sheet': '01_Labor_Demolition',
        'short': 'Labor & Demolition',
        'title': '1. Labor (Manoperă) & Demolition — Fiancée\'s Uncle Crew',
        'uncle_bucket': 'Labor',
        'note': 'Uncle quoted €8,500–€10,000 for 2 workers × 6–8 weeks (~25–30% below Bucharest turnkey market of €12k–€16k). Clarify rubble dump fees & door hanging upfront.',
        'items': [
            ('Full Gut Demolition & Stripping (de la placă)', 'Remove 1980s lambriu, wooden hall closets, masonry arch, old tiles, parquet, old doors, ~200–250 bags', 'Phase 1 - Shell', 1, 'lump', 1200, 1500, 'Included in uncle\'s €8.5k–10k quote'),
            ('Wall Straightening, Glet & Paint Labor (~295 m²)', 'Primer, 2–3 coats glet, sanding, 2 coats matte cashmere & olive-sage washable paint, drywall soffits/niches', 'Phase 1 - Shell', 295, 'm²', 2400, 2800, 'Included in uncle\'s quote; NO interior wall polystyrene!'),
            ('Floor Prep, Waterproofing & Tiling (2 Baths + Kitchen)', 'Thin self-leveling screed (NO 5–7 cm heavy screed on Et. 7!), 2-bath waterproofing, 60×60 rectified tile + SPC herringbone', 'Phase 1 - Shell', 1, 'lump', 2200, 2600, 'Included in uncle\'s quote'),
            ('Electrical & Cat6A Rough-In / Trim Labor', 'Full aluminum→copper rewire, 36–48M panel, 59 outlets, 2 bedside Master Switches, 9× Cat6A star runs to Office 3', 'Phase 1 - Shell', 1, 'lump', 1400, 1600, 'Included in uncle\'s quote; NO deep horizontal chases in RC walls'),
            ('Plumbing Rough-In & Bathroom Fixture Install', '2 bathrooms + kitchen + laundry niche piping, tub/shower/vanity/WC installation (call block plumber for main ghenă riser!)', 'Phase 1 - Shell', 1, 'lump', 1000, 1100, 'Included in uncle\'s quote; block plumber handles main riser'),
            ('Interior / Sliding Door Mounting & Slats (Riflaje)', 'Mount 5 hinged Porta Doors + 2 top-hung sliding tracks + walnut acoustic wall slats across 4 rooms', 'Phase 1 - Shell', 1, 'lump', 300, 400, 'Confirm included in uncle\'s €8.5k–10k (else ~€450)'),
            ('Rubble Dump Fees / Haul-Away (Evacuare Moloz)', '200–250 debris bags; free if uncle\'s dubă hauls, otherwise ~3–4 dump van trips in Sector 6', 'Phase 1 - Shell', 1, 'est.', 0, 500, 'Verify w/ uncle before Day 1'),
        ],
    },
    {
        'sheet': '02_Walls_Ceilings_Slats',
        'short': 'Walls, Ceilings & Slats',
        'title': '2. Walls, Ceilings, Drywall, Paint, Acoustic Slats & Mirrors',
        'uncle_bucket': 'Materials',
        'note': 'Prices reflect uncle\'s 12–20% B2B construction depot discounts + free van transport (dubă). Total surface ~295 m² (77.6 m² ceilings + 218 m² net walls).',
        'items': [
            ('Plaster, Glet, Corner Beads & Primer (~295 m²)', 'Knauf MP75 / Ceresit CT126 + CT127 finish glet, fiberglass mesh, primer, masking & consumables (Dedeman/B2B)', 'Phase 1 - Shell', 295, 'm²', 1200, 1550, 'B2B rate; check wall plumb after stripping'),
            ('Washable Matte Paints (Cashmere, White & Olive-Sage)', 'Savana Teflon / Dulux Vinyl Matt: warm cashmere walls, matte white ceilings, olive-sage Master headboard accent', 'Phase 1 - Shell', 295, 'm²', 450, 600, '2–3 coats + primer'),
            ('Drywall Soffits, Niches & Curtain Pockets (Rigips)', 'Moisture-resistant green drywall for Large/Small Bath LED niches, Master PAX ceiling soffit, hidden curtain pelmets & pipe boxing', 'Phase 1 - Shell', 1, 'lot', 550, 750, 'Metal profiles + green/standard boards + tape'),
            ('Acoustic Dark Walnut Wall Slats (Riflaje — 4 Zones)', 'Living TV wall slats, Master Bedroom dual headboard slats, Entryway dark-walnut slats, Fiancée\'s Office desk slats (Dedeman/Hornbach)', 'Phase 1 - Shell', 1, 'lot', 550, 800, 'Pre-finished walnut/oak MDF acoustic felt panels'),
            ('Backlit Architectural Mirrors (Entryway & Office 4)', 'Full-height backlit capsule mirror (Entryway) + backlit arched mirror (Fiancée\'s Office — can shift to Phase 3 if needed)', 'Phase 1 - Shell', 2, 'pcs', 350, 500, '24V warm perimeter LED halo'),
        ],
    },
    {
        'sheet': '03_Floors_Tiles',
        'short': 'Floors & Ceramic Tiles',
        'title': '3. Floors (SPC Herringbone), Screed, Waterproofing & Porcelain Tiles',
        'uncle_bucket': 'Materials',
        'note': 'Continuous waterproof SPC Click Herringbone across Living, Master, 2 Offices, Hol 11 & Oficiu 12 (~61 m² net / 68 m² gross). Large Bath floor kept 100% bare tile (NO carpets!).',
        'items': [
            ('Thin Self-Leveling Screed (Șapă Autonivelantă)', 'Ceresit CN69 / Mapei Ultraplan (~65 m² thin leveling coat — avoids 8.5-ton dead load of heavy screed on Et. 7!)', 'Phase 1 - Shell', 65, 'm²', 650, 850, 'Verify floor flatness after stripping parquet'),
            ('Waterproofing & Premium Flex Tile Adhesives', 'Mapei Mapelastic / Ceresit CL51 + sealing tape (2 wet rooms) + CM16/CM17 flex adhesive + epoxy/flex grout', 'Phase 1 - Shell', 1, 'lot', 450, 650, 'Essential for Et. 7 leak protection'),
            ('SPC Click Herringbone Oak Flooring (~68 m² gross)', '6–7 mm waterproof SPC Herringbone satin oak w/ integrated IXPE underlay (Leroy Merlin/Dedeman/B2B, ~100–130 RON/m²)', 'Phase 1 - Shell', 68, 'm²', 1350, 1700, '100% waterproof for hallway & kitchen threshold'),
            ('Matching Baseboards, Profiles & Transitions', 'Waterproof duropolymer / MDF matte-white or oak baseboards (~75 lm) + matte-black aluminum tile transitions', 'Phase 1 - Shell', 75, 'lm', 200, 280, 'Matches herringbone floor cleanly'),
            ('60×60 Rectified Cream-Travertine Porcelain (~54 m²)', 'Dedeman / Leroy Merlin rectified 60×60 cream-travertine tiles (39 m² bath walls + 15 m² bath/kitchen floors w/ 15% waste)', 'Phase 1 - Shell', 54, 'm²', 850, 1150, 'Large Bath, Small Bath & Kitchen'),
            ('Nero Marquina Black Marble Accent Slabs (4 m²)', '60×120 rectified veined black marble porcelain slabs behind Large Bath vanity & mirror', 'Phase 1 - Shell', 4, 'm²', 180, 260, 'Signature luxury spa focal wall'),
            ('Balcony Slatted Wood/WPC Decking Tiles (~11 m²)', 'IKEA RUNNEN acacia or Dedeman WPC interlocking tiles for Balconies 13 & 14', 'Deferred (2028+ PS6)', 11, 'm²', 320, 420, 'DEFERRED until after Sector 6 #124 thermal rehab!'),
        ],
    },
    {
        'sheet': '04_Doors_Windows',
        'short': 'Doors & Windows',
        'title': '4. Armored Entrance Door, Interior/Sliding Doors & Balcony Termopan',
        'uncle_bucket': 'Materials',
        'note': 'Living Room hall doorway stays an open portal (0 door leaf). Order Porta Doors Cașmir Mat right after final deed (4–6 week factory lead time!). Existing FE-PVC windows stay until PS6 #124 rehab.',
        'items': [
            ('Heavy-Duty Matte-Black Armored Entrance Door', 'Maco U2/Shield or Setum/Mega Door matte black/anthracite steel, Class 2–3, bronze/inox inlays, dual locks, peephole + mount', 'Phase 1 - Shell', 1, 'set', 750, 950, 'High-security stylish black armored finish'),
            ('5× Hinged Matte-Cashmere Interior Doors', 'Porta Doors Uni Color / Porta Line Cașmir Mat w/ adjustable wall frames & matte-black magnetic handles (Master, 2 Offices, Big Bath, Pantry)', 'Phase 1 - Shell', 5, 'sets', 1600, 2000, 'Order early (4–6 wk lead time); B2B ~1,600 RON/set'),
            ('2× Top-Hung Cashmere Sliding Doors on Black Tracks', 'Kitchen hallway sliding door + Small Bath sliding door mounted INSIDE 11.5 cm north recess (frees Room 9 cubby!)', 'Phase 1 - Shell', 2, 'sets', 740, 920, 'Matte cashmere leaf + matte-black rail hardware'),
            ('PVC Termopan Balcony Enclosure (2 Balconies, ~15 m²)', 'Salamander Streamline / Rehau Synego white 5–7 chamber single-row glazing + top beam (ONLY if replacing later)', 'Deferred (2028+ PS6)', 15, 'm²', 2600, 3500, 'DEFERRED — Bl. 12 is #124/1129 in PS6 rehab queue!'),
        ],
    },
    {
        'sheet': '05_Electrical_Cat6A_Lights',
        'short': 'Electrical, Cat6A & Lights',
        'title': '5. Electrical Rewire (59 Outlets + Bedside Master Switches), Cat6A & Lighting',
        'uncle_bucket': 'Materials',
        'note': 'Replaces 1985 aluminum wiring completely. Includes 9× Cat6A star network runs to Office 3 (Meta Quest 3 PCVR / 2.5G LAN) and dual matte-black Master Bedroom bedside Master Switches. See Tab 10 for exact cm coordinates!',
        'items': [
            ('Copper Cables (CYY-F), Copex & Junction Boxes', 'Full apartment copper rewire: 3×2.5 mm² sockets, 3×1.5 mm² lights, 4–6 mm² induction hob, dedicated circuits for both offices, ACs, boiler, WashTower', 'Phase 1 - Shell', 1, 'lot', 750, 950, 'Separate circuits for Office 3 & Office 4!'),
            ('36–48M Breaker Panel + Voltage Relay & Type A RCBOs', 'Schneider / Hager 36–48M flush panel, over/under-voltage relay, SPD surge arrester, Type A 30 mA RCBOs for both baths & kitchen', 'Phase 1 - Shell', 1, 'set', 450, 600, 'Critical protection for PCs, OLEDs & appliances'),
            ('59× Outlets + 11× Switches + 2× Bedside Master Switches', 'Schneider Sedna Design white outlets (~25 RON/ea) + switches + 2× matte-black double Master Switches (Master Bed) + impulse relay/contactor', 'Phase 1 - Shell', 72, 'pcs', 400, 520, 'See Tab 10 for exact X/Y/H coordinates!'),
            ('Cat6A Shielded Star Network (9 Runs, ~107 m to Office 3)', 'Dedicated copex conduits, 107 m Cat6A copper cable, RJ45 keystones & wall plates terminating at Office 3 network hub', 'Phase 1 - Shell', 9, 'runs', 180, 260, 'Zero interference — run separate from 230V AC lines'),
            ('24V COB CCT LED Strips, Aluminum Profiles & Drivers', 'Recessed warm LED lighting for TV wall, kitchen backsplash, bath niches, floating nightstand, entryway slats & Room 9 cat alcove', 'Phase 1 - Shell', 1, 'lot', 220, 320, 'MeanWell / flicker-free 24V drivers'),
            ('Chandeliers, Sconces & Ceiling Fixtures (Whole Apt)', 'Living 4-ring LED (~900 RON), Master Puff 400 feather (~750 RON), Office 4 2-ring gold (~600 RON), 2 pendants, 11 wall sconces, 2 bath flush LEDs, brass entryway sconce', 'Phase 1 - Shell', 1, 'lot', 850, 1250, 'Dedeman / Mobexpert / Somproduct / eMAG'),
        ],
    },
    {
        'sheet': '06_Plumbing_Bathrooms',
        'short': 'Plumbing & Bathrooms',
        'title': '6. Plumbing Rough-In & Both Bathrooms (Large Spa Bath + Small Bath)',
        'uncle_bucket': 'Materials',
        'note': 'Large Bath (Room 6) has zero floor carpets and adds a compact laundry consumables cabinet. Small Bath (Room 7) respects both immovable structural pillars with a folding/pivoting semi-frosted shower door.',
        'items': [
            ('Plumbing Rough-In Materials (2 Baths + Kitchen + Laundry)', 'PPR/PEX hot/cold lines, drain manifolds, shutoff valves, Geberit/Alca siphons, linear shower floor drain (Small Bath), double laundry siphon beside Debara 10 riser', 'Phase 1 - Shell', 1, 'lot', 800, 1100, 'Place laundry valves BESIDE WashTower, never behind!'),
            ('Large Bath: 170×70 Tub + Matte-Black Frameless Screen', 'Cersanit / Martplast 170×70 acrylic tub (~650 RON) + matte-black tempered glass tub screen (~900 RON)', 'Phase 1 - Shell', 1, 'set', 310, 400, 'Dedeman / Romstal'),
            ('Large Bath: Black Shower Column, Faucets & Rimless WC', 'Grohe / Ferro / Kludi matte-black shower column + basin mixer + rimless WC w/ black flush & soft-close seat + black accessories', 'Phase 1 - Shell', 1, 'set', 520, 680, 'Matte-black hardware matches door handles'),
            ('Large Bath: Floating Cashmere Vanity + Capsule Mirror', '80 cm fluted matte-cashmere floating vanity w/ black marble top & vessel basin + tall backlit capsule LED mirror', 'Phase 1 - Shell', 1, 'set', 520, 680, 'No floor rugs/mats — clean bare travertine floor'),
            ('Small Bath: Pivoting Matte-Black Frosted Shower Door', 'Custom / Dedeman matte-black framed semi-frosted pivoting shower door (fits immovable pillars!) + matte-black rain shower set', 'Phase 1 - Shell', 1, 'set', 470, 620, 'Folds flat against pillar when not in use'),
            ('Small Bath: Compact Vanity, Backlit Mirror & Classic WC', '60 cm cashmere vanity + ceramic basin + matte-black faucet + backlit LED mirror + classic floor-standing cistern WC', 'Phase 1 - Shell', 1, 'set', 520, 680, 'Clean clearance w/ inside-mounted sliding door'),
        ],
    },
    {
        'sheet': '07_Heating_AC',
        'short': 'Heating & AC (Friend)',
        'title': '7. Central Heating (Nini & Vali) & 3× Split Inverter AC Units',
        'uncle_bucket': 'Separate (Friend)',
        'note': 'NOT in uncle\'s quote — handled by uncle\'s friends Nini & Vali (250 RON/radiator + 450 RON boiler!). Pre-bury AC copper & drains in Phase 1; mount the 3 AC units in Spring (Phase 3) to protect winter cashflow.',
        'items': [
            ('Condensing Gas Boiler 28–30 kW + Coaxial Flue', 'Ariston Clas One / Genus One 30 kW or Viessmann Vitodens 050-W (30 kW ideal for 2 baths; direct exterior kitchen wall flue +15–20 cm slack for PS6!)', 'Phase 1 - Shell', 1, 'unit', 960, 1240, 'Enclosed seamlessly in NW Kitchen boiler tower'),
            ('7× Modern Radiators + Matte-Black Valves & Piping', '3× Vertical Designer (Living, Kitchen, Hallway beside entrance) + 3× Flat Panel (Master, Offices 3 & 4) + 2× Matte-Black Towel Warmers (Baths 6 & 7) + concealed PPR/PEX', 'Phase 1 - Shell', 8, 'pcs', 1040, 1360, 'Hall radiator relocated beside black entrance door'),
            ('Nini & Vali Heating Installation Labor + ISCIR PIF', 'Family/friend rate: 7 radiators × 250 RON (1,750 RON) + boiler mount (450 RON) + mandatory ISCIR startup & warranty (350 RON)', 'Phase 1 - Shell', 1, 'lot', 510, 560, 'Saves ~€1,200 vs Bucharest market!'),
            ('ANRE Gas Line (11–12 m from Hall) + RADET Disconnection', 'Mandatory ANRE firm: 11–12 m steel gas pipe + detector + solenoid valve (~3,500–4,200 RON) + Termoenergetica disconnection (~2,500–3,500 RON)', 'Phase 1 - Shell', 1, 'lot', 1200, 1540, 'If winter: use pipe-freeze/shutoff workaround'),
            ('AC Concealed Pre-Piping (3 Units — Phase 1 Rough-In)', 'Bury copper refrigerant lines + wall condensate drains during rough-in (+50 cm exterior slack for future PS6 thermal insulation!)', 'Phase 1 - Shell', 3, 'runs', 250, 350, 'Zero visible plastic trunking (canal cablu)!'),
            ('3× Split Inverter AC Units + Spring Mount (Gree/Midea)', '1× Gree Fairy/Bora 12,000 BTU (Living ~2,600 RON) + 2× Gree 9,000 BTU (Offices 3 & 4 ~2×2,200 RON) + friend mount (~1,500 RON). Daikin tier: +€900', 'Phase 3 - Post Move-In', 3, 'units', 1700, 1900, 'Buy & mount in Spring before summer heat'),
        ],
    },
    {
        'sheet': '08_Furniture_Custom_IKEA',
        'short': 'Furniture (Custom + IKEA)',
        'title': '8. Furniture BOM — Smart Hybrid (Custom Carpenter + IKEA/Retail)',
        'uncle_bucket': 'Furniture',
        'note': 'EXCLUDES owned office desks, monitors, PCs, chairs, laptop, Vinsetto cabinet, airsoft gear & deferred 42U server rack! Hybrid Egger U702 Cashmere PAL/MDF + IKEA PAX/BÅRSLÖV saves ~€4k–€5k vs boutique MDF ateliers.',
        'items': [
            ('Custom L-Shaped Shaker Kitchen (~5.5 lm) + Fold-Down Table', 'Local Bucharest carpenter: Egger Cashmere PAL/MDF înfoliat scribed around NW/SW pillars, full NW boiler tower, marble HPL top + south 120×60 fold-down table & 2 folding chairs', 'Phase 2 - Move-In', 1, 'set', 3500, 4500, 'IKEA METOD + carpenter trim is an alternate @ ~€3.5k'),
            ('Master Bedroom: 200 cm Mirrored Sliding Wardrobe', 'IKEA PAX 200×60×236 + 3× AULI mirror doors w/ drywall soffit (~6,500 RON) OR local custom 268 cm (~8,500 RON)', 'Phase 2 - Move-In', 1, 'set', 1300, 1700, 'PAX hack saves ~€1,000 w/ identical look'),
            ('Master Bedroom: 160×200 Cashmere Bouclé Bed + Mattress', 'Upholstered high-headboard cashmere bed + quality orthopedic mattress (Mobexpert / Somproduct / Tandem / IKEA)', 'Phase 2 - Move-In', 1, 'set', 1000, 1250, 'Essential for Day-1 move-in'),
            ('Master Bedroom: Modern Floating Nightstand + Lamp + Curtains', 'Floating micro-fluted matte-cashmere nightstand w/ oak top, LED strip, MagSafe pad, brass/opal mushroom dome lamp + sheer linen curtains', 'Phase 2 - Move-In', 1, 'set', 360, 460, 'Wardrobe side kept clear per design'),
            ('Living Room Core: IKEA BÅRSLÖV Sofa + TVERSTED Rug', 'IKEA BÅRSLÖV 3-seat + chaise beige (3,499 RON) + IKEA TVERSTED 200×300 beige rug (1,399 RON) + accent pillows/throw', 'Phase 2 - Move-In', 1, 'set', 980, 1100, 'Exact IKEA Romania catalog prices'),
            ('Entryway: 100×45×268 cm Full-Height Closed Coat Closet', 'Custom Egger Cashmere PAL/fluted MDF double-door wardrobe w/ tall black handles (relocated to north pillar bay)', 'Phase 3 - Post Move-In', 1, 'set', 750, 1000, 'Hides all coats & shoes cleanly'),
            ('Hallway Room 9: Full-Height Cat/Shoebox/Chemical Cubby Tower', 'Custom 86×50×266 cm unit: backlit bottom cat litter alcove + middle 3-tier fluted shoebox + locked top chemical cabinet', 'Phase 3 - Post Move-In', 1, 'set', 700, 950, 'Built flush inside freed Room 9 niche'),
            ('Living Room: TV Console, Credenza, Coffee & Folding Dining Table', '224 cm floating cashmere TV console + 110 cm fluted credenza + round oak coffee table + 144×90 drop-leaf folding dining table w/ 4 chairs', 'Phase 3 - Post Move-In', 1, 'lot', 1400, 1850, 'Mix of IKEA BESTÅ/NORDEN + local carpenter'),
            ('Master 165 cm TV Dresser + Big Bath Laundry Cabinet + Pantry', 'Master 165×44×72 cm 4-drawer charger dresser (~1,800 RON) + Big Bath 58×28×78 cm laundry cabinet (~950 RON) + Pantry IKEA BOAXEL L-shelving (~1,700 RON)', 'Phase 3 - Post Move-In', 1, 'lot', 880, 1150, 'Easy post-move-in installs'),
            ('Offices (Non-Owned Aesthetic Pieces ONLY)', 'Office 3: 156 cm charcoal/oak storage wall (IKEA BESTÅ) + rug (~600€). Office 4: deep-blue tufted sofa + side table/lamp + floating console/pouf + rug (~1,050€)', 'Phase 3 - Post Move-In', 1, 'lot', 1550, 1950, 'Desks, PCs, monitors, chairs, laptop, Vinsetto, airsoft & 42U rack EXCLUDED'),
            ('Entryway Floating Walnut Console + Jute Runner Mat', 'Rounded floating walnut console drawer across backlit mirror + woven jute-cashmere hall runner', 'Phase 3 - Post Move-In', 1, 'set', 180, 260, 'Completes luxury entryway wall'),
            ('Balconies 13 & 14 Lounge Furniture (Post-PS6 Rehab)', 'Small Living Balcony cashmere armchair & oak table + Long Balcony pallet L-lounge, cushions & string lights', 'Deferred (2028+ PS6)', 1, 'lot', 630, 930, 'DEFERRED until after PS6 #124 exterior insulation'),
        ],
    },
    {
        'sheet': '09_Appliances_SmartTech',
        'short': 'Appliances & Smart Tech',
        'title': '9. Appliances (Essential Move-In) & Optional Smart Home / Tech',
        'uncle_bucket': 'Separate',
        'note': 'Split cleanly into Phase 2 Essential Move-In Appliances (needed to cook & do laundry Day 1) vs Phase 3 Optional/Promo Tech (buy during eMAG/Altex sales after moving in!).',
        'items': [
            ('LG WashTower WT1210BBF (Integrated 60×66×165.5 cm)', 'Monolithic washer 12 kg / heat-pump dryer 10 kg — fits structural hallway laundry niche! eMAG 7,500 RON / Altex 8,700 RON', 'Phase 2 - Move-In', 1, 'unit', 1500, 1740, 'Verify valves sit beside Debara 10 riser'),
            ('Kitchen Built-In Appliance Pack (Bosch / Electrolux / Whirlpool)', 'Built-in fridge-freezer (~3,200 RON), oven (~1,800 RON), induction hob (~1,600 RON), hood (~900 RON), 60 cm dishwasher (~2,200 RON), granite sink + black faucet (~1,200 RON)', 'Phase 2 - Move-In', 1, 'pack', 2200, 3300, 'Watch eMAG / Altex bundle promos'),
            ('All-in-One Robot Vacuum & Mop Station', 'Roborock Qrevo Master or Dreame X40 Ultra (clean/dirty water tanks + auto-empty dustbag, eMAG 4,500–6,000 RON)', 'Phase 3 - Optional Tech', 1, 'unit', 900, 1200, 'Dedicated hallway corner + relocated side outlet ready!'),
            ('Automatic Cat Litter Box + Smart Feeder & Water Fountain', 'Petkit PuraMax 2 (eMAG 2,100–2,600 RON) + smart dry feeder & filtered water fountain (~550 RON)', 'Phase 3 - Optional Tech', 1, 'set', 530, 640, 'Fits Room 9 alcove & west hallway kitchen wall'),
            ('Wall-Mounted Cordless Stick Vacuum (Pantry Room 8)', 'Dyson V12 / V15 or Dreame R20 / Xiaomi G20 Max on wall charging dock', 'Phase 3 - Optional Tech', 1, 'unit', 300, 600, 'Dedicated Pantry Room 8 charging outlet ready'),
            ('2× OLED TVs (77" Living + 55" Master Bedroom)', 'LG OLED C4 77" (~9,500–11,500 RON) + LG OLED C4 55" (~4,500–5,500 RON) — €0 if reusing existing TVs!', 'Phase 3 - Optional Tech', 2, 'units', 2800, 3400, 'Optional / phase during Black Friday promos'),
            ('Wi-Fi 7 PCVR & 2.5G LAN Networking Gear', '2× ASUS ROG GS-BE18000 (Meta Quest 3 PCVR) + TP-Link TL-SG108-M2 2.5G switch (42U rack deferred separately)', 'Phase 3 - Optional Tech', 1, 'set', 700, 1100, 'Plugs into Phase 1 Cat6A hub in Office 3'),
        ],
    },
]


def load_electrical_coords():
    """Extract live exact coordinates of all 59 sockets & 11 switches from apartament3d.html."""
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


def build_excel(elec_rows):
    wb = openpyxl.Workbook()
    # Styles matching apartment palette: deep charcoal, warm cashmere, smoked oak
    f_title = Font(name='Calibri', size=16, bold=True, color='FFFFFF')
    f_sub = Font(name='Calibri', size=10, italic=True, color='E4D3C6')
    f_hdr = Font(name='Calibri', size=10, bold=True, color='FFFFFF')
    f_sec = Font(name='Calibri', size=11, bold=True, color='1B1F26')
    f_body = Font(name='Calibri', size=10, color='1F242D')
    f_bold = Font(name='Calibri', size=10, bold=True, color='1B1F26')
    f_note = Font(name='Calibri', size=9, italic=True, color='5A4A3F')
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
    ws0['A1'] = 'APARTAMENT 3D — CALEA CRÂNGAȘI NR. 21, BL. 12, ET. 7, AP. 25 (84 m²) — RENOVATION BUDGET'
    ws0['A1'].font = f_title; ws0['A1'].fill = fill_dark; ws0['A1'].alignment = Alignment(horizontal='left', vertical='center', indent=1)
    ws0.row_dimensions[1].height = 30

    ws0.merge_cells('A2:I2')
    ws0['A2'] = 'Calibrated Bucharest 2026 Family-Rate Model · Uncle Labor + B2B Discounts + Nini/Vali Heating · Excludes Owned Office Gear & 42U Rack · Balconies Deferred (PS6 #124)'
    ws0['A2'].font = f_sub; ws0['A2'].fill = fill_dark; ws0['A2'].alignment = Alignment(horizontal='left', vertical='center', indent=1)
    ws0.row_dimensions[2].height = 20

    # Key Parameters Block (Rows 4-6)
    params = [
        ('EUR / RON Exchange Rate (Editable):', EUR_RATE, '0.00', 'Real Liquid Renovation Pool (EUR):', 41200, EUR_FMT),
        ('Upfront Cash Post-Closing (EUR):', 35500, EUR_FMT, 'Uncle Quoted Core (Labor+Mat+Furn):', 40000, EUR_FMT),
        ('Nico Savings During Closing/Reno (EUR):', 5700, EUR_FMT, 'Target Phase 1+2 Move-In Ceiling:', 41200, EUR_FMT),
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

    # Section A: Category Rollup Table (Dynamic Cross-Sheet Formulas!)
    ws0.merge_cells('A8:I8')
    ws0['A8'] = 'CATEGORY ROLLUP (LIVE LINKS TO ALL CATEGORY TABS)'
    ws0['A8'].font = f_sec; ws0['A8'].fill = fill_cash
    ws0.row_dimensions[8].height = 22

    sum_hdrs = ['Category Tab', 'Uncle Bucket', 'Low (EUR)', 'High (EUR)', 'Midpoint (EUR)', 'Midpoint (RON)', 'Actual Spent (EUR)', 'Variance vs Mid', 'Notes']
    for col, h in enumerate(sum_hdrs, 1):
        cell = ws0.cell(9, col, h)
        cell.font = f_hdr; cell.fill = fill_oak; cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True); cell.border = b_cell
    ws0.row_dimensions[9].height = 24

    # Track total row index on each category tab so summary links cleanly
    cat_total_rows = {}
    for cat in CATEGORIES:
        cat_total_rows[cat['sheet']] = 5 + len(cat['items']) + 1  # header=5, items=6..5+N, total=6+N

    r = 10
    for idx_c, cat in enumerate(CATEGORIES):
        sh = cat['sheet']
        tr = cat_total_rows[sh]
        fill = fill_zebra if idx_c % 2 else fill_white
        ws0.cell(r, 1, cat['short']).font = f_bold
        ws0.cell(r, 2, cat['uncle_bucket']).font = f_body
        ws0.cell(r, 3, f"='{sh}'!F{tr}").number_format = EUR_FMT
        ws0.cell(r, 4, f"='{sh}'!G{tr}").number_format = EUR_FMT
        ws0.cell(r, 5, f"=AVERAGE(C{r}:D{r})").number_format = EUR_FMT
        ws0.cell(r, 6, f"=E{r}*$C$4").number_format = RON_FMT
        ws0.cell(r, 7, f"='{sh}'!I{tr}").number_format = EUR_FMT
        ws0.cell(r, 8, f"=G{r}-E{r}").number_format = EUR_FMT
        ws0.cell(r, 9, cat['note'][:92] + ('…' if len(cat['note']) > 92 else '')).font = f_note
        for col in range(1, 10):
            c = ws0.cell(r, col)
            c.fill = fill; c.border = b_cell
            if col in (3, 4, 5, 6, 7, 8):
                c.alignment = Alignment(horizontal='right', vertical='center')
        ws0.row_dimensions[r].height = 20
        r += 1

    # Grand Total All Categories (Includes Optional Tech + Deferred Balconies)
    tot_r = r
    ws0.cell(tot_r, 1, 'GRAND TOTAL (ALL ITEMS — INCL. OPTIONAL & DEFERRED)').font = f_tot
    ws0.cell(tot_r, 2, 'All Scopes').font = f_tot
    for col, col_l in [(3, 'C'), (4, 'D'), (5, 'E'), (6, 'F'), (7, 'G'), (8, 'H')]:
        c = ws0.cell(tot_r, col, f'=SUM({col_l}10:{col_l}{tot_r-1})')
        c.font = f_tot; c.number_format = RON_FMT if col == 6 else EUR_FMT; c.alignment = Alignment(horizontal='right', vertical='center')
    ws0.cell(tot_r, 9, 'Includes optional OLEDs/tech & 2028+ balconies').font = f_sub
    for col in range(1, 10):
        ws0.cell(tot_r, col).fill = fill_dark; ws0.cell(tot_r, col).border = b_tot
    ws0.row_dimensions[tot_r].height = 24

    # Section B: Phase-by-Phase Cash-Flow Rollup (SUMIF across ALL category tabs!)
    pr0 = tot_r + 2
    ws0.merge_cells(f'A{pr0}:I{pr0}')
    ws0[f'A{pr0}'] = 'PHASED CASH-FLOW PLAN VS. YOUR €41,200 LIQUID POOL (DYNAMIC SUMIF ROLLUP)'
    ws0[f'A{pr0}'].font = f_sec; ws0[f'A{pr0}'].fill = fill_cash
    ws0.row_dimensions[pr0].height = 22

    ph_hdrs = ['Execution Phase', 'Funding Source', 'Low (EUR)', 'High (EUR)', 'Midpoint (EUR)', 'Midpoint (RON)', 'Actual Spent (EUR)', 'Cash Pool Fit', 'What Gets Done']
    for col, h in enumerate(ph_hdrs, 1):
        c = ws0.cell(pr0 + 1, col, h)
        c.font = f_hdr; c.fill = fill_oak; c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True); c.border = b_cell
    ws0.row_dimensions[pr0 + 1].height = 24

    phases_meta = [
        ('Phase 1 - Shell', 'Upfront Cash (€35.5k)', fill_green, 'Full gut, heating (Nini/Vali), baths, 7 doors, black entrance door, 59 outlets, Cat6A, AC pre-pipe'),
        ('Phase 2 - Move-In', 'Remaining Cash + Nico Savings', fill_green, 'Custom Shaker kitchen + built-in appliances, LG WashTower, Master bed & PAX wardrobe, Living BÅRSLÖV'),
        ('Phase 3 - Post Move-In', 'Monthly Income (Zero Debt)', fill_blue, 'Spring 3× Gree ACs, Entryway coat closet, Room 9 cubby, Living console/table, Master dresser, Office decor'),
        ('Phase 3 - Optional Tech', 'Promo Hunting (eMAG/Altex)', fill_amber, 'Roborock Qrevo/Dreame X40, Petkit PuraMax 2, cordless vac, LG C4 OLEDs, Wi-Fi 7 PCVR gear'),
        ('Deferred (2028+ PS6)', 'After Sector 6 #124 Rehab', fill_grey, 'Both balcony termopane, balcony decking & lounge seating (wait for PS6 facade crew!)'),
    ]

    def sumif_all(phase_name, sum_col):
        parts = [f"SUMIF('{c['sheet']}'!$C$6:$C${cat_total_rows[c['sheet']]-1},\"{phase_name}\",'{c['sheet']}'!${sum_col}$6:${sum_col}${cat_total_rows[c['sheet']]-1})" for c in CATEGORIES]
        return '=' + '+'.join(parts)

    pr = pr0 + 2
    p1_row = pr
    for ph_name, fund, pfill, desc in phases_meta:
        ws0.cell(pr, 1, ph_name).font = f_bold
        ws0.cell(pr, 2, fund).font = f_body
        ws0.cell(pr, 3, sumif_all(ph_name, 'F')).number_format = EUR_FMT
        ws0.cell(pr, 4, sumif_all(ph_name, 'G')).number_format = EUR_FMT
        ws0.cell(pr, 5, f'=AVERAGE(C{pr}:D{pr})').number_format = EUR_FMT
        ws0.cell(pr, 6, f'=E{pr}*$C$4').number_format = RON_FMT
        ws0.cell(pr, 7, sumif_all(ph_name, 'I')).number_format = EUR_FMT
        ws0.cell(pr, 8, 'Core Cash' if 'Phase 1' in ph_name or 'Phase 2' in ph_name else 'Later / Cashflow').font = f_body
        ws0.cell(pr, 9, desc).font = f_note
        for col in range(1, 10):
            ws0.cell(pr, col).fill = pfill; ws0.cell(pr, col).border = b_cell
            if col in (3, 4, 5, 6, 7):
                ws0.cell(pr, col).alignment = Alignment(horizontal='right', vertical='center')
        ws0.row_dimensions[pr].height = 21
        pr += 1

    # Move-In Ready Subtotal (Phase 1 + Phase 2) vs €41,200 Liquid Pool!
    mi_r = pr
    ws0.cell(mi_r, 1, 'MOVE-IN READY TOTAL (PHASE 1 + PHASE 2)').font = f_tot
    ws0.cell(mi_r, 2, 'vs. €41,200 Cash Pool').font = f_tot
    ws0.cell(mi_r, 3, f'=C{p1_row}+C{p1_row+1}').number_format = EUR_FMT
    ws0.cell(mi_r, 4, f'=D{p1_row}+D{p1_row+1}').number_format = EUR_FMT
    ws0.cell(mi_r, 5, f'=E{p1_row}+E{p1_row+1}').number_format = EUR_FMT
    ws0.cell(mi_r, 6, f'=E{mi_r}*$C$4').number_format = RON_FMT
    ws0.cell(mi_r, 7, f'=G{p1_row}+G{p1_row+1}').number_format = EUR_FMT
    ws0.cell(mi_r, 8, f'=$H$4-E{mi_r}').number_format = '+€#,##0;-€#,##0;€0'
    ws0.cell(mi_r, 9, 'Positive variance = stays inside €41,200 cash w/ ZERO debt!').font = f_sub
    for col in range(1, 10):
        c = ws0.cell(mi_r, col)
        c.fill = fill_dark; c.border = b_tot
        if col not in (1, 2, 9):
            c.font = f_tot; c.alignment = Alignment(horizontal='right', vertical='center')
    ws0.row_dimensions[mi_r].height = 25

    widths0 = [34, 22, 13, 13, 14, 16, 15, 15, 52]
    for i, w in enumerate(widths0, 1):
        ws0.column_dimensions[get_column_letter(i)].width = w
    ws0.freeze_panes = 'A10'
    ws0.page_setup.orientation = ws0.ORIENTATION_LANDSCAPE
    ws0.page_setup.fitToWidth = 1; ws0.page_setup.fitToHeight = 0; ws0.sheet_properties.pageSetUpPr.fitToPage = True

    # ------------------------------------------------------------------
    # TABS 1–9: DETAILED CATEGORY WORKSHEETS
    # ------------------------------------------------------------------
    cat_hdrs = ['Item / Scope', 'Exact Product / Bucharest Store Spec', 'Phase', 'Qty', 'Unit', 'Low (EUR)', 'High (EUR)', 'Midpoint (RON)', 'Actual Spent (EUR)', 'Notes / Guardrails']
    cat_widths = [34, 48, 22, 7, 8, 12, 12, 15, 15, 38]

    for cat in CATEGORIES:
        ws = wb.create_sheet(cat['sheet'])
        ws.merge_cells('A1:J1')
        ws['A1'] = cat['title']
        ws['A1'].font = f_title; ws['A1'].fill = fill_dark; ws['A1'].alignment = Alignment(horizontal='left', vertical='center', indent=1)
        ws.row_dimensions[1].height = 28

        ws.merge_cells('A2:J2')
        ws['A2'] = f"Uncle Bucket: {cat['uncle_bucket']}  |  {cat['note']}"
        ws['A2'].font = f_sub; ws['A2'].fill = fill_dark; ws['A2'].alignment = Alignment(horizontal='left', vertical='center', indent=1)
        ws.row_dimensions[2].height = 20

        ws.row_dimensions[3].height = 8
        ws.merge_cells('A4:J4')
        ws['A4'] = 'Enter your real paid amounts in Column I ("Actual Spent EUR") during renovation — Tab 00_Summary_Cashflow updates automatically!'
        ws['A4'].font = f_note; ws['A4'].fill = fill_cash
        ws.row_dimensions[4].height = 18

        for col, h in enumerate(cat_hdrs, 1):
            c = ws.cell(5, col, h)
            c.font = f_hdr; c.fill = fill_oak; c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True); c.border = b_cell
        ws.row_dimensions[5].height = 24

        row = 6
        for idx_i, (name, spec, phase, qty, unit, lo, hi, notes) in enumerate(cat['items']):
            fill = fill_grey if 'Deferred' in phase else (fill_amber if 'Optional' in phase else (fill_zebra if idx_i % 2 else fill_white))
            ws.cell(row, 1, name).font = f_bold
            ws.cell(row, 2, spec).font = f_body
            ws.cell(row, 3, phase).font = f_body
            ws.cell(row, 4, qty).font = f_body
            ws.cell(row, 5, unit).font = f_body
            ws.cell(row, 6, lo).number_format = EUR_FMT
            ws.cell(row, 7, hi).number_format = EUR_FMT
            ws.cell(row, 8, f"=AVERAGE(F{row}:G{row})*'00_Summary_Cashflow'!$C$4").number_format = RON_FMT
            ws.cell(row, 9, 0).number_format = EUR_FMT
            ws.cell(row, 10, notes).font = f_note
            for col in range(1, 11):
                c = ws.cell(row, col)
                c.fill = fill; c.border = b_cell
                if col in (1, 2, 10):
                    c.alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)
                elif col in (3, 4, 5):
                    c.alignment = Alignment(horizontal='center', vertical='center')
                else:
                    c.alignment = Alignment(horizontal='right', vertical='center')
            ws.row_dimensions[row].height = 30
            row += 1

        # Subtotal row
        ws.cell(row, 1, f'SUBTOTAL — {cat["short"].upper()}').font = f_tot
        ws.cell(row, 6, f'=SUM(F6:F{row-1})').number_format = EUR_FMT
        ws.cell(row, 7, f'=SUM(G6:G{row-1})').number_format = EUR_FMT
        ws.cell(row, 8, f'=SUM(H6:H{row-1})').number_format = RON_FMT
        ws.cell(row, 9, f'=SUM(I6:I{row-1})').number_format = EUR_FMT
        for col in range(1, 11):
            c = ws.cell(row, col)
            c.fill = fill_dark; c.border = b_tot
            if col in (6, 7, 8, 9):
                c.font = f_tot; c.alignment = Alignment(horizontal='right', vertical='center')
        ws.row_dimensions[row].height = 24

        for i, w in enumerate(cat_widths, 1):
            ws.column_dimensions[get_column_letter(i)].width = w
        ws.freeze_panes = 'A6'
        ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
        ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 0; ws.sheet_properties.pageSetUpPr.fitToPage = True

    # ------------------------------------------------------------------
    # TAB 10: CONTRACTOR ELECTRICAL COORDINATE SHEET (LIVE FROM 3D MODEL!)
    # ------------------------------------------------------------------
    wse = wb.create_sheet('10_Outlet_Switch_Coords')
    wse.merge_cells('A1:G1')
    wse['A1'] = f'ELECTRICIAN PRINT-OUT — ALL {len(elec_rows)} OUTLETS & SWITCHES (EXACT 3D MODEL COORDINATES)'
    wse['A1'].font = f_title; wse['A1'].fill = fill_dark; wse['A1'].alignment = Alignment(horizontal='left', vertical='center', indent=1)
    wse.row_dimensions[1].height = 28

    wse.merge_cells('A2:G2')
    wse['A2'] = 'Hand directly to uncle\'s electrician! Plan coordinates (cm) match plan.dxf & apartament3d.html. Height = center above finished floor (SPC/tile).'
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
    # Compute exact phase & category totals in Python (100% matching Excel formulas!)
    phase_order = [
        'Phase 1 - Shell',
        'Phase 2 - Move-In',
        'Phase 3 - Post Move-In',
        'Phase 3 - Optional Tech',
        'Deferred (2028+ PS6)',
    ]
    phase_totals = {p: [0, 0] for p in phase_order}
    cat_totals = []
    for cat in CATEGORIES:
        lo = sum(x[5] for x in cat['items'])
        hi = sum(x[6] for x in cat['items'])
        cat_totals.append((cat, lo, hi))
        for x in cat['items']:
            phase_totals[x[2]][0] += x[5]
            phase_totals[x[2]][1] += x[6]

    p1_lo, p1_hi = phase_totals['Phase 1 - Shell']
    p2_lo, p2_hi = phase_totals['Phase 2 - Move-In']
    mi_lo, mi_hi = p1_lo + p2_lo, p1_hi + p2_hi
    mi_mid = (mi_lo + mi_hi) / 2
    p3_lo, p3_hi = phase_totals['Phase 3 - Post Move-In']
    opt_lo, opt_hi = phase_totals['Phase 3 - Optional Tech']
    def_lo, def_hi = phase_totals['Deferred (2028+ PS6)']

    # Room summary of outlets/switches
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
    bath_img = img_b64('renders_photoreal/15_large_bath_wc_niche.jpg')
    hall_img = img_b64('renders_photoreal/18_hallway_cubby_cat_litter.jpg')

    cat_tables_html = []
    for cat, clo, chi in cat_totals:
        rows_html = []
        for name, spec, phase, qty, unit, lo, hi, notes in cat['items']:
            badge_cls = 'b-p1' if 'Phase 1' in phase else ('b-p2' if 'Phase 2' in phase else ('b-p3' if 'Post Move' in phase else ('b-opt' if 'Optional' in phase else 'b-def')))
            mid_ron = int(round(((lo + hi) / 2) * EUR_RATE))
            rows_html.append(
                f'<tr>'
                f'<td><strong>{html_lib.escape(name)}</strong><div class="spec">{html_lib.escape(spec)}</div></td>'
                f'<td><span class="badge {badge_cls}">{html_lib.escape(phase.replace("Phase ", "P"))}</span></td>'
                f'<td class="num">€{lo:,} – €{hi:,}</td>'
                f'<td class="num muted">{mid_ron:,} RON</td>'
                f'<td class="note">{html_lib.escape(notes)}</td>'
                f'</tr>'
            )
        cmid_ron = int(round(((clo + chi) / 2) * EUR_RATE))
        cat_tables_html.append(f'''
        <section class="cat-block">
          <div class="cat-hdr">
            <div>
              <h2>{html_lib.escape(cat['title'])}</h2>
              <p class="cat-sub">{html_lib.escape(cat['note'])}</p>
            </div>
            <div class="cat-tot">€{clo:,} – €{chi:,}<span>~{cmid_ron:,} RON mid</span></div>
          </div>
          <table>
            <thead><tr><th style="width:39%">Item &amp; Bucharest Retail / B2B Spec</th><th style="width:15%">Phase</th><th class="num" style="width:15%">Range (EUR)</th><th class="num" style="width:12%">Mid (RON)</th><th style="width:19%">Notes</th></tr></thead>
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
<title>Calea Crângași Ap. 25 — Renovation Budget &amp; Shopping Spec</title>
<style>
  @page {{ size: A4; margin: 13mm 12mm 14mm 12mm; }}
  * {{ box-sizing: border-box; }}
  body {{ margin: 0; font: 9.2pt/1.38 "Segoe UI", system-ui, -apple-system, sans-serif; color: #1f242d; background: #fff; -webkit-print-color-adjust: exact; print-color-adjust: exact; }}
  .cover-banner {{ background: #1b1f26; color: #fff; border-radius: 10px; overflow: hidden; margin-bottom: 14px; display: grid; grid-template-columns: 1.25fr 1fr; }}
  .cover-left {{ padding: 18px 20px; display: flex; flex-direction: column; justify-content: center; }}
  .eyebrow {{ font-size: 7.5pt; text-transform: uppercase; letter-spacing: .12em; color: #d4b89e; font-weight: 700; margin-bottom: 5px; }}
  h1 {{ margin: 0 0 6px; font-size: 18pt; line-height: 1.15; letter-spacing: -.02em; }}
  .cover-sub {{ margin: 0; font-size: 8.6pt; color: #d2ccc4; }}
  .cover-img {{ width: 100%; height: 100%; object-fit: cover; display: block; min-height: 148px; }}
  .kpis {{ display: grid; grid-template-columns: repeat(4, 1fr); gap: 9px; margin-bottom: 13px; }}
  .kpi {{ background: #f6f1ec; border: 1px solid #dfd3c8; border-radius: 8px; padding: 9px 11px; }}
  .kpi.dark {{ background: #1b1f26; border-color: #1b1f26; color: #fff; }}
  .kpi.green {{ background: #e8f5ee; border-color: #b7dfc7; }}
  .kpi-lbl {{ font-size: 7.3pt; text-transform: uppercase; letter-spacing: .05em; opacity: .75; font-weight: 700; }}
  .kpi-val {{ font-size: 13.5pt; font-weight: 800; margin: 2px 0; }}
  .kpi-sub {{ font-size: 7.4pt; opacity: .78; }}
  .photo-strip {{ display: grid; grid-template-columns: repeat(3, 1fr); gap: 8px; margin-bottom: 13px; }}
  .photo-card {{ border-radius: 7px; overflow: hidden; border: 1px solid #ddd6ce; background: #faf8f6; }}
  .photo-card img {{ width: 100%; height: 112px; object-fit: cover; object-position: center 65%; display: block; }}
  .photo-card span {{ display: block; padding: 4px 7px; font-size: 7.4pt; font-weight: 600; color: #4a3e35; }}
  h2 {{ margin: 0 0 3px; font-size: 11pt; color: #1b1f26; }}
  h3 {{ margin: 10px 0 5px; font-size: 10pt; color: #5b493c; text-transform: uppercase; letter-spacing: .04em; }}
  .box {{ border: 1px solid #ddd3ca; border-radius: 8px; padding: 10px 12px; margin-bottom: 11px; background: #fcfaf8; break-inside: avoid; }}
  .box.warn {{ background: #fff8eb; border-color: #e6c68a; }}
  .box ul {{ margin: 4px 0 0; padding-left: 16px; }}
  .box li {{ margin-bottom: 3px; font-size: 8.5pt; }}
  table {{ width: 100%; border-collapse: collapse; margin-bottom: 6px; font-size: 8.1pt; }}
  th {{ background: #6d5a4b; color: #fff; text-align: left; padding: 5px 6px; font-weight: 650; font-size: 7.6pt; }}
  td {{ padding: 4.5px 6px; border-bottom: 1px solid #e7e1db; vertical-align: top; }}
  tr:nth-child(even) td {{ background: #faf8f6; }}
  tr.tot-row td {{ background: #1b1f26 !important; color: #fff; font-weight: 700; border: 0; padding: 6px; }}
  .num {{ text-align: right; white-space: nowrap; font-variant-numeric: tabular-nums; }}
  .muted {{ color: #6d665f; }}
  .spec {{ font-size: 7.3pt; color: #5c5752; margin-top: 1px; }}
  .note {{ font-size: 7.4pt; color: #5a4a3f; }}
  .badge {{ display: inline-block; padding: 1.5px 6px; border-radius: 99px; font-size: 6.9pt; font-weight: 700; white-space: nowrap; }}
  .b-p1 {{ background: #dff2e7; color: #155c35; }}
  .b-p2 {{ background: #e3effa; color: #1b4b7a; }}
  .b-p3 {{ background: #efe8f8; color: #4c2d7c; }}
  .b-opt {{ background: #fef0d3; color: #8a5600; }}
  .b-def {{ background: #e8eaee; color: #4b5260; }}
  .cat-block {{ margin-bottom: 12px; page-break-inside: avoid; break-inside: avoid; }}
  .cat-hdr {{ display: flex; justify-content: space-between; align-items: flex-end; gap: 12px; border-bottom: 2px solid #6d5a4b; padding-bottom: 4px; margin-bottom: 5px; }}
  .cat-sub {{ margin: 0; font-size: 7.7pt; color: #5b524a; }}
  .cat-tot {{ text-align: right; font-weight: 800; font-size: 10.5pt; color: #1b1f26; white-space: nowrap; }}
  .cat-tot span {{ display: block; font-size: 7.3pt; font-weight: 600; color: #6d5a4b; }}
  .page-break {{ page-break-before: always; break-before: page; }}
  .grid2 {{ display: grid; grid-template-columns: 1.15fr 1fr; gap: 12px; }}
  .bar-row {{ margin-bottom: 7px; }}
  .bar-lbl {{ display: flex; justify-content: space-between; font-size: 8pt; font-weight: 650; margin-bottom: 2px; }}
  .bar-track {{ height: 9px; background: #ebe5df; border-radius: 99px; overflow: hidden; }}
  .bar-fill {{ height: 100%; border-radius: 99px; }}
</style>
</head>
<body>
  <div class="cover-banner">
    <div class="cover-left">
      <div class="eyebrow">Bucharest 2026 Calibrated Renovation Budget &amp; Shopping Spec</div>
      <h1>Calea Crângași nr. 21, Bl. 12, Ap. 25</h1>
      <p class="cover-sub">84 m² Total (77.58 m² Usable) · 1985 4-Room Apartment · Family-Rate Model (Uncle Crew + B2B Discounts + Nini/Vali Heating) · Companion to Excel Workbook</p>
    </div>
    <img class="cover-img" src="{hero_img}" alt="Living Room DSLR Render">
  </div>

  <div class="kpis">
    <div class="kpi dark">
      <div class="kpi-lbl">Real Liquid Cash Pool</div>
      <div class="kpi-val">€41,200</div>
      <div class="kpi-sub">€35.5k upfront + €5.7k closing savings</div>
    </div>
    <div class="kpi green">
      <div class="kpi-lbl">Phase 1+2 Move-In Target</div>
      <div class="kpi-val">€{mi_lo:,} – €{mi_hi:,}</div>
      <div class="kpi-sub">Low fits €41.2k cash · Mid €{int(mi_mid):,}</div>
    </div>
    <div class="kpi">
      <div class="kpi-lbl">Uncle's Labor Quote</div>
      <div class="kpi-val">€8.5k – €10k</div>
      <div class="kpi-sub">~25–30% below Bucharest market</div>
    </div>
    <div class="kpi">
      <div class="kpi-lbl">Deferred Balcony Savings</div>
      <div class="kpi-val">~€3.8k – €4.8k</div>
      <div class="kpi-sub">PS6 #124 thermal rehab (2028–2029)</div>
    </div>
  </div>

  <div class="photo-strip">
    <div class="photo-card"><img src="{kit_img}" alt="Kitchen"><span>Custom L-Shaped Shaker Kitchen &amp; Boiler</span></div>
    <div class="photo-card"><img src="{bath_img}" alt="Large Bath"><span>Large Bath — Bare Tile &amp; Laundry Cabinet</span></div>
    <div class="photo-card"><img src="{hall_img}" alt="Hallway"><span>Robot Vac Dock, Relocated Outlet &amp; Cubby</span></div>
  </div>

  <h3>1. Phased Cash-Flow Plan vs. Your €41,200 Liquid Pool</h3>
  <table>
    <thead>
      <tr><th>Execution Phase</th><th>Funding Source</th><th class="num">Low (EUR)</th><th class="num">High (EUR)</th><th class="num">Midpoint (EUR)</th><th class="num">Midpoint (RON)</th></tr>
    </thead>
    <tbody>
      <tr><td><strong>Phase 1 — Turnkey Shell, Heating, Baths, Doors &amp; Tech Rough-In</strong></td><td>Upfront Cash (€35.5k)</td><td class="num">€{p1_lo:,}</td><td class="num">€{p1_hi:,}</td><td class="num"><strong>€{int((p1_lo+p1_hi)/2):,}</strong></td><td class="num muted">{int((p1_lo+p1_hi)/2*EUR_RATE):,} RON</td></tr>
      <tr><td><strong>Phase 2 — Move-In Core (Kitchen, Appliances, WashTower, Bed, Sofa)</strong></td><td>Remaining Cash + €5.7k Savings</td><td class="num">€{p2_lo:,}</td><td class="num">€{p2_hi:,}</td><td class="num"><strong>€{int((p2_lo+p2_hi)/2):,}</strong></td><td class="num muted">{int((p2_lo+p2_hi)/2*EUR_RATE):,} RON</td></tr>
      <tr class="tot-row"><td>MOVE-IN READY SUBTOTAL (PHASE 1 + PHASE 2)</td><td>Low fits €41.2k cash · Mid +€3.7k (~1.5 mos surplus)</td><td class="num">€{mi_lo:,}</td><td class="num">€{mi_hi:,}</td><td class="num">€{int(mi_mid):,}</td><td class="num">{int(mi_mid*EUR_RATE):,} RON</td></tr>
      <tr><td><strong>Phase 3 — Spring 3× Gree ACs &amp; Secondary Custom Built-Ins</strong></td><td>Post-Move-In Monthly Surplus</td><td class="num">€{p3_lo:,}</td><td class="num">€{p3_hi:,}</td><td class="num">€{int((p3_lo+p3_hi)/2):,}</td><td class="num muted">{int((p3_lo+p3_hi)/2*EUR_RATE):,} RON</td></tr>
      <tr><td><strong>Phase 3 — Optional Smart Tech &amp; TVs</strong> (Robot Vac, Cat Tech, OLEDs, Wi-Fi 7)</td><td>eMAG / Altex Promo Hunting</td><td class="num">€{opt_lo:,}</td><td class="num">€{opt_hi:,}</td><td class="num">€{int((opt_lo+opt_hi)/2):,}</td><td class="num muted">{int((opt_lo+opt_hi)/2*EUR_RATE):,} RON</td></tr>
      <tr><td><strong>Deferred (2028+ After PS6 #124 Rehab)</strong> — 2× Balcony Termopane &amp; Lounges</td><td>Wait for Sector 6 Facade Crew</td><td class="num">€{def_lo:,}</td><td class="num">€{def_hi:,}</td><td class="num">€{int((def_lo+def_hi)/2):,}</td><td class="num muted">{int((def_lo+def_hi)/2*EUR_RATE):,} RON</td></tr>
    </tbody>
  </table>

  <div class="grid2">
    <div class="box warn">
      <h2>4 Non-Negotiable Technical Guardrails (1985 Et. 7 Block)</h2>
      <ul>
        <li><strong>NO interior polystyrene</strong> on concrete exterior walls (traps dew-point moisture &amp; causes hidden mold).</li>
        <li><strong>NO deep horizontal chases</strong> in the 1985 RC shear walls (use vertical drops + shallow plaster/drywall).</li>
        <li><strong>NO heavy 5–7 cm sand-cement screed</strong> (~8.5 tons dead weight on Et. 7) — use thin self-leveling <em>șapă autonivelantă</em>.</li>
        <li><strong>Call the block plumber</strong> for main <em>ghenă</em> riser shutoff, and place WashTower valves/double siphon <strong>beside</strong> the Debara 10 riser (never behind it).</li>
      </ul>
    </div>
    <div class="box">
      <h2>Uncle Quote Audit &amp; Key Money Savers</h2>
      <ul>
        <li><strong>Labor (€8.5k–10k):</strong> Excellent family rate (~30% under Bucharest market). Confirm rubble disposal &amp; door hanging upfront.</li>
        <li><strong>Materials (€20k quoted → ~€14.5k–17.5k actual):</strong> Deferring balconies + B2B discounts saves €3k–€5k, freeing cash for heating &amp; appliances!</li>
        <li><strong>Furniture (€10k quoted → hybrid €11.5k–14k):</strong> Use Egger Cashmere PAL + IKEA PAX AULI mirror hack + BÅRSLÖV, reserving custom carpentry for Kitchen, Coat Closet &amp; Room 9 Cubby.</li>
        <li><strong>PS6 Rehab Prep:</strong> Leave <strong>+50 cm</strong> AC copper coil slack &amp; <strong>+15–20 cm</strong> boiler flue slack for future 10–15 cm exterior facade insulation.</li>
      </ul>
    </div>
  </div>

  <div class="page-break"></div>
  <h3 style="margin-top:0">2. Itemized Category Breakdown (Matches Excel Tabs 01 – 09)</h3>
  {"".join(cat_tables_html)}

  <div class="page-break"></div>
  <div class="cat-hdr">
    <div>
      <h2>10. Electrician Summary &amp; Contractor Hand-Off Checklist</h2>
      <p class="cat-sub">Live count pulled from your 3D model (59 accessible outlets + 11 switches incl. 2 matte-black Master Bedroom bedside Master Switches + 9× Cat6A runs). Full X/Y/H cm coordinates are in Excel Tab 10_Outlet_Switch_Coords.</p>
    </div>
    <div class="cat-tot">{len(elec_rows)} Points<span>59 Outlets · 11 Switches</span></div>
  </div>
  <div class="grid2">
    <div>
      <table>
        <thead><tr><th>Room</th><th class="num">Outlets</th><th class="num">Std Switches</th><th class="num">Master Switches</th></tr></thead>
        <tbody>{elec_room_rows}</tbody>
      </table>
    </div>
    <div class="box">
      <h2>Pre-Start Order &amp; Scheduling Checklist</h2>
      <ul>
        <li><strong>Day 1 After Final Deed:</strong> Order <strong>Porta Doors Cașmir Mat</strong> (4–6 week factory lead time) &amp; <strong>Maco matte-black armored entrance door</strong>.</li>
        <li><strong>Week 1 (Demolition):</strong> Keep a <strong>€3,500–€4,500</strong> untouched cash buffer until all 1985 walls, slab flatness &amp; Debara 10 riser clearances are exposed.</li>
        <li><strong>Week 2 (Rough-In):</strong> Print Excel Tab <code>10_Outlet_Switch_Coords</code> + mark walls in cm; schedule <strong>Nini/Vali</strong> + <strong>ANRE gas firm</strong> before screed/glet; bury all <strong>9× Cat6A</strong> runs &amp; <strong>3× AC copper/drain lines</strong>.</li>
        <li><strong>Week 5–6 (Finishes):</strong> Measure exact tiled walls for Kitchen &amp; Room 9 custom cabinets; track eMAG/Altex promos for <strong>LG WashTower WT1210BBF</strong> (`7,500 RON` target).</li>
        <li><strong>Move-In Day:</strong> Stop paying <strong>2,000 RON/mo</strong> rent immediately and fund Phase 3 (Spring ACs, Hallway Closets, Smart Tech) comfortably from monthly surplus with zero extra loans.</li>
      </ul>
    </div>
  </div>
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
            footer_template='<div style="width:100%;font-size:8px;color:#7a726a;font-family:Segoe UI,sans-serif;display:flex;justify-content:space-between;padding:0 12mm;"><span>Calea Crângași nr. 21, Bl. 12, Ap. 25 — Renovation Budget &amp; Shopping Spec (2026)</span><span>Page <span class="pageNumber"></span> of <span class="totalPages"></span></span></div>',
            margin={'top': '12mm', 'bottom': '14mm', 'left': '11mm', 'right': '11mm'},
        )
        # Render quick visual QA screenshot of page 1 for inspection
        page.screenshot(path=str(OUT_DIR / '_qa_pdf_page1.jpg'), type='jpeg', quality=88, full_page=False)
        browser.close()
    HTML_PATH.unlink(missing_ok=True)
    print(f'SAVED PDF:   {PDF_PATH} ({PDF_PATH.stat().st_size // 1024} KB)')
    print(f'PHASE 1+2 MOVE-IN RANGE: EUR {mi_lo:,} - {mi_hi:,} (Mid: EUR {int(mi_mid):,})')


if __name__ == '__main__':
    elec_rows = load_electrical_coords()
    build_excel(elec_rows)
    build_pdf(elec_rows)
