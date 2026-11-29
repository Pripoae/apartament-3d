"""Complete Romanian 2026 product catalog for all 83 interactive 3D objects in Apartament 3D.
Single source of truth imported by 3d/gen3d.py for bidirectional 3D <-> Shopping List highlighting,
Shift+Hover emissive glow + tooltip, and Shift+Click direct Romanian store links."""
from pathlib import Path
import sys

BOM_MD_CUSTOM = 'https://github.com/Pripoae/apartament-3d/blob/main/budget/ROMANIAN_MASTER_BOM.md#8-custom-millwork-carpenter-ikea--romanian-retail-furniture--decor'

# Maps "<groupName>/<pieceId>" -> dict(name, price, store, url, room, cam, phase)
# groupName = 'furniture' for root furniture.json (Master Bedroom) or 'furniture-<folder>'
CATALOG_3D = {
    # ================= LIVING ROOM (furniture-living) =================
    'furniture-living/sofa': {
        'name': 'Canapea extensibilă IKEA BÅRSLÖV (3 locuri + șezlong)',
        'price': 3499, 'store': 'IKEA RO', 'cam': 'living', 'phase': 'Move-In',
        'url': 'https://www.ikea.com/ro/ro/p/barsloev-canapea-extensibila-3locuri-sezlong-tibbleby-bej-gri-80541594/',
    },
    'furniture-living/sofa-accents': {
        'name': 'Perne decorative neutre & pled cașmir-taupe',
        'price': 200, 'store': 'IKEA RO', 'cam': 'living', 'phase': 'Move-In',
        'url': 'https://www.ikea.com/ro/ro/cat/perne-si-huse-de-perna-10659/',
    },
    'furniture-living/coffee-table': {
        'name': 'Măsuță cafea rotundă stejar Ø80 cm',
        'price': 390, 'store': 'eMAG', 'cam': 'living', 'phase': 'Move-In',
        'url': 'https://www.emag.ro/masuta-de-cafea-rotunda-pentru-living-sau-birou-diametrul-80-cm-inaltime-30-cm-stejar-k80stejar/pd/DCRRTZBBM/',
    },
    'furniture-living/tv': {
        'name': 'Televizor LG OLED evo 77" (OLED77C5ELB)',
        'price': 9999, 'store': 'Altex', 'cam': 'living', 'phase': 'Optional Tech',
        'url': 'https://altex.ro/televizor-oled-evo-smart-lg-77c5elb-ultra-hd-4k-hdr-195cm/cpd/OLED77C5ELB/',
    },
    'furniture-living/tv-bench': {
        'name': 'Consolă TV suspendată 224 cm cașmir (IKEA BESTÅ)',
        'price': 2150, 'store': 'IKEA RO', 'cam': 'living', 'phase': 'Post Move-In',
        'url': 'https://www.ikea.com/ro/ro/cat/ansamble-de-depozitare-besta-55023/',
    },
    'furniture-living/tv-wall': {
        'name': 'Perete media riflaje acustice nuc + benzi LED 24V COB',
        'price': 1434, 'store': 'Dedeman', 'cam': 'living', 'phase': 'Shell',
        'url': 'https://www.dedeman.ro/ro/riflaj-decorativ-tip-panou-acustic-mdf-nuc-2400-x-600-x-21-mm/p/4025886',
    },
    'furniture-living/folding-table': {
        'name': 'Masă dining pliabilă 144×90 (NORDVIKEN) + 4 scaune pliante',
        'price': 1699, 'store': 'IKEA RO', 'cam': 'living', 'phase': 'Post Move-In',
        'url': 'https://www.ikea.com/ro/ro/p/nordviken-masa-cu-extensie-plianta-alb-50368717/',
    },
    'furniture-living/rug': {
        'name': 'Covor IKEA TVERSTED fir scurt bej (200×300 cm)',
        'price': 1399, 'store': 'IKEA RO', 'cam': 'living', 'phase': 'Move-In',
        'url': 'https://www.ikea.com/ro/ro/p/tversted-covor-fir-scurt-bej-40560805/',
    },
    'furniture-living/bookcase': {
        'name': 'Comodă / credență 110 cm cașmir cu riflaje + veioză',
        'price': 1470, 'store': 'IKEA RO', 'cam': 'living', 'phase': 'Post Move-In',
        'url': 'https://www.ikea.com/ro/ro/cat/bufete-besta-55026/',
    },
    'furniture-living/picture-east': {
        'name': 'Tablou IKEA BLODFLÄDER — Sena la Giverny (118×78 cm)',
        'price': 299, 'store': 'IKEA RO', 'cam': 'living', 'phase': 'Post Move-In',
        'url': 'https://www.ikea.com/ro/ro/p/blodflaeder-tablou-sena-la-giverny-20601915/',
    },
    'furniture-living/picture-north': {
        'name': 'Tablou IKEA PJÄTTERYD — Starry Night (118×78 cm)',
        'price': 120, 'store': 'IKEA RO', 'cam': 'living', 'phase': 'Post Move-In',
        'url': 'https://www.ikea.com/ro/ro/p/pjaetteryd-tablou-the-starry-night-june-1889-50578904/',
    },

    # ================= KITCHEN (furniture-kitchen) =================
    'furniture-kitchen/k5-l-kitchen': {
        'name': 'Bucătărie L Shaker custom (5.52 ml) + electrocasnice Bosch + chiuvetă granit',
        'price': 31785, 'store': 'Custom RO + Altex', 'cam': 'kitchen', 'phase': 'Move-In',
        'url': 'https://altex.ro/cuptoare-incorporabile/cpl/filtru/brand-3334/bosch/',
    },
    'furniture-kitchen/k5-fold-table': {
        'name': 'Masă pliabilă perete 120×60 cm + 2 scaune pliante IKEA',
        'price': 750, 'store': 'IKEA RO', 'cam': 'kitchen', 'phase': 'Move-In',
        'url': 'https://www.ikea.com/ro/ro/cat/scaune-pliante-25222/',
    },

    # ================= MASTER BEDROOM (furniture) =================
    'furniture/bed': {
        'name': 'Pat tapițat bouclé crem 160×200 (Armetos/Velanto) + saltea ortopedică',
        'price': 4950, 'store': 'eMAG', 'cam': 'master', 'phase': 'Move-In',
        'url': 'https://www.emag.ro/pat-tapitat-armetos-boucle-160x200-mirjan-24-crema-191x225x93-cm-5903211546464/pd/DP62782BM/',
    },
    'furniture/wardrobe': {
        'name': 'Dulap 200 cm cu uși glisante oglindă — IKEA PAX + AULI',
        'price': 6490, 'store': 'IKEA RO', 'cam': 'master', 'phase': 'Move-In',
        'url': 'https://www.ikea.com/ro/ro/p/pax-mehamn-auli-dulap-usi-glisante-gri-inchis-2-fete-verde-deschis-oglinda-s19551723/',
    },
    'furniture/nightstand-left': {
        'name': 'Noptieră suspendată riflată + veioză ciupercă LED opal',
        'price': 860, 'store': 'eMAG', 'cam': 'master', 'phase': 'Move-In',
        'url': 'https://www.emag.ro/veioza-led-ciuperca-lampa-de-birou-dimabila-alba-822565177474/pd/D5FH483BM/',
    },
    'furniture/b2-tv-console': {
        'name': 'Comodă media 165×44×72 cm cu 4 sertare & nișe încărcare',
        'price': 1850, 'store': 'IKEA RO', 'cam': 'master', 'phase': 'Post Move-In',
        'url': 'https://www.ikea.com/ro/ro/cat/bufete-besta-55026/',
    },
    'furniture/b2-tv': {
        'name': 'Televizor LG OLED evo 55" (OLED55C5ELB)',
        'price': 4699, 'store': 'Altex', 'cam': 'master', 'phase': 'Optional Tech',
        'url': 'https://altex.ro/televizor-oled-evo-smart-lg-55c5elb-ultra-hd-4k-hdr-139cm/cpd/OLED55C5ELB/',
    },
    'furniture/b2-rug': {
        'name': 'Covor dormitor țesut cald cașmir-camel (240×220 cm)',
        'price': 899, 'store': 'IKEA RO', 'cam': 'master', 'phase': 'Move-In',
        'url': 'https://www.ikea.com/ro/ro/p/tversted-covor-fir-scurt-bej-40560805/',
    },
    'furniture/b2-feature-wall': {
        'name': 'Perete accent dormitor (vopsea verde-măsliniu + riflaje nuc)',
        'price': 1150, 'store': 'Dedeman', 'cam': 'master', 'phase': 'Shell',
        'url': 'https://www.dedeman.ro/ro/riflaj-decorativ-tip-panou-acustic-mdf-nuc-2400-x-600-x-21-mm/p/4025886',
    },
    'furniture/b2-curtains': {
        'name': 'Perdele & draperii din in cașmir până în tavan (IKEA DYTÅG + MATILDA)',
        'price': 1450, 'store': 'IKEA RO', 'cam': 'master', 'phase': 'Move-In',
        'url': 'https://www.ikea.com/ro/ro/p/dytag-draperii-2buc-alb-rjns-20466719/',
    },

    # ================= LARGE BATHROOM (furniture-bath6) =================
    'furniture-bath6/b6-tub': {
        'name': 'Cadă acril 170×70 West Elegancia + paravan 150 cm + coloană duș 228 cm',
        'price': 3640, 'store': 'Dedeman', 'cam': 'bath6', 'phase': 'Shell',
        'url': 'https://www.dedeman.ro/ro/cada-baie-dreptunghiulara-west-elegancia-acril-170-x-70-cm-suport-inclus/p/3003702',
    },
    'furniture-bath6/b6-vanity-zone': {
        'name': 'Mobilier suspendat 80 cm Savini Due + baterie Grohe neagră + oglindă capsulă LED',
        'price': 2894, 'store': 'Dedeman', 'cam': 'bath6', 'phase': 'Shell',
        'url': 'https://www.dedeman.ro/ro/set-baie-lavoar-blat-console-sertar-savini-due-linea-80-alb/-gri/p/3040706-3040697-3040704-3040709',
    },
    'furniture-bath6/b6-wc-zone': {
        'name': 'Set WC Rimless + rezervor încastrat Grohe Solido + accesorii negre',
        'price': 1890, 'store': 'Dedeman', 'cam': 'bath6', 'phase': 'Shell',
        'url': 'https://www.dedeman.ro/ro/rezervor-wc-incastrat-vas-wc-capac-set-grohe-solido-rimless-39418000-6-9-l-clapeta-actionare-inclusa/p/3034267',
    },
    'furniture-bath6/b6-towel-rack': {
        'name': 'Calorifer portprosop negru mat (Baia mare)',
        'price': 490, 'store': 'Dedeman', 'cam': 'bath6', 'phase': 'Shell',
        'url': 'https://www.dedeman.ro/ro/calorifere-de-baie/c/1412',
    },
    'furniture-bath6/b6-laundry-cabinet': {
        'name': 'Dulap consumabile spălat 58×28×78 cm (cașmir + blat negru)',
        'price': 950, 'store': 'Custom RO', 'cam': 'bath6', 'phase': 'Post Move-In',
        'url': BOM_MD_CUSTOM,
    },
    'furniture-bath6/b6-ceiling-led': {
        'name': 'Plafonieră LED pătrată IP44 negru mat 30×30 cm (Baie mare)',
        'price': 185, 'store': 'eMAG', 'cam': 'bath6', 'phase': 'Shell',
        'url': 'https://www.emag.ro/search/plafoniere+led+baie',
    },

    # ================= SMALL BATHROOM (furniture-bath7) =================
    'furniture-bath7/b7-vanity': {
        'name': 'Mobilier suspendat 60 cm Savini Due + baterie Grohe neagră + oglindă LED',
        'price': 1985, 'store': 'Dedeman', 'cam': 'bath7', 'phase': 'Shell',
        'url': 'https://www.dedeman.ro/ro/set-baie-lavoar-blat-console-sertar-savini-due-linea-60-alb/p/3040706-3040696-3040704-3040707',
    },
    'furniture-bath7/b7-toilet': {
        'name': 'Vas WC ceramic clasic cu rezervor la vedere & capac soft-close',
        'price': 790, 'store': 'Dedeman', 'cam': 'bath7', 'phase': 'Shell',
        'url': 'https://www.dedeman.ro/ro/vase-wc/c/1087',
    },
    'furniture-bath7/b7-shower-niche': {
        'name': 'Baterie încastrată termostatată + pălărie tavan 242 cm + rigolă TECE 70 cm',
        'price': 2070, 'store': 'eMAG', 'cam': 'bath7', 'phase': 'Shell',
        'url': 'https://www.emag.ro/baterie-dus-termostatata-montaj-incastrat-negru-mat-hansgrohe-select-han15763670/pd/D1Q0Y1MBM/',
    },
    'furniture-bath7/b7-shower-door': {
        'name': 'Paravan duș pliabil 90° ramă neagră mată 80×80×200 cm (Belform)',
        'price': 1750, 'store': 'eMAG', 'cam': 'bath7', 'phase': 'Shell',
        'url': 'https://www.emag.ro/paravan-de-dus-pentagonal-belform-infinity-1-usa-batanta-geam-6mm-cu-dungi-negre-profil-negru-mat-80x80x200-cm-27cb2834/pd/DLXN6FMBM/',
    },
    'furniture-bath7/b7-ceiling-led': {
        'name': 'Plafonieră LED pătrată IP44 negru mat 30×30 cm (Baie mică)',
        'price': 185, 'store': 'eMAG', 'cam': 'bath7', 'phase': 'Shell',
        'url': 'https://www.emag.ro/search/plafoniere+led+baie',
    },

    # ================= HALLWAY, ENTRYWAY, PANTRY & LAUNDRY (furniture-extras) =================
    'furniture-extras/x-washtower': {
        'name': 'LG WashTower WT1210BBF (Spălare 12 kg + Uscare 10 kg)',
        'price': 7499, 'store': 'eMAG', 'cam': 'entry', 'phase': 'Move-In',
        'url': 'https://www.emag.ro/masina-de-spalat-rufe-cu-uscator-lg-spalare-12-kg-uscare-10-kg-1400-rpm-steam-turbowash-360-clasa-a-c-negru-negru-wt1210bbf/pd/DZHWM1YBM/',
    },
    'furniture-extras/x-coat-closet': {
        'name': 'Dulap cuier închis podea-tavan 100×45×268 cm (cașmir riflat)',
        'price': 4200, 'store': 'Custom RO', 'cam': 'entry', 'phase': 'Post Move-In',
        'url': BOM_MD_CUSTOM,
    },
    'furniture-extras/x-entryway-feature': {
        'name': 'Perete intrare: riflaje nuc + oglindă capsulă LED + consolă plutitoare',
        'price': 1916, 'store': 'eMAG + Dedeman', 'cam': 'entry', 'phase': 'Shell',
        'url': 'https://www.emag.ro/oglinda-pentru-baie-led-futura-model-capsula-50x100-cm-lumina-led-ambientala-rama-neagara-vopsita-buton-on-off-iluminare-in-3-nuante-protectie-ip44-f-1050/pd/DBTGM83BM/',
    },
    'furniture-extras/x-entry-mat': {
        'name': 'Covor intrare hol țesut iută-cașmir',
        'price': 250, 'store': 'IKEA RO', 'cam': 'entry', 'phase': 'Post Move-In',
        'url': 'https://www.ikea.com/ro/ro/cat/covoare-10653/',
    },
    'furniture-extras/x-robot-vacuum': {
        'name': 'Aspirator robot + stație autogolire — Roborock Qrevo Edge',
        'price': 4599, 'store': 'Altex', 'cam': 'entry', 'phase': 'Optional Tech',
        'url': 'https://altex.ro/aspirator-robot-roborock-qrevo-edge-t-qrevoedget-0-25l-autonomie-max-180-min-functie-mop-lidar-alb/cpd/QREVOEDGET/',
    },
    'furniture-extras/x-cat-litter': {
        'name': 'Litieră automată autocurățare — Petkit PuraMax 2',
        'price': 1759, 'store': 'Altex', 'cam': 'entry', 'phase': 'Optional Tech',
        'url': 'https://altex.ro/litiere/cpl/filtru/brand-3334/petkit/',
    },
    'furniture-extras/x-cubby-tower': {
        'name': 'Corp nișă hol 86×50×266 cm (litieră + pantofar + dulap substanțe)',
        'price': 3900, 'store': 'Custom RO', 'cam': 'entry', 'phase': 'Post Move-In',
        'url': BOM_MD_CUSTOM,
    },
    'furniture-extras/x-cat-feeder': {
        'name': 'Stație hrănire pisici: dispenser automat + fântână filtrată',
        'price': 540, 'store': 'eMAG', 'cam': 'entry', 'phase': 'Optional Tech',
        'url': 'https://www.emag.ro/litiere/brand/petkit/c',
    },
    'furniture-extras/x-pantry': {
        'name': 'Cămară Room 8: rafturi IKEA BOAXEL + aspirator Dyson V12',
        'price': 4049, 'store': 'IKEA RO + eMAG', 'cam': 'entry', 'phase': 'Post Move-In',
        'url': 'https://www.ikea.com/ro/ro/p/boaxel-combinatie-dulap-antracit-s89548973/',
    },

    # ================= MY OFFICE 3 (furniture-bedroom3 & bedroom3-extras & decor) =================
    'furniture-bedroom3/b3-desk': {
        'name': 'Birou JYSK STAUNING 80×160 cm negru mat (cod 3601336)',
        'price': 599, 'store': 'JYSK RO', 'cam': 'office3', 'phase': 'Owned',
        'url': 'https://jysk.ro/birou/birouri/birou-stauning-80x160-negru?article=3601336',
    },
    'furniture-bedroom3/b3-chair': {
        'name': 'Scaun ergonomic birou mesh negru cu tetieră',
        'price': 1200, 'store': 'eMAG', 'cam': 'office3', 'phase': 'Owned',
        'url': 'https://www.emag.ro/search/scaun+ergonomic+mesh+negru',
    },
    'furniture-bedroom3/b3-storage': {
        'name': 'Ansamblu depozitare 156 cm antracit/nuc (IKEA BESTÅ)',
        'price': 2100, 'store': 'IKEA RO', 'cam': 'office3', 'phase': 'Post Move-In',
        'url': 'https://www.ikea.com/ro/ro/cat/ansamble-de-depozitare-besta-55023/',
    },
    'furniture-bedroom3/b3-rug': {
        'name': 'Covor modern țesut gri-ovăz (200×150 cm)',
        'price': 550, 'store': 'IKEA RO', 'cam': 'office3', 'phase': 'Post Move-In',
        'url': 'https://www.ikea.com/ro/ro/cat/covoare-10653/',
    },
    'furniture-bedroom3/b3-rack': {
        'name': 'Rack server 19" 42U sticlă securizată + switch 2.5G + UPS',
        'price': 3500, 'store': 'eMAG', 'cam': 'office3', 'phase': 'Owned',
        'url': 'https://www.emag.ro/search/rack+server+42u',
    },
    'furniture-bedroom3/b3-airsoft-rack': {
        'name': 'Panou tactic perete pegboard LED (colecție airsoft)',
        'price': 450, 'store': 'IKEA RO', 'cam': 'office3', 'phase': 'Owned',
        'url': 'https://www.ikea.com/ro/ro/cat/panouri-perforate-skadis-37813/',
    },
    'furniture-bedroom3-extras/b3x-pc': {
        'name': 'Desktop PC Gaming/Workstation (i5-14400F / RTX 5060)',
        'price': 5800, 'store': 'eMAG', 'cam': 'office3', 'phase': 'Owned',
        'url': 'https://www.emag.ro/sistem-desktop-pc-gaming-a-powered-by-msi-cu-procesor-intelr-coretm-i5-14400f-pana-la-4-7ghz-16gb-ddr4-1tb-ssd-msi-geforce-rtxtm-5060-8g-shadow-2x-oc-8gb-gddr7-no-os-black-emag-lynx04intel-14400f5060-/pd/D6PX6Y7BM/',
    },
    'furniture-bedroom3-extras/b3x-monitor': {
        'name': 'Monitor curbat Samsung Odyssey G5 34" UWQHD 165 Hz',
        'price': 1264, 'store': 'eMAG', 'cam': 'office3', 'phase': 'Owned',
        'url': 'https://www.emag.ro/monitor-gaming-curbat-led-va-samsung-odyssey-34-wqhd-165hz-1ms-hdr10-1000r-free-sync-premium-display-port-hdmi-lc34g55twwrxen/pd/DSV19TMBM/',
    },
    'furniture-bedroom3-extras/b3x-keyboard': {
        'name': 'Tastatură mecanică Redragon Draconic K530 RGB',
        'price': 160, 'store': 'eMAG', 'cam': 'office3', 'phase': 'Owned',
        'url': 'https://www.emag.ro/tastatura-mecanica-gaming-redragon-draconic-tkl-pro-k530-rgb-brown-switches-5-0-bluetooth-2-4-ghz-wired-usb-type-c-k530rgb-pro-br/pd/DT00XZMBM/',
    },
    'furniture-bedroom3-extras/b3x-mouse': {
        'name': 'Mouse gaming Logitech G502 Hero (25.600 DPI)',
        'price': 200, 'store': 'eMAG', 'cam': 'office3', 'phase': 'Owned',
        'url': 'https://www.emag.ro/mouse-gaming-logitech-g502-hero-25-600-dpi-negru-910-005470/pd/D077JCBBM/',
    },
    'furniture-bedroom3-extras/b3x-headset': {
        'name': 'Căști gaming HyperX Cloud Alpha',
        'price': 250, 'store': 'eMAG', 'cam': 'office3', 'phase': 'Owned',
        'url': 'https://www.emag.ro/casti-gaming-hyperx-cloud-alpha-drivere-50mm-dual-chamber-microfon-detasabil-cu-noise-cancelling-certificat-discord-teamspeak-spuma-cu-memorie-multiplatforma-negru-rosu-4p5l1am-abb/pd/DTNT1FMBM/',
    },
    'furniture-bedroom3-extras/b3x-mousepad': {
        'name': 'Mousepad gaming XXL RGB LUVLU (800×300 mm)',
        'price': 63, 'store': 'eMAG', 'cam': 'office3', 'phase': 'Owned',
        'url': 'https://www.emag.ro/mousepad-profesional-xxl-gaming-cu-iluminare-rgb-luvlutm-11-moduri-de-lumini-led-suprafata-moale-si-rezistenta-la-stropire-baza-anti-alunecare-cauciucata-margini-cusute-cablu-usb-inclus-800x300x4mm-ne/pd/DD12Q5YBM/',
    },
    'furniture-bedroom3-extras/b3x-pot-s': {
        'name': 'Ghiveci suspendat IKEA CHILISTRÅN alb 12 cm',
        'price': 70, 'store': 'IKEA RO', 'cam': 'office3', 'phase': 'Post Move-In',
        'url': 'https://www.ikea.com/ro/ro/p/chilistran-ghiveci-suspendat-interior-exterior-alb-70492264/',
    },
    'furniture-bedroom3-extras/b3x-pothos-s': {
        'name': 'Plantă suspendată IKEA FEJKA Golden Pothos',
        'price': 50, 'store': 'IKEA RO', 'cam': 'office3', 'phase': 'Post Move-In',
        'url': 'https://www.ikea.com/ro/ro/p/fejka-planta-artificiala-interior-exterior-golden-pothos-suspendata-40615271/',
    },
    'furniture-bedroom3-extras/b3x-bracket-s': {
        'name': 'Consolă perete ghiveci suspendat',
        'price': 35, 'store': 'IKEA RO', 'cam': 'office3', 'phase': 'Post Move-In',
        'url': 'https://www.ikea.com/ro/ro/p/chilistran-ghiveci-suspendat-interior-exterior-alb-70492264/',
    },
    'furniture-decor/b3-led-ring': {
        'name': 'Aplică LED circulară IKEA VARMBLIXT Ø50 cm',
        'price': 349, 'store': 'IKEA RO', 'cam': 'office3', 'phase': 'Post Move-In',
        'url': 'https://www.ikea.com/ro/ro/p/varmblixt-aplica-led-alb-metal-cerc-60531464/',
    },

    # ================= FIANCEE'S OFFICE 4 (furniture-bedroom4) =================
    'furniture-bedroom4/b4-desk': {
        'name': 'Birou JYSK STAUNING 80×160 cm negru mat (cod 3601336)',
        'price': 599, 'store': 'JYSK RO', 'cam': 'office4', 'phase': 'Owned',
        'url': 'https://jysk.ro/birou/birouri/birou-stauning-80x160-negru?article=3601336',
    },
    'furniture-bedroom4/b4-chair': {
        'name': 'Fotoliu rotativ birou crem bouclé — Davik',
        'price': 1390, 'store': 'eMAG', 'cam': 'office4', 'phase': 'Post Move-In',
        'url': 'https://www.emag.ro/fotoliu-rotativ-davik-boucle-crem-487724/pd/DSMJW73BM/',
    },
    'furniture-bedroom4/b4-couch': {
        'name': 'Canapea extensibilă 2 locuri albastru închis — Mebligo (148×87 cm)',
        'price': 1450, 'store': 'eMAG', 'cam': 'office4', 'phase': 'Post Move-In',
        'url': 'https://www.emag.ro/canapea-2-persoane-mebligo-functie-de-somn-albastru-inchis-148x87cm-5902560236675/pd/DL0WM5YBM/',
    },
    'furniture-bedroom4/b4-vinsetto': {
        'name': 'Dulap mobil birou Vinsetto 80×40×66 cm negru (924-056V80BK)',
        'price': 549, 'store': 'eMAG', 'cam': 'office4', 'phase': 'Owned',
        'url': 'https://www.emag.ro/dulap-pentru-birou-vinsetto-pal-2-sertare-2-rafturi-deschise-80x40x66cm-negru-924-056v80bk/pd/DF7P0LYBM/',
    },
    'furniture-bedroom4/b4-setup': {
        'name': 'Setup birou: Laptop aluminiu + Monitor Odyssey 34" + stand',
        'price': 5764, 'store': 'eMAG', 'cam': 'office4', 'phase': 'Owned',
        'url': 'https://www.emag.ro/monitor-gaming-curbat-led-va-samsung-odyssey-34-wqhd-165hz-1ms-hdr10-1000r-free-sync-premium-display-port-hdmi-lc34g55twwrxen/pd/DSV19TMBM/',
    },
    'furniture-bedroom4/b4-gallery-wall': {
        'name': 'Oglindă înaltă arcuită LED 170 cm + consolă cașmir & polițe stejar',
        'price': 1850, 'store': 'eMAG', 'cam': 'office4', 'phase': 'Post Move-In',
        'url': 'https://www.emag.ro/search/oglinda+arc+led',
    },
    'furniture-bedroom4/b4-desk-wall': {
        'name': 'Perete accent birou riflaje nuc + 2 polițe plutitoare LED',
        'price': 956, 'store': 'Dedeman', 'cam': 'office4', 'phase': 'Shell',
        'url': 'https://www.dedeman.ro/ro/riflaj-decorativ-tip-panou-acustic-mdf-nuc-2400-x-600-x-21-mm/p/4025886',
    },
    'furniture-bedroom4/b4-lamp': {
        'name': 'Lampadar modern negru-auriu cu 3 globuri sticlă opal',
        'price': 420, 'store': 'eMAG', 'cam': 'office4', 'phase': 'Move-In',
        'url': 'https://www.emag.ro/search/lampadar+globuri',
    },
    'furniture-bedroom4/b4-side-table': {
        'name': 'Măsuță laterală rotundă + veioză ciupercă LED dimabilă',
        'price': 490, 'store': 'eMAG', 'cam': 'office4', 'phase': 'Post Move-In',
        'url': 'https://www.emag.ro/veioza-led-ciuperca-lampa-de-birou-dimabila-alba-822565177474/pd/D5FH483BM/',
    },
    'furniture-bedroom4/b4-art': {
        'name': 'Tablou minimalist relief alb 90×70 cm + 2 aplice LED aurii',
        'price': 610, 'store': 'eMAG', 'cam': 'office4', 'phase': 'Post Move-In',
        'url': 'https://www.emag.ro/aplica-de-perete-led-led-orientabila-negru-cu-auriu-o140x75mm-36988/pd/DZLJX4YBM/',
    },
    'furniture-bedroom4/b4-rug': {
        'name': 'Covor pufos crem-bej textură organică (200×150 cm)',
        'price': 580, 'store': 'eMAG', 'cam': 'office4', 'phase': 'Post Move-In',
        'url': 'https://www.emag.ro/search/covor+pufos+crem+200x150',
    },

    # ================= HEATING & AIR CONDITIONING (furniture-heating) =================
    'furniture-heating/rad-living': {
        'name': 'Calorifer vertical design 52×180 cm — Kermi Verteo + robineți negri',
        'price': 1565, 'store': 'Romstal', 'cam': 'living', 'phase': 'Shell',
        'url': 'https://www.romstal.ro/calorifer-otel-kermi-verteo-line-alim-inf-centrala-22-1800x500-2258-w.html',
    },
    'furniture-heating/rad-kitchen': {
        'name': 'Calorifer vertical slim 44×160 cm (Bucătărie) + robineți negri',
        'price': 1565, 'store': 'Romstal', 'cam': 'kitchen', 'phase': 'Shell',
        'url': 'https://www.romstal.ro/calorifer-otel-kermi-verteo-line-alim-inf-centrala-22-1800x500-2258-w.html',
    },
    'furniture-heating/rad-hall': {
        'name': 'Calorifer vertical slim 44×160 cm (Hol intrare) + robineți negri',
        'price': 1565, 'store': 'Romstal', 'cam': 'entry', 'phase': 'Shell',
        'url': 'https://www.romstal.ro/calorifer-otel-kermi-verteo-line-alim-inf-centrala-22-1800x500-2258-w.html',
    },
    'furniture-heating/rad-bedroom2': {
        'name': 'Calorifer oțel panou plat 115×60 cm (Dormitor) + robineți negri',
        'price': 755, 'store': 'Romstal', 'cam': 'master', 'phase': 'Shell',
        'url': 'https://www.romstal.ro/marea-renovare-calorifere',
    },
    'furniture-heating/rad-office3': {
        'name': 'Calorifer oțel panou plat 90×60 cm (Birou 3) + robineți negri',
        'price': 755, 'store': 'Romstal', 'cam': 'office3', 'phase': 'Shell',
        'url': 'https://www.romstal.ro/marea-renovare-calorifere',
    },
    'furniture-heating/rad-office4': {
        'name': 'Calorifer oțel panou plat 90×60 cm (Birou 4) + robineți negri',
        'price': 755, 'store': 'Romstal', 'cam': 'office4', 'phase': 'Shell',
        'url': 'https://www.romstal.ro/marea-renovare-calorifere',
    },
    'furniture-heating/rad-bath7': {
        'name': 'Calorifer portprosop negru mat 38×110 cm (Baie mică) + robineți negri',
        'price': 705, 'store': 'Dedeman', 'cam': 'bath7', 'phase': 'Shell',
        'url': 'https://www.dedeman.ro/ro/calorifere-de-baie/c/1412',
    },
    'furniture-heating/rad-bath6-feed': {
        'name': 'Racord încălzire + set robineți negri Lazzarini (Baie mare)',
        'price': 215, 'store': 'Romstal', 'cam': 'bath6', 'phase': 'Shell',
        'url': 'https://www.romstal.ro/set-robineti-calorifer-tur-termostatabil-retur-negru-mat-lazzarini-d-3-4-ek.html',
    },
    'furniture-heating/ac-living': {
        'name': 'Aer condiționat Gree Muse 12.000 BTU Wi-Fi Inverter (Living)',
        'price': 2399, 'store': 'Altex', 'cam': 'living', 'phase': 'Post Move-In',
        'url': 'https://altex.ro/aer-conditionat-gree-muse-12000btu-a-a-wi-fi-functie-incalzire-inverter-kit-instalare-inclus-alb/cpd/AERGWH12AFB/',
    },
    'furniture-heating/ac-office3': {
        'name': 'Aer condiționat Gree 9.000 BTU Wi-Fi Inverter (Birou 3)',
        'price': 1999, 'store': 'eMAG', 'cam': 'office3', 'phase': 'Post Move-In',
        'url': 'https://www.emag.ro/aparate_aer_conditionat/brand/gree/c',
    },
    'furniture-heating/ac-office4': {
        'name': 'Aer condiționat Gree 9.000 BTU Wi-Fi Inverter (Birou 4)',
        'price': 1999, 'store': 'eMAG', 'cam': 'office4', 'phase': 'Post Move-In',
        'url': 'https://www.emag.ro/aparate_aer_conditionat/brand/gree/c',
    },

    # ================= BALCONIES (furniture-balconies) =================
    'furniture-balconies/bc13-modern-lounge': {
        'name': 'Balcon Living: Fotoliu cașmir + măsuță stejar + taburet + măslin',
        'price': 1450, 'store': 'eMAG', 'cam': 'balcony', 'phase': 'PS6 2028+',
        'url': 'https://www.emag.ro/search/set+mobilier+balcon+modern',
    },
    'furniture-balconies/bc14-lounge-south': {
        'name': 'Balcon Lung Sud: Colțar paleți lemn + perne antracit',
        'price': 850, 'store': 'eMAG', 'cam': 'office4', 'phase': 'PS6 2028+',
        'url': 'https://www.emag.ro/search/perne+paleti+antracit',
    },
    'furniture-balconies/bc14-lounge-north': {
        'name': 'Balcon Lung Nord: Colțar paleți lemn + perne antracit',
        'price': 850, 'store': 'eMAG', 'cam': 'office3', 'phase': 'PS6 2028+',
        'url': 'https://www.emag.ro/search/perne+paleti+antracit',
    },
    'furniture-balconies/bc14-slats-lights': {
        'name': 'Placare parapet riflaje lemn + jardiniere + ghirlandă Edison + RUNNEN',
        'price': 1900, 'store': 'IKEA RO', 'cam': 'office3', 'phase': 'PS6 2028+',
        'url': 'https://www.ikea.com/ro/ro/p/runnen-podea-de-exterior-acacia-60518486/',
    },
}


def load_full_bom_categories():
    """Import the single-source-of-truth 10-category Romanian BOM from budget/generate_budget_docs.py."""
    budget_dir = Path(__file__).resolve().parent.parent / 'budget'
    if str(budget_dir) not in sys.path:
        sys.path.insert(0, str(budget_dir))
    try:
        import generate_budget_docs as gbd
        cats = []
        for cat in gbd.CATEGORIES:
            items = []
            for name, spec, phase, qty, unit, unit_ron, retailer, url, notes in cat['items']:
                line_ron = int(round(qty * unit_ron))
                items.append({
                    'name': name,
                    'spec': spec,
                    'phase': phase,
                    'qty': f'{qty:g} {unit}',
                    'price': line_ron,
                    'store': retailer,
                    'url': url or BOM_MD_CUSTOM,
                })
            cats.append({
                'short': cat['short'],
                'title': cat['title'],
                'total': sum(x['price'] for x in items),
                'items': items,
            })
        return cats
    except Exception as ex:
        print('WARN: could not load budget/generate_budget_docs.py:', ex)
        return []
