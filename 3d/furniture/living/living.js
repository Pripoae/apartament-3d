// Living room (room 1) furniture: page code template for build_living.py (it fills in the pieces, models and Draco path).
import { GLTFLoader } from 'three/addons/loaders/GLTFLoader.js';
import { DRACOLoader } from 'three/addons/loaders/DRACOLoader.js';
const PIECES = __PIECES__;
const MODELS = __MODELS__;
while (!window.__ready) await new Promise(r => setTimeout(r, 50));
const { THREE, W, group, registerInteractable } = window.__app;
const reg = cfg => registerInteractable?.(cfg);
const drInMat = new THREE.MeshStandardMaterial({ color: 0xd5c8ba, roughness: 0.74, metalness: 0.02 });
const draco = new DRACOLoader().setDecoderPath('__DRACO__');
const loader = new GLTFLoader().setDRACOLoader(draco);
const buf = b64 => Uint8Array.from(atob(b64), c => c.charCodeAt(0)).buffer;
const parsed = {};
for (const [name, b64] of Object.entries(MODELS))
  parsed[name] = await new Promise((res, rej) => loader.parse(buf(b64), '', res, rej));

const mesh = (geo, mat, x = 0, y = 0, z = 0) => { const m = new THREE.Mesh(geo, mat); m.position.set(x, y, z); return m; };
const std = (color, roughness = 0.5, metalness = 0) => new THREE.MeshStandardMaterial({ color, roughness, metalness });

// pieces drawn from code: local +z = front, origin = footprint centre (TV: panel centre)
const DRAW = {
  tv(d) {                                    // ultra-slim wall-mounted flagship OLED cinema TV with subtle warm bias glow
    const w = d.w / 1000, h = d.h / 1000, D = d.d / 1000, g = new THREE.Group();
    const black = std(0x111214, 0.35, 0.35), metal = std(0x2e3035, 0.35, 0.8);
    const glass = new THREE.MeshPhysicalMaterial({ color: 0x05070b, roughness: 0.05, metalness: 0.12, clearcoat: 1, clearcoatRoughness: 0.02, reflectivity: 0.7 });
    const bias = new THREE.MeshBasicMaterial({ color: 0xffd29d, transparent: true, opacity: 0.22, toneMapped: false });
    g.add(mesh(new THREE.BoxGeometry(w, h, D * 0.45), black, 0, 0, D * 0.28));                       // razor-thin frame
    g.add(mesh(new THREE.BoxGeometry(w * 0.86, h * 0.82, D * 0.38), black, 0, 0, -D * 0.14));      // slim rear housing
    g.add(mesh(new THREE.BoxGeometry(0.65, 0.38, D * 0.16), metal, 0, 0, -D * 0.42));              // wide VESA wall mount
    g.add(mesh(new THREE.PlaneGeometry(w - 0.014, h - 0.014), glass, 0, 0, D * 0.51));             // edge-to-edge OLED screen
    const glow = mesh(new THREE.PlaneGeometry(w + 0.08, h + 0.08), bias, 0, 0, -D * 0.48);         // subtle warm bias backlight
    glow.rotation.y = Math.PI; g.add(glow);
    return g;
  },
  'tv-wall'(d) {                             // feature TV wall: floor-to-ceiling muted smoked-oak vertical wood slats, soft sand backdrop & LED floating shelves
    const w = d.w / 1000, h = d.h / 1000, g = new THREE.Group();
    const felt = std(0x2d2723, 0.95), slatWood = std(0x756152, 0.58, 0.03), walnut = std(0x786455, 0.56, 0.03);
    const camel = std(0xcbb9a7, 0.92), green = std(0x4a6b44, 0.86), pot = std(0x947664, 0.56);
    const led = new THREE.MeshBasicMaterial({ color: 0xffd296, toneMapped: false });
    // Note: rot_deg = 180 -> local +x = WEST (window side), local -x = EAST (hall doorway side, left when facing TV!)
    const slatW = 0.50;
    // floor-to-ceiling vertical wood slat panel on the left (door side: x = -w/2 .. -w/2 + slatW)
    g.add(mesh(new THREE.BoxGeometry(slatW, h, 0.012), felt, -w / 2 + slatW / 2, h / 2, 0.006));
    const nSlats = 14, pitch = slatW / nSlats;
    for (let i = 0; i < nSlats; i++) {
      const sx = -w / 2 + (i + 0.5) * pitch;
      g.add(mesh(new THREE.BoxGeometry(pitch * 0.56, h, 0.024), slatWood, sx, h / 2, 0.022));
    }
    // warm camel accent backdrop behind TV & shelves (x = -w/2 + slatW .. w/2)
    const backW = w - slatW;
    g.add(mesh(new THREE.BoxGeometry(backW, h, 0.014), camel, -w / 2 + slatW + backW / 2, h / 2, 0.007));
    // long glowing floating top shelf spanning from the slats to the window wall (y = 1.94 m)
    const topW = w - 0.24, topY = 1.94, shD = 0.22;
    g.add(mesh(new THREE.BoxGeometry(topW, 0.034, shD), walnut, 0.08, topY, shD / 2 + 0.012));
    g.add(mesh(new THREE.BoxGeometry(topW - 0.04, 0.008, 0.012), led, 0.08, topY - 0.02, 0.024));
    // trailing potted plants & frames on the top floating shelf (matching reference photo)
    for (const px of [-0.62, 0.92]) {
      g.add(mesh(new THREE.CylinderGeometry(0.075, 0.06, 0.12, 16), pot, px, topY + 0.075, 0.11));
      g.add(mesh(new THREE.SphereGeometry(0.11, 14, 10), green, px, topY + 0.16, 0.12));
      for (let v = 0; v < 4; v++) {
        g.add(mesh(new THREE.CylinderGeometry(0.012, 0.007, 0.26 + v * 0.05, 6), green, px - 0.05 + v * 0.035, topY - 0.05 - v * 0.02, 0.19));
      }
    }
    // two framed photos on the top shelf
    g.add(mesh(new THREE.BoxGeometry(0.16, 0.21, 0.018), std(0xf2ebe2, 0.6), -0.10, topY + 0.12, 0.11));
    g.add(mesh(new THREE.BoxGeometry(0.12, 0.17, 0.006), std(0x8e7c6d, 0.8), -0.10, topY + 0.12, 0.12));
    g.add(mesh(new THREE.CylinderGeometry(0.05, 0.065, 0.16, 16), std(0x947664, 0.52), 0.35, topY + 0.095, 0.11));
    return g;
  },
  'tv-console'(d) {                          // FLOATING matte cashmere media console (20 cm off floor for robot vacuum!) + warm LED underglow
    const w = d.w / 1000, h = d.h / 1000, D = d.d / 1000, g = new THREE.Group();
    const floatH = 0.20;                     // 20 cm open clearance underneath for robot vacuum — ZERO legs!
    const cy = floatH + h / 2;
    const cash = std(0xe4d3c6, 0.72, 0.02), groove = std(0xc2ae9d, 0.85, 0.02);
    const led = new THREE.MeshBasicMaterial({ color: 0xffd59c, toneMapped: false });
    // HOLLOW floating cashmere cabinet carcass + 3 stocked push-to-open drawers!
    const tC = 0.018;
    g.add(mesh(new THREE.BoxGeometry(w, tC, D - 0.02), cash, 0, floatH + h - tC / 2, -0.01));          // top
    g.add(mesh(new THREE.BoxGeometry(w, tC, D - 0.02), cash, 0, floatH + tC / 2, -0.01));              // bottom
    g.add(mesh(new THREE.BoxGeometry(w, h, 0.016), cash, 0, cy, -D / 2 + 0.008));                      // back
    for (const sx of [-w / 2 + tC / 2, w / 2 - tC / 2])
      g.add(mesh(new THREE.BoxGeometry(tC, h, D - 0.02), cash, sx, cy, -0.01));                        // left/right
    for (const sx of [-w / 6, w / 6])
      g.add(mesh(new THREE.BoxGeometry(0.014, h - tC * 2, D - 0.04), drInMat, sx, cy, -0.014));        // inner dividers
    const dw = (w - 0.012) / 3, bd = D - 0.06;
    const tvNames = ['TV Console Left Drawer', 'TV Console Center Drawer', 'TV Console Right Drawer'];
    const blkP = std(0x1b1d22, 0.35, 0.45), whtP = std(0xf2f0ec, 0.35, 0.08), psBlue = std(0x1f5ca8, 0.45, 0.06);
    const cork = std(0xb99166, 0.85, 0.02), gameTerr = std(0xb2573d, 0.72), gameGrn = std(0x3f6b53, 0.72);
    for (let i = 0; i < 3; i++) {
      const dr = new THREE.Group();
      dr.position.set(-w / 2 + 0.006 + (i + 0.5) * dw, cy, D / 2 - 0.010);
      dr.add(mesh(new THREE.BoxGeometry(dw - 0.005, h - 0.006, 0.020), cash, 0, 0, 0));
      dr.add(mesh(new THREE.BoxGeometry(dw - 0.04, 0.012, bd), drInMat, 0, -h / 2 + 0.024, -bd / 2 - 0.010));
      dr.add(mesh(new THREE.BoxGeometry(0.012, h * 0.58, bd), drInMat, -dw / 2 + 0.024, -0.018, -bd / 2 - 0.010));
      dr.add(mesh(new THREE.BoxGeometry(0.012, h * 0.58, bd), drInMat, dw / 2 - 0.024, -0.018, -bd / 2 - 0.010));
      dr.add(mesh(new THREE.BoxGeometry(dw - 0.04, h * 0.58, 0.012), drInMat, 0, -0.018, -bd - 0.004));
      const y0 = -h / 2 + 0.030, zM = -bd / 2 - 0.010;
      if (i === 0) {
        // Left Drawer: 2 PS5 controllers + stacked blue PS5 game cases + coiled USB-C cable
        for (const cx of [-0.14, 0.06]) {
          dr.add(mesh(new THREE.BoxGeometry(0.14, 0.032, 0.085), whtP, cx, y0 + 0.018, zM + 0.03));
          dr.add(mesh(new THREE.BoxGeometry(0.08, 0.035, 0.045), blkP, cx, y0 + 0.020, zM + 0.045));
          for (const gx of [-0.048, 0.048]) {
            dr.add(mesh(new THREE.CylinderGeometry(0.018, 0.015, 0.055, 10), whtP, cx + gx, y0 + 0.016, zM + 0.065));
            dr.add(mesh(new THREE.CylinderGeometry(0.011, 0.011, 0.012, 10), blkP, cx + gx * 0.45, y0 + 0.039, zM + 0.042));
          }
        }
        for (let k = 0; k < 4; k++) {
          dr.add(mesh(new THREE.BoxGeometry(0.17, 0.015, 0.135), psBlue, 0.21, y0 + 0.008 + k * 0.017, zM - 0.02));
          dr.add(mesh(new THREE.BoxGeometry(0.165, 0.011, 0.13), whtP, 0.21, y0 + 0.008 + k * 0.017, zM - 0.018));
        }
        dr.add(mesh(new THREE.TorusGeometry(0.048, 0.006, 8, 20).rotateX(Math.PI / 2), blkP, -0.22, y0 + 0.008, zM - 0.08));
      } else if (i === 1) {
        // Center Drawer: Apple TV box + 2 sleek TV/soundbar remotes + stack of 4 cork coasters + HDMI reel
        dr.add(mesh(new THREE.BoxGeometry(0.10, 0.032, 0.10), blkP, -0.18, y0 + 0.016, zM - 0.04));
        for (const [rx, len] of [[-0.02, 0.17], [0.05, 0.14]]) {
          dr.add(mesh(new THREE.BoxGeometry(0.042, 0.014, len), blkP, rx, y0 + 0.008, zM + 0.01));
          dr.add(mesh(new THREE.CylinderGeometry(0.012, 0.012, 0.004, 12), std(0x6e737b, 0.3, 0.7), rx, y0 + 0.016, zM - 0.02));
        }
        for (let c = 0; c < 4; c++)
          dr.add(mesh(new THREE.CylinderGeometry(0.046, 0.046, 0.007, 18), cork, 0.20, y0 + 0.004 + c * 0.008, zM + 0.02));
        dr.add(mesh(new THREE.TorusGeometry(0.052, 0.007, 8, 22).rotateX(Math.PI / 2), blkP, 0.18, y0 + 0.012, zM - 0.09));
      } else {
        // Right Drawer: 2 board game boxes + over-ear headphones + deck of cards & notebook
        dr.add(mesh(new THREE.BoxGeometry(0.24, 0.048, 0.22), gameTerr, -0.14, y0 + 0.024, zM - 0.01));
        dr.add(mesh(new THREE.BoxGeometry(0.22, 0.038, 0.20), gameGrn, -0.14, y0 + 0.068, zM - 0.01));
        // Over-ear headphones resting flat
        dr.add(mesh(new THREE.TorusGeometry(0.072, 0.011, 8, 20, Math.PI).rotateX(Math.PI / 2), blkP, 0.16, y0 + 0.024, zM - 0.04));
        for (const ex of [0.095, 0.225])
          dr.add(mesh(new THREE.CylinderGeometry(0.038, 0.038, 0.032, 16), std(0x3a322e, 0.75), ex, y0 + 0.022, zM + 0.02));
        dr.add(mesh(new THREE.BoxGeometry(0.065, 0.022, 0.092), std(0xd8cbb8, 0.75), 0.16, y0 + 0.011, zM + 0.08));
      }
      g.add(dr);
      reg({ mesh: dr, pivot: dr, label: tvNames[i], kind: 'slideZ', openVal: D / 2 - 0.010 + 0.26, speed: 1.6 });
    }
    for (const sx of [-w / 6, w / 6]) g.add(mesh(new THREE.BoxGeometry(0.004, h - 0.012, 0.004), groove, sx, cy, D / 2 - 0.012));
    // warm LED underglow strip along the bottom rear so the floating effect glows softly
    g.add(mesh(new THREE.BoxGeometry(w - 0.10, 0.008, 0.014), led, 0, floatH - 0.004, -D / 2 + 0.05));
    // cozy styling on the floating console: white floral vase + candle on left, framed art on right
    const topY = floatH + h;
    g.add(mesh(new THREE.CylinderGeometry(0.06, 0.075, 0.18, 18), std(0xefe9e1, 0.4), -w / 2 + 0.24, topY + 0.09, 0.02));
    g.add(mesh(new THREE.SphereGeometry(0.11, 14, 12), std(0xfaf6ee, 0.9), -w / 2 + 0.24, topY + 0.22, 0.02));
    g.add(mesh(new THREE.CylinderGeometry(0.032, 0.032, 0.085, 14), led, -w / 2 + 0.42, topY + 0.042, 0.05));
    g.add(mesh(new THREE.BoxGeometry(0.16, 0.20, 0.018), std(0x786455, 0.65), w / 2 - 0.30, topY + 0.10, -0.04));
    return g;
  },
  'nesting-tables'() {                       // calm muted smoked-oak round drum coffee table + cream & subtle muted-clay ceramics
    const g = new THREE.Group();
    const oak = std(0x7c695a, 0.56, 0.03), oakDark = std(0x665549, 0.62, 0.03);
    const clay = std(0x947664, 0.54, 0.03), cash = std(0xebe2d9, 0.52, 0.02);
    g.add(mesh(new THREE.CylinderGeometry(0.24, 0.25, 0.34, 36), oakDark, 0, 0.17, 0));
    g.add(mesh(new THREE.CylinderGeometry(0.45, 0.45, 0.036, 42), oak, 0, 0.358, 0));
    g.add(mesh(new THREE.BoxGeometry(0.26, 0.028, 0.20), cash, -0.02, 0.39, 0.02));
    g.add(mesh(new THREE.SphereGeometry(0.075, 18, 14), cash, -0.08, 0.46, 0.02));
    g.add(mesh(new THREE.CylinderGeometry(0.03, 0.04, 0.06, 16), cash, -0.08, 0.54, 0.02));
    g.add(mesh(new THREE.SphereGeometry(0.082, 18, 14), clay, 0.08, 0.47, -0.04));
    g.add(mesh(new THREE.CylinderGeometry(0.032, 0.045, 0.09, 16), clay, 0.08, 0.57, -0.04));
    g.add(mesh(new THREE.CylinderGeometry(0.065, 0.045, 0.045, 20), oakDark, -0.18, 0.40, -0.09));
    return g;
  },
  'sofa-accents'() {                         // soft neutral linen/taupe pillows with subtle muted-clay & smoked-umber accents + muted taupe-clay throw
    const g = new THREE.Group();
    const clay = std(0x947664, 0.94), umber = std(0x635348, 0.94), linen = std(0xe5dbd0, 0.94), taupe = std(0xb8a493, 0.92);
    const pil = (mat, x, y, z, ry, rx = -0.25) => {
      const m = mesh(new THREE.SphereGeometry(1, 20, 14), mat, x, y, z);
      m.scale.set(0.21, 0.19, 0.075); m.rotation.set(rx, ry, 0); g.add(m);
    };
    pil(umber, -0.68, 0.58, -0.28,  0.30);
    pil(linen, -0.22, 0.57, -0.32,  0.08);
    pil(taupe,  0.34, 0.57, -0.32, -0.10);
    pil(clay,   0.84, 0.58, -0.26, -0.35);
    // draped soft muted-taupe knit throw over the front edge of the west chaise (cleanly clear of cushion surface & front lip)
    const th1 = mesh(new THREE.BoxGeometry(0.54, 0.032, 0.48), taupe, -0.74, 0.482, 0.56); th1.rotation.y = 0.06; g.add(th1);
    const th2 = mesh(new THREE.BoxGeometry(0.54, 0.36, 0.032), taupe, -0.74, 0.305, 0.79); th2.rotation.y = 0.06; g.add(th2);
    return g;
  },
  'folding-table'(d) {                       // ANIMATED foldable drop-leaf dining table + 4 unfolding dining chairs stored inside when folded!
    const L = d.w / 1000, fullD = d.d / 1000, H = d.h / 1000;
    const spineD = 0.34, leafD = (fullD - spineD) / 2, tTop = 0.028;
    const root = new THREE.Group();
    const mover = new THREE.Group(); root.add(mover);  // slides smoothly out from east wall (+z = west into living room)
    const oak = std(0x8e7967, 0.54, 0.03), oakD = std(0x6e5d50, 0.58, 0.03);
    const cash = std(0xe4d6c8, 0.74, 0.02), seatFab = std(0xdfd3c7, 0.92, 0.01);
    const steel = std(0x28292d, 0.4, 0.68), clay = std(0x947664, 0.54, 0.02);

    // 1. Center console spine (top + slender end legs + central storage bay that hides folded chairs)
    mover.add(mesh(new THREE.BoxGeometry(L, tTop, spineD), oak, 0, H - tTop / 2, 0));
    mover.add(mesh(new THREE.BoxGeometry(L - 0.08, 0.06, spineD - 0.04), cash, 0, H - tTop - 0.03, 0));
    for (const sx of [-L / 2 + 0.04, L / 2 - 0.04]) {
      mover.add(mesh(new THREE.BoxGeometry(0.042, H - tTop, spineD - 0.03), cash, sx, (H - tTop) / 2, 0));
      mover.add(mesh(new THREE.BoxGeometry(0.046, 0.03, spineD), oakD, sx, 0.015, 0));
    }
    mover.add(mesh(new THREE.BoxGeometry(L - 0.10, 0.022, spineD - 0.08), oakD, 0, 0.06, 0));   // bottom storage shelf for folded chairs
    // subtle permanent centerpiece perched on the fixed spine (stays put during folding!)
    mover.add(mesh(new THREE.CylinderGeometry(0.08, 0.06, 0.055, 22), clay, 0, H + 0.028, 0));
    mover.add(mesh(new THREE.SphereGeometry(0.06, 14, 12), std(0x4b6b45, 0.88), 0, H + 0.085, 0));

    // 2. Front (+z) and Rear (-z) hinged drop-leaves
    const leafF = new THREE.Group(); leafF.position.set(0, H - tTop / 2, spineD / 2);
    leafF.add(mesh(new THREE.BoxGeometry(L, tTop, leafD), oak, 0, 0, leafD / 2));
    for (const hx of [-L * 0.34, L * 0.34]) leafF.add(mesh(new THREE.BoxGeometry(0.05, 0.012, 0.024), steel, hx, -tTop / 2 - 0.004, 0));
    mover.add(leafF);

    const leafB = new THREE.Group(); leafB.position.set(0, H - tTop / 2, -spineD / 2);
    leafB.add(mesh(new THREE.BoxGeometry(L, tTop, leafD), oak, 0, 0, -leafD / 2));
    for (const hx of [-L * 0.34, L * 0.34]) leafB.add(mesh(new THREE.BoxGeometry(0.05, 0.012, 0.024), steel, hx, -tTop / 2 - 0.004, 0));
    mover.add(leafB);

    // 3. Swing-out gateleg supports under each leaf (4 total: 2 front, 2 rear)
    const gateLegs = [];
    for (const sz of [1, -1]) for (const sx of [-1, 1]) {
      const gl = new THREE.Group();
      gl.position.set(sx * (L / 2 - 0.22), 0, sz * (spineD / 2 - 0.04));
      const armLen = leafD - 0.04;
      // horizontal top rail + vertical support leg + lower brace (in local +x, swings out along z via rotation.y)
      const dir = -sx;
      gl.add(mesh(new THREE.BoxGeometry(armLen, 0.036, 0.026), oakD, dir * armLen / 2, H - tTop - 0.024, 0));
      gl.add(mesh(new THREE.BoxGeometry(0.032, H - tTop - 0.02, 0.032), oakD, dir * (armLen - 0.02), (H - tTop - 0.02) / 2, 0));
      gl.add(mesh(new THREE.BoxGeometry(armLen, 0.024, 0.02), oakD, dir * armLen / 2, 0.14, 0));
      mover.add(gl);
      gateLegs.push({ grp: gl, openRot: sz * sx * Math.PI / 2 });
    }

    // 4. Four sleek modern folding dining chairs (tuck flat inside spine when folded, glide out & unfold around table!)
    const chairs = [];
    const specs = [
      { tx: -0.38, tz:  0.58, ry: Math.PI, sx: -0.28, sz:  0.075 },
      { tx:  0.38, tz:  0.58, ry: Math.PI, sx:  0.28, sz:  0.075 },
      { tx: -0.38, tz: -0.58, ry: 0,       sx: -0.28, sz: -0.075 },
      { tx:  0.38, tz: -0.58, ry: 0,       sx:  0.28, sz: -0.075 },
    ];
    for (const sp of specs) {
      const ch = new THREE.Group();
      // Main backrest + front-to-back side stiles (tall frame)
      const mainF = new THREE.Group();
      for (const s of [-1, 1]) mainF.add(mesh(new THREE.BoxGeometry(0.024, 0.80, 0.024), steel, s * 0.19, 0.40, -0.04));
      mainF.add(mesh(new THREE.BoxGeometry(0.41, 0.16, 0.022), oak, 0, 0.72, -0.017));     // backrest mounted cleanly in front of steel stiles (zero z-fighting)
      mainF.add(mesh(new THREE.BoxGeometry(0.38, 0.02, 0.02), steel, 0, 0.18, -0.04));
      ch.add(mainF);
      // Hinged front leg scissor pair (folds flat against main frame when t = 0)
      const frontLeg = new THREE.Group(); frontLeg.position.set(0, 0.44, -0.03);
      for (const s of [-1, 1]) frontLeg.add(mesh(new THREE.BoxGeometry(0.022, 0.46, 0.022), steel, s * 0.175, -0.22, 0.18));
      frontLeg.add(mesh(new THREE.BoxGeometry(0.35, 0.018, 0.018), steel, 0, -0.26, 0.18));
      ch.add(frontLeg);
      // Hinged upholstered cashmere seat (flips up flat when folded, drops horizontal when unfolded!)
      const seatPiv = new THREE.Group(); seatPiv.position.set(0, 0.45, -0.02);
      seatPiv.add(mesh(new THREE.BoxGeometry(0.39, 0.034, 0.38), seatFab, 0, 0.017, 0.19));
      ch.add(seatPiv);
      mover.add(ch);
      chairs.push({ ch, mainF, frontLeg, seatPiv, ...sp });
    }

    // Smooth folding/unfolding animation controller
    const ss = (a, b, x) => { const k = Math.max(0, Math.min(1, (x - a) / (b - a))); return k * k * (3 - 2 * k); };
    const applyPose = t => {
      const pMove = ss(0.0, 0.42, t);
      const pLeaf = ss(0.24, 0.72, t);
      const pChair = ss(0.52, 1.0, t);
      const pUnfold = ss(0.68, 1.0, t);
      mover.position.z = pMove * 0.76;                       // glide 76 cm west off the east wall into dining position
      leafF.rotation.x = (1 - pLeaf) * (Math.PI / 2);        // front drop-leaf swings up from hanging vertical
      leafB.rotation.x = -(1 - pLeaf) * (Math.PI / 2);       // rear drop-leaf swings up from hanging vertical
      for (const g of gateLegs) g.grp.rotation.y = pLeaf * g.openRot;
      for (const c of chairs) {
        c.ch.position.set(
          c.sx + (c.tx - c.sx) * pChair,
          (1 - pChair) * 0.08,                               // sits cleanly on bottom storage shelf when tucked!
          c.sz + (c.tz - c.sz) * pChair
        );
        c.ch.rotation.y = c.ry;
        const sc = 0.74 + 0.26 * pChair;                     // neat compact fold fit inside spine height (0.72 m)
        c.ch.scale.set(sc, sc, 1);
        c.seatPiv.rotation.x = -(1 - pUnfold) * (Math.PI / 2 - 0.05);
        c.frontLeg.position.z = -0.03 - (1 - pUnfold) * 0.16;
        c.frontLeg.rotation.x = (1 - pUnfold) * 0.35;
      }
    };

    let state = 0, target = 0, raf = 0, lastT = 0;
    const syncBtn = () => {
      const b = document.getElementById('tableBtn');
      if (!b) return;
      b.textContent = target > 0.5 ? '🍽️ Pliază masa' : '🍽️ Extinde masa';
      b.style.background = target > 0.5 ? 'rgba(148,118,100,0.28)' : 'transparent';
      b.style.borderColor = target > 0.5 ? '#947664' : 'var(--line)';
    };
    const tick = now => {
      const dt = Math.min(0.05, (now - lastT) / 1000); lastT = now;
      const step = dt / 1.35;                                // smooth 1.35 s choreographed animation
      if (state < target) state = Math.min(target, state + step);
      else if (state > target) state = Math.max(target, state - step);
      applyPose(state);
      window.__app.markShadowsDirty?.();
      if (Math.abs(state - target) > 1e-4) raf = requestAnimationFrame(tick);
      else raf = 0;
    };
    const setOpen = (open, instant = false) => {
      target = open ? 1 : 0;
      syncBtn();
      if (instant) {
        if (raf) { cancelAnimationFrame(raf); raf = 0; }
        state = target; applyPose(state); window.__app.markShadowsDirty?.();
        return;
      }
      if (!raf) { lastT = performance.now(); raf = requestAnimationFrame(tick); }
    };
    applyPose(0);                                            // start cleanly folded against the east wall!
    window.__setDiningTable = setOpen;
    window.__toggleDiningTable = () => setOpen(target < 0.5);
    reg({ mesh: mover, pivot: mover, label: 'Living Dining Table', kind: 'custom', isOpen: () => target > 0.5, toggle: () => setOpen(target < 0.5) });

    // Inject interactive '🍽️ Extinde masa' toggle button into #ui
    const ui = document.getElementById('ui');
    if (ui && !document.getElementById('tableBtn')) {
      const btn = document.createElement('button');
      btn.id = 'tableBtn';
      btn.textContent = '🍽️ Extinde masa';
      btn.title = 'Animează extinderea / plierea mesei de dining și a celor 4 scaune din living';
      btn.style.marginLeft = '4px';
      btn.onclick = () => window.__toggleDiningTable();
      const anchor = document.getElementById('pipesBtn') || document.getElementById('top');
      if (anchor) anchor.insertAdjacentElement('afterend', btn);
      else ui.appendChild(btn);
    }
    return root;
  },
  'espresso-credenza'(d) {                   // light matte cashmere credenza with subtle smoked-oak top/fluted trim + muted clay vase & brass mushroom lamp
    const w = d.w / 1000, D = d.d / 1000, h = d.h / 1000, g = new THREE.Group();
    const cash = std(0xe4d6c8, 0.72, 0.02), cashFlute = std(0xd4c5b6, 0.78, 0.02);
    const oak = std(0x786455, 0.56, 0.03), clay = std(0x947664, 0.52, 0.03);
    const brass = std(0xc4a986, 0.3, 0.76), led = new THREE.MeshBasicMaterial({ color: 0xffd596, toneMapped: false });
    const legH = 0.14, bodyH = h - legH, cy = legH + bodyH / 2;
    g.add(mesh(new THREE.BoxGeometry(w - 0.06, legH, D - 0.06), oak, 0, legH / 2, 0));
    // HOLLOW Credenza carcass with inner shelf, center divider & stocked bar/glassware/books/baskets!
    const cT = 0.020;
    g.add(mesh(new THREE.BoxGeometry(w, bodyH, 0.016), cash, 0, cy, -D / 2 + 0.008));                    // back
    g.add(mesh(new THREE.BoxGeometry(w, cT, D - 0.024), cash, 0, legH + cT / 2, -0.012));                // bottom deck
    for (const sx of [-w / 2 + cT / 2, w / 2 - cT / 2])
      g.add(mesh(new THREE.BoxGeometry(cT, bodyH, D - 0.024), cash, sx, cy, -0.012));                    // left/right sides
    g.add(mesh(new THREE.BoxGeometry(0.016, bodyH - cT * 2, D - 0.044), drInMat, 0, cy, -0.016));        // center divider
    g.add(mesh(new THREE.BoxGeometry(w - 0.04, 0.018, D - 0.05), oak, 0, cy, -0.015));                   // mid shelf
    g.add(mesh(new THREE.BoxGeometry(w + 0.01, 0.026, D + 0.01), oak, 0, h - 0.013, 0));                 // oak top slab
    // Stocked interior: Left-Bottom = wine/spirits & cocktail shaker; Left-Top = crystal wine glasses & decanter
    const botY = legH + cT, shY = cy + 0.009;
    const wineGrn = new THREE.MeshPhysicalMaterial({ color: 0x1d4026, roughness: 0.14, metalness: 0.05, clearcoat: 0.9 });
    const amberGl = new THREE.MeshPhysicalMaterial({ color: 0x7c4516, roughness: 0.16, metalness: 0.05, clearcoat: 0.9 });
    const cryGl = new THREE.MeshPhysicalMaterial({ color: 0xedf6fa, roughness: 0.06, metalness: 0.08, transparent: true, opacity: 0.52 });
    const lblMat = std(0xf2e9dc, 0.78), baskM = std(0xc4ac90, 0.92), linM = std(0xefe7dd, 0.94);
    for (let b = 0; b < 4; b++) {
      const bx = -w * 0.40 + b * 0.092, bz = (b % 2 === 0 ? -0.04 : 0.04);
      const bMat = b === 2 ? amberGl : wineGrn;
      g.add(mesh(new THREE.CylinderGeometry(0.034, 0.036, 0.17, 14), bMat, bx, botY + 0.085, bz));
      g.add(mesh(new THREE.CylinderGeometry(0.012, 0.033, 0.06, 14), bMat, bx, botY + 0.20, bz));
      g.add(mesh(new THREE.CylinderGeometry(0.013, 0.013, 0.04, 12), brass, bx, botY + 0.245, bz));
      g.add(mesh(new THREE.CylinderGeometry(0.0355, 0.0355, 0.065, 14), lblMat, bx, botY + 0.095, bz));
    }
    g.add(mesh(new THREE.CylinderGeometry(0.038, 0.030, 0.19, 16), std(0xd0d4da, 0.22, 0.88), -0.08, botY + 0.095, 0.02));
    // Left-Top: 4 wine glasses + whisky decanter
    for (let gl = 0; gl < 4; gl++) {
      const gx = -w * 0.40 + gl * 0.088, gz = (gl % 2 === 0 ? -0.05 : 0.05);
      g.add(mesh(new THREE.CylinderGeometry(0.028, 0.028, 0.005, 14), cryGl, gx, shY + 0.003, gz));
      g.add(mesh(new THREE.CylinderGeometry(0.004, 0.004, 0.09, 8), cryGl, gx, shY + 0.05, gz));
      g.add(mesh(new THREE.CylinderGeometry(0.032, 0.022, 0.085, 14), cryGl, gx, shY + 0.135, gz));
    }
    g.add(mesh(new THREE.BoxGeometry(0.085, 0.15, 0.085), cryGl, -0.08, shY + 0.075, -0.02));
    g.add(mesh(new THREE.BoxGeometry(0.070, 0.075, 0.070), amberGl, -0.08, shY + 0.042, -0.02));
    g.add(mesh(new THREE.SphereGeometry(0.022, 12, 10), cryGl, -0.08, shY + 0.17, -0.02));
    // Right-Bottom: 2 woven seagrass baskets with folded linen napkins
    for (const bx of [w * 0.14, w * 0.36]) {
      g.add(mesh(new THREE.BoxGeometry(w * 0.19, 0.18, D - 0.12), baskM, bx, botY + 0.09, -0.01));
      g.add(mesh(new THREE.BoxGeometry(w * 0.16, 0.04, D - 0.16), linM, bx, botY + 0.19, -0.01));
    }
    // Right-Top: stacked coffee table art books + ceramic tray & scented candles
    const bkCols = [0x3d5548, 0xc9b8a3, 0x7c4836, 0x2a3342];
    for (let k = 0; k < 4; k++)
      g.add(mesh(new THREE.BoxGeometry(0.24 - k * 0.012, 0.026, 0.19), std(bkCols[k], 0.78), w * 0.16, shY + 0.013 + k * 0.028, -0.02));
    g.add(mesh(new THREE.CylinderGeometry(0.085, 0.085, 0.014, 18), lblMat, w * 0.37, shY + 0.007, 0));
    g.add(mesh(new THREE.CylinderGeometry(0.032, 0.032, 0.085, 14), amberGl, w * 0.35, shY + 0.056, -0.02));
    g.add(mesh(new THREE.CylinderGeometry(0.026, 0.026, 0.068, 14), clay, w * 0.40, shY + 0.048, 0.03));
    const doorW = (w - 0.012) / 2, slatsPerDoor = 11, sw = (doorW - 0.02) / slatsPerDoor;
    for (const s of [-1, 1]) {
      const piv = new THREE.Group(); piv.position.set(s * (w / 2 - 0.004), cy, D / 2 - 0.012);
      const cxD = -s * doorW / 2;
      piv.add(mesh(new THREE.BoxGeometry(doorW - 0.004, bodyH - 0.012, 0.016), cash, cxD, 0, 0));
      for (let i = 0; i < slatsPerDoor; i++) {
        piv.add(mesh(new THREE.BoxGeometry(sw * 0.58, bodyH - 0.04, 0.010), cashFlute, cxD - (doorW - 0.02) / 2 + (i + 0.5) * sw, 0, 0.010));
      }
      g.add(piv);
      reg({ mesh: piv, pivot: piv, label: s < 0 ? 'Living Credenza Left Door' : 'Living Credenza Right Door', kind: 'hingeY', openVal: s * Math.PI * 0.55, speed: 4.2 });
    }
    // muted clay vase with greenery + warm brass dome/mushroom table lamp
    g.add(mesh(new THREE.SphereGeometry(0.115, 20, 16), clay, -w * 0.20, h + 0.115, 0));
    g.add(mesh(new THREE.CylinderGeometry(0.042, 0.052, 0.065, 16), clay, -w * 0.20, h + 0.24, 0));
    g.add(mesh(new THREE.SphereGeometry(0.17, 14, 12), std(0x4b6a44, 0.88), -w * 0.20, h + 0.37, 0));
    g.add(mesh(new THREE.CylinderGeometry(0.045, 0.06, 0.22, 18), brass, w * 0.28, h + 0.11, 0));
    g.add(mesh(new THREE.SphereGeometry(0.14, 22, 14, 0, Math.PI * 2, 0, Math.PI / 2), brass, w * 0.28, h + 0.20, 0));
    const bl = mesh(new THREE.CircleGeometry(0.12, 20).rotateX(Math.PI / 2), led, w * 0.28, h + 0.198, 0); bl.castShadow = false; g.add(bl);
    return g;
  },
  bike(d) {                                  // upright magnetic exercise bike, ~97 x 52 x 128 cm, flywheel at the front
    const g = new THREE.Group(), L = d.d / 1000, Wd = d.w / 1000;
    const silver = std(0xc3c7cc, 0.3, 0.75), black = std(0x1b1c1e, 0.45, 0.1), gloss = std(0x101113, 0.18, 0.2);
    const foam = std(0x222222, 0.9), accent = std(0xd6452f, 0.4, 0.1);
    const tube = (pts, r, mat) => g.add(new THREE.Mesh(new THREE.TubeGeometry(new THREE.CatmullRomCurve3(pts.map(p => new THREE.Vector3(...p))), 40, r, 12), mat));
    const cyl = (r, len, mat, x, y, z, axis = 'x') => {      // cylinder along the given axis
      const m = mesh(new THREE.CylinderGeometry(r, r, len, 28), mat, x, y, z);
      if (axis === 'x') m.rotation.z = Math.PI / 2; else if (axis === 'z') m.rotation.x = Math.PI / 2;
      g.add(m); return m;
    };
    const zf = L / 2 - 0.06, zr = -L / 2 + 0.06;               // front / rear base bars
    for (const z of [zf, zr]) {                                 // base bars with rubber end caps
      cyl(0.03, Wd - 0.06, silver, 0, 0.035, z);
      for (const s of [-1, 1]) cyl(0.034, 0.05, black, s * (Wd / 2 - 0.025), 0.035, z);
    }
    tube([[0, 0.05, zr], [0, 0.16, zr + 0.18], [0, 0.32, -0.08], [0, 0.40, 0.08]], 0.032, silver);   // rear frame up to the crank
    tube([[0, 0.05, zf], [0, 0.22, zf - 0.08], [0, 0.40, 0.12]], 0.032, silver);                       // front leg
    // flywheel housing (black disc, flat sides) with a red accent ring
    cyl(0.23, 0.11, gloss, 0, 0.42, 0.16);
    const ring = mesh(new THREE.TorusGeometry(0.205, 0.008, 8, 48), accent, 0.056, 0.42, 0.16); ring.rotation.y = Math.PI / 2; g.add(ring);
    const ring2 = ring.clone(); ring2.position.x = -0.056; g.add(ring2);
    // crank, cranks and pedals (opposite phase)
    cyl(0.035, 0.15, silver, 0, 0.38, -0.02);
    for (const s of [-1, 1]) {
      const a = s > 0 ? 0.6 : 0.6 + Math.PI, cx = 0, cy = 0.38 + Math.sin(a) * 0.17, cz = -0.02 + Math.cos(a) * 0.17;
      const crank = mesh(new THREE.BoxGeometry(0.022, 0.035, 0.19), silver, s * 0.09, (0.38 + cy) / 2, (-0.02 + cz) / 2);
      crank.rotation.x = -a; g.add(crank);
      const pedal = mesh(new THREE.BoxGeometry(0.11, 0.025, 0.07), black, s * 0.15, cy, cz); g.add(pedal);
      const strap = mesh(new THREE.BoxGeometry(0.09, 0.03, 0.012), accent, s * 0.15, cy + 0.025, cz); g.add(strap);
      void cx;
    }
    // seat post + saddle
    tube([[0, 0.40, -0.06], [0, 0.62, -0.15], [0, 0.86, -0.22]], 0.03, silver);
    cyl(0.036, 0.10, black, 0, 0.66, -0.165, 'y').rotation.x = -0.38;              // adjustment collar
    const saddle = new THREE.Group(); saddle.position.set(0, 0.90, -0.24);
    const s1 = mesh(new THREE.SphereGeometry(0.5, 24, 16), black); s1.scale.set(0.27, 0.11, 0.30); saddle.add(s1);
    const s2 = mesh(new THREE.SphereGeometry(0.5, 24, 16), black); s2.scale.set(0.09, 0.08, 0.20); s2.position.set(0, 0.005, 0.13); saddle.add(s2);
    g.add(saddle);
    // handlebar post, bar with foam grips, display
    tube([[0, 0.48, 0.10], [0, 0.80, 0.20], [0, 1.10, 0.26]], 0.03, silver);
    cyl(0.026, 0.30, silver, 0, 1.12, 0.26);
    for (const s of [-1, 1]) {
      tube([[s * 0.15, 1.12, 0.26], [s * 0.22, 1.15, 0.20], [s * 0.25, 1.20, 0.08], [s * 0.24, 1.23, -0.02]], 0.022, foam);
      cyl(0.024, 0.02, silver, s * 0.24, 1.23, -0.03, 'z');                         // grip end cap
    }
    const disp = new THREE.Group(); disp.position.set(0, 1.21, 0.29); disp.rotation.x = -0.6;
    disp.add(mesh(new THREE.BoxGeometry(0.19, 0.12, 0.04), black));
    const lcd = mesh(new THREE.PlaneGeometry(0.15, 0.075), new THREE.MeshStandardMaterial({ color: 0x9fd4c2, emissive: 0x2f8f74, emissiveIntensity: 0.9, roughness: 0.3 }), 0, 0.005, -0.0205);
    lcd.rotation.y = Math.PI; disp.add(lcd);                                          // screen faces the rider (towards -z)
    g.add(disp);
    return g;
  },
};

// a natural mix of books on each shelf: upright rows, a few leaning, now and then a small flat stack
function books(cfg, idPrefix) {
  const g = new THREE.Group(); g.name = idPrefix + '-books';
  let seed = cfg.seed || 7;
  const rnd = () => (seed = (seed * 16807) % 2147483647) / 2147483647;
  const COLORS = [0x8c2f2a, 0x2f4f6f, 0x3d6b4f, 0xc9a227, 0x5b3a6e, 0xd8d2c4, 0x1f2a36, 0xb5653a, 0x6f8fa6, 0x9a8f7a, 0x2c2c2c, 0xa33b55, 0xe7e1d2, 0x46705f];
  const mats = COLORS.map(c => std(c, 0.75));
  const W2 = cfg.inner_w / 2, depth = cfg.depth;
  for (const [ri, row] of cfg.rows.entries()) {
    const maxH = Math.min(row.clear - 0.025, 0.32), end = -W2 + (cfg.inner_w - 0.01) * row.fill;
    let x = -W2 + 0.01;
    while (x < end) {
      if (rnd() < 0.07 && end - x > 0.26) {                        // a small flat stack
        const n = 2 + Math.floor(rnd() * 3); let y = row.y;
        const sw = 0.17 + rnd() * 0.06;
        for (let k = 0; k < n; k++) {
          const t = 0.025 + rnd() * 0.02, b = mesh(new THREE.BoxGeometry(sw - k * 0.01, t, Math.min(depth - 0.03, 0.15 + rnd() * 0.06)), mats[Math.floor(rnd() * mats.length)], x + sw / 2, y + t / 2, cfg.z);
          b.rotation.y = (rnd() - 0.5) * 0.15; g.add(b); y += t;
        }
        x += sw + 0.01; continue;
      }
      const t = 0.016 + rnd() * 0.034, h = Math.max(0.15, maxH - rnd() * 0.12), dd = Math.min(depth - 0.02, 0.13 + rnd() * 0.08);
      const b = mesh(new THREE.BoxGeometry(t, h, dd), mats[Math.floor(rnd() * mats.length)]);
      if (rnd() < 0.05 && ri % 2 === 0) {                           // leaning on the previous book
        const a = 0.3; b.rotation.z = -a;
        b.position.set(x + Math.sin(a) * h / 2 + Math.cos(a) * t / 2, row.y + Math.cos(a) * h / 2 + Math.sin(a) * t / 2 - 0.004, cfg.z);
        x += Math.sin(a) * h + t + 0.01; g.add(b); x = end; continue;  // a leaning book ends the row
      }
      b.position.set(x + t / 2, row.y + h / 2, cfg.z + (rnd() - 0.5) * 0.01);
      g.add(b); x += t + 0.0015;
    }
  }
  return g;
}

const living = new THREE.Group(); living.name = 'furniture-living';
for (const p of PIECES) {
  const pivot = new THREE.Group(); pivot.name = p.id;
  if (p.kind) {
    pivot.add(DRAW[p.kind](p.dims_mm));
    pivot.position.copy(W(p.x, p.y, p.h || 0));
  } else {
    const model = parsed[p.model].scene.clone(true);
    model.scale.setScalar(p.scale);
    if (p.wall) model.rotation.x = p.flip * Math.PI / 2;           // stand the flat picture up: its face (+y) turns to +z
    const box = new THREE.Box3().setFromObject(model);
    const c = box.getCenter(new THREE.Vector3());
    model.position.set(-c.x, p.wall ? -c.y : -box.min.y, -c.z);     // footprint centre at the pivot, bottom on the floor
    pivot.add(model);
    if (p.books) pivot.add(books(p.books, p.id));
    pivot.position.copy(W(p.x, p.y, p.wall ? p.h : 0));              // wall pieces: h = centre height
  }
  pivot.rotation.y = p.rot_deg * Math.PI / 180;                      // world rotation.y = plan angle (CCW); front (+z) faces rot - 90
  living.add(pivot);
}
living.traverse(o => { if (o.isMesh) { o.castShadow = true; o.receiveShadow = true; } });
// follow the page's wall-cut slider ("Tăietură pereți"), so tall pieces don't stick out of a dollhouse cut
const Hw = window.__app.DATA.H.wall, cutIn = document.getElementById('cut');
const cutPlane = new THREE.Plane(new THREE.Vector3(0, -1, 0), Hw + 0.01);
const syncCut = () => { if (cutIn) cutPlane.constant = +cutIn.value >= Hw ? Hw + 0.01 : +cutIn.value; };
cutIn?.addEventListener('input', syncCut); syncCut();
living.traverse(o => { if (o.isMesh) for (const m of [].concat(o.material)) { m.clippingPlanes = [cutPlane]; m.clipShadows = true; } });
group.add(living);
draco.dispose();
window.__furnitureLiving = living;
window.__furnitureLivingReady = true;
