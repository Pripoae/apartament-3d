#!/usr/bin/env python3
"""One-command pipeline:
1. Exports the current 3D apartment (including PBR floor/wall textures & all furniture) to blender/apartament.glb.
2. Runs Blender in background mode to build blender/apartament.blend configured for AMD RX 9070 XT
   (Cycles HIP / HIP-RT + OpenImageDenoise + EEVEE Next + Nishita Physical Sky + 34 room cameras).

Usage:
  apartament-3d\\.venv\\Scripts\\python.exe -X utf8 apartament-3d\\3d\\build_blender.py
  apartament-3d\\.venv\\Scripts\\python.exe -X utf8 apartament-3d\\3d\\build_blender.py --open
"""
import argparse
import base64
import json
import subprocess
import sys
import threading
from http.server import SimpleHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from playwright.sync_api import sync_playwright

ROOT = Path(__file__).resolve().parent.parent
BDIR = ROOT / 'blender'
GLB = BDIR / 'apartament.glb'
META = BDIR / 'meta.json'
BLEND = BDIR / 'apartament.blend'
SETUP = Path(__file__).resolve().parent / 'blender_setup.py'


def find_blender() -> Path:
    candidates = sorted(Path(r'C:\Program Files\Blender Foundation').glob('Blender*/blender.exe'), reverse=True)
    for c in candidates:
        if c.exists():
            return c
    raise FileNotFoundError('blender.exe not found under C:\\Program Files\\Blender Foundation')


def start_temp_server():
    class QuietHandler(SimpleHTTPRequestHandler):
        def __init__(self, *a, **kw):
            super().__init__(*a, directory=str(ROOT), **kw)
        def log_message(self, *a):
            pass
    srv = ThreadingHTTPServer(('127.0.0.1', 0), QuietHandler)
    port = srv.server_address[1]
    t = threading.Thread(target=srv.serve_forever, daemon=True)
    t.start()
    return srv, port


def export_glb():
    BDIR.mkdir(parents=True, exist_ok=True)
    srv, port = start_temp_server()
    url = f'http://127.0.0.1:{port}/3d/apartament3d.html'
    try:
        with sync_playwright() as pw:
            browser = pw.chromium.launch(
                channel='chrome',
                headless=True,
                args=['--enable-gpu', '--ignore-gpu-blocklist', '--use-angle=d3d11']
            )
            page = browser.new_page(viewport={'width': 1280, 'height': 720})
            page.goto(url, wait_until='domcontentloaded', timeout=60000)
            page.wait_for_function(
                "() => window.__ready && window.__exportApartmentGLB && window.__furnitureReady "
                "&& window.__furnitureLivingReady && window.__furnitureBedroom3Ready "
                "&& window.__furnitureBedroom4Ready && window.__furnitureKitchenReady "
                "&& window.__furnitureBath7Ready && window.__furnitureExtrasReady "
                "&& window.__furnitureBalconiesReady && window.__furnitureHeatingReady",
                timeout=60000
            )
            page.wait_for_timeout(800)
            meta = page.evaluate("() => ({ cx: window.__app.cx, cy: window.__app.cy })")
            META.write_text(json.dumps(meta, indent=2), encoding='utf-8')
            print('[1/2] Exporting full 3D apartment to GLB...', flush=True)
            b64 = page.evaluate("""async () => {
                const buf = await window.__exportApartmentGLB(false);
                const bytes = new Uint8Array(buf);
                let bin = '';
                const chunk = 0x8000;
                for (let i = 0; i < bytes.length; i += chunk)
                    bin += String.fromCharCode.apply(null, bytes.subarray(i, i + chunk));
                return btoa(bin);
            }""")
            raw = base64.b64decode(b64)
            GLB.write_bytes(raw)
            print(f'      wrote {GLB} ({len(raw) / 1e6:.2f} MB)', flush=True)
            browser.close()
    finally:
        srv.shutdown()


def build_blend(blender_exe: Path):
    print(f'[2/2] Building {BLEND.name} with {blender_exe}...', flush=True)
    cmd = [str(blender_exe), '--background', '--python-exit-code', '1', '--python', str(SETUP), '--', str(BDIR)]
    res = subprocess.run(cmd, check=False)
    if res.returncode != 0:
        sys.exit(res.returncode)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--open', action='store_true', help='Open apartament.blend in Blender GUI after building')
    ap.add_argument('--skip-export', action='store_true', help='Reuse existing blender/apartament.glb')
    args = ap.parse_args()

    if not args.skip_export:
        export_glb()
    blender_exe = find_blender()
    build_blend(blender_exe)
    print(f'\nREADY: {BLEND}')
    print('  Tip: In Blender, switch Viewport Shading to Rendered (Z -> 8) or press Shift+` for WASD walk mode!')
    if args.open:
        subprocess.Popen([str(blender_exe), str(BLEND)])


if __name__ == '__main__':
    main()
