import datetime
import functools
import http.server
import pathlib
import sys

ROOT = pathlib.Path(__file__).resolve().parent
LOG_FILE = ROOT / "vr_debug.log"


class DevHandler(http.server.SimpleHTTPRequestHandler):
    def end_headers(self):
        self.send_header("Cache-Control", "no-store")
        super().end_headers()

    def do_GET(self):
        if self.path == "/favicon.ico":
            self.send_response(204)
            self.end_headers()
            return
        super().do_GET()

    def do_POST(self):
        if self.path.startswith("/vrlog"):
            n = int(self.headers.get("Content-Length", "0"))
            body = self.rfile.read(n).decode("utf-8", errors="replace").strip()
            ts = datetime.datetime.now().strftime("%H:%M:%S.%f")[:-3]
            line = f"[{ts}] {body}\n"
            with LOG_FILE.open("a", encoding="utf-8") as f:
                f.write(line)
            sys.stdout.write(line)
            sys.stdout.flush()
            self.send_response(204)
            self.end_headers()
            return
        self.send_response(404)
        self.end_headers()


if __name__ == "__main__":
    LOG_FILE.write_text("=== VR Debug Server Started ===\n", encoding="utf-8")
    handler = functools.partial(DevHandler, directory=str(ROOT))
    server = http.server.ThreadingHTTPServer(("127.0.0.1", 8000), handler)
    print("Serving apartament-3d (threaded + /vrlog) on http://127.0.0.1:8000", flush=True)
    server.serve_forever()
