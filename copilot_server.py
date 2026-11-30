#!/usr/bin/env python3
"""
ESCMID EPC Copilot — local server
=================================
One command to open every copilot dashboard:

    python copilot_server.py            # → http://localhost:8080/  (opens your browser)
    python run.py --serve               # same, after running the pipeline

- Serves data/output/ on 127.0.0.1 only (not reachable from other machines).
- "/" is a home page linking the Programme dashboard, Proposal review and Abstract review.
- Every dashboard gets a small "Copilot" navigation bar, so you can switch between them.
- Saved ratings live in your browser per address: always use the same URL
  (http://localhost:8080). A different port or 127.0.0.1 is a different store.
- Stop with Ctrl+C.
"""

import argparse, html, sys, threading, webbrowser
from functools import partial
from http.server import SimpleHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path

ROOT = Path(__file__).parent
OUTPUT = ROOT / "data" / "output"
DEFAULT_PORT = 8080

PAGES = [
    # (file, title, description)
    ("ESCMID_Dashboard.html", "Programme dashboard",
     "ESCMID Global 2021–2026 programme: categories, trends, heatmaps, network, gaps, people."),
    ("Proposal_Review.html", "Proposal review",
     "EPC session proposals: novelty and trend scores, C1–C11 review form."),
    ("Abstract_Review.html", "Abstract review",
     "Assigned research abstracts: Key4events weighted scoring (oral ≥ 3.5), flags, similar past talks. Confidential, local only."),
]


def _nav_bar(current: str) -> str:
    links = ['<a href="/" style="color:#e8f4ff;font-weight:700;text-decoration:none;margin-right:14px">ESCMID Copilot</a>']
    for f, title, _ in PAGES:
        if (OUTPUT / f).exists():
            style = "color:#4fc3f7;font-weight:700" if f == current else "color:#9fb4cc"
            links.append(f'<a href="/{f}" style="{style};text-decoration:none;margin-right:12px">{html.escape(title)}</a>')
    return ('<div id="copilot-nav" style="position:fixed;bottom:10px;left:12px;z-index:100000;'
            'background:rgba(10,24,48,.95);border:1px solid #1e3450;border-radius:16px;padding:4px 12px;'
            'font:600 11px system-ui,sans-serif;box-shadow:0 4px 16px rgba(0,0,0,.5)">'
            + "".join(links) + "</div>")


def _home_page() -> str:
    cards = []
    for f, title, desc in PAGES:
        p = OUTPUT / f
        if p.exists():
            import datetime
            ts = datetime.datetime.fromtimestamp(p.stat().st_mtime).strftime("%d %b %Y %H:%M")
            cards.append(f'<a class="c" href="/{f}"><div class="t">{html.escape(title)}</div>'
                         f'<div class="d">{html.escape(desc)}</div><div class="m">Built {ts}</div></a>')
        else:
            cards.append(f'<div class="c off"><div class="t">{html.escape(title)}</div>'
                         f'<div class="d">{html.escape(desc)}</div><div class="m">Not built yet. Run <code>python run.py</code></div></div>')
    return f"""<!DOCTYPE html><html lang="en"><head><meta charset="UTF-8"><title>ESCMID EPC Copilot</title>
<meta name="robots" content="noindex">
<style>
body{{background:#080e1a;color:#c8d8ec;font-family:system-ui,sans-serif;margin:0;padding:40px}}
h1{{color:#e8f4ff;font-size:22px;margin:0 0 4px}} h1 span{{color:#4fc3f7}}
p{{color:#7890ab;margin:0 0 24px;font-size:13px}}
.g{{display:grid;grid-template-columns:repeat(auto-fill,minmax(300px,1fr));gap:16px;max-width:1100px}}
.c{{display:block;background:#0f1d2e;border:1px solid #1e3450;border-radius:10px;padding:18px 20px;text-decoration:none;color:inherit}}
.c:hover{{border-color:#4fc3f7}} .c.off{{opacity:.5}}
.t{{font-size:16px;font-weight:700;color:#e8f4ff;margin-bottom:6px}} .d{{font-size:13px;line-height:1.5}}
.m{{font-size:11px;color:#7890ab;margin-top:10px;font-family:monospace}}
code{{color:#fbbf24}}
</style></head><body>
<h1>ESCMID 2027 <span>EPC Copilot</span></h1>
<p>Served locally from <code>data/output</code> on this computer only. Ratings are saved in this browser at this address.</p>
<div class="g">{''.join(cards)}</div></body></html>"""


class Handler(SimpleHTTPRequestHandler):
    def log_message(self, fmt, *args):   # quieter console
        pass

    def end_headers(self):
        self.send_header("Cache-Control", "no-store")
        super().end_headers()

    def do_GET(self):
        path = self.path.split("?", 1)[0].split("#", 1)[0]
        if path in ("/", "/index.html"):
            return self._send_html(_home_page())
        name = path.lstrip("/")
        if name.endswith(".html") and "/" not in name and (OUTPUT / name).is_file():
            page = (OUTPUT / name).read_text(encoding="utf-8", errors="replace")
            nav = _nav_bar(name)
            page = page.replace("</body>", nav + "</body>", 1) if "</body>" in page else page + nav
            return self._send_html(page)
        return super().do_GET()

    def _send_html(self, text: str):
        body = text.encode("utf-8")
        self.send_response(200)
        self.send_header("Content-Type", "text/html; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)


def make_server(port: int) -> ThreadingHTTPServer:
    return ThreadingHTTPServer(("127.0.0.1", port), partial(Handler, directory=str(OUTPUT)))


def serve(port: int = DEFAULT_PORT, open_browser: bool = True):
    if not OUTPUT.is_dir():
        sys.exit(f"✗ {OUTPUT} not found. Run `python run.py` first.")
    try:
        httpd = make_server(port)
    except OSError:
        sys.exit(f"✗ Port {port} is already in use (another copilot server, or VS Code?).\n"
                 f"  Stop the other server, or run: python copilot_server.py --port {port + 1}\n"
                 f"  (ratings are stored per port, so keep using the same one)")
    url = f"http://localhost:{port}/"
    print(f"\n  ESCMID Copilot running at  {url}")
    for f, title, _ in PAGES:
        if (OUTPUT / f).exists():
            print(f"    {title:<22} {url}{f}")
    print("  Local only (127.0.0.1). Stop with Ctrl+C.\n")
    if open_browser:
        threading.Timer(0.6, lambda: webbrowser.open(url)).start()
    try:
        httpd.serve_forever()
    except KeyboardInterrupt:
        print("\n  Stopped.")
    finally:
        httpd.server_close()


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--port", type=int, default=DEFAULT_PORT)
    ap.add_argument("--no-browser", action="store_true", help="don't open a browser tab")
    args = ap.parse_args()
    serve(args.port, not args.no_browser)


if __name__ == "__main__":
    main()
