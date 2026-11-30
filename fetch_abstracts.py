#!/usr/bin/env python3
"""
fetch_abstracts.py — download your assigned ESCMID abstracts from Key4events
============================================================================
Reads a saved copy of the reviewer list page (AbstractNotation.aspx), then,
using YOUR logged-in browser session cookie, downloads each abstract's
reviewer view into its own folder:

  <out>/
    index.csv / index.json            one row per abstract (list-page metadata)
    00250/
      metadata.json                   number, internal id, title, category, theme, ...
      abstract.html                   the page as served (images re-pointed to ./images)
      abstract.txt                    plain-text extraction
      images/                         figures / tables / attachments
    00659/
      ...

The cookie is only ever read from an environment variable or a file on your
machine and is sent only to escmid.reg.key4events.com. Nothing else leaves
your laptop.

Usage
-----
  # 1. list what would be downloaded (no network)
  python3 fetch_abstracts.py --index "ESCMID GLOBAL 2027.html" --out ./abstracts --dry-run

  # 2. download (cookie copied from Chrome DevTools, see README)
  export K4_COOKIE='ASP.NET_SessionId=...; .ASPXAUTH=...; ...'
  python3 fetch_abstracts.py --index "ESCMID GLOBAL 2027.html" --out ./abstracts

Standard library only (Python 3.9+).
"""

import argparse, csv, html, json, os, re, sys, time
import urllib.request, urllib.error
from html.parser import HTMLParser
from pathlib import Path
from urllib.parse import urljoin, urlparse, unquote

BASE = "https://escmid.reg.key4events.com/admin/"
HOST = urlparse(BASE).netloc
UA   = ("Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 "
        "(KHTML, like Gecko) Chrome/130.0 Safari/537.36")

# Image / attachment URLs that are site chrome, not abstract content
CHROME_PAT = re.compile(
    r"(/images/|/App_Themes/|fontawesome|WebResource\.axd|ScriptResource\.axd|"
    r"ajax_loading|top-logo|top-K4|k4\.ico|button_|star_|comment_|url_icon|"
    r"presentation-icon|submit\.png|check\.png|reject\.png|next\.png|prev\.png|"
    r"leavenote|toolTipArrow)", re.I)
ATTACH_EXT = re.compile(r"\.(pdf|docx?|pptx?|xlsx?|png|jpe?g|gif|tiff?|bmp|svg|webp)(\?|$)", re.I)


# ── 1. Parse the saved list page ──────────────────────────────────────────────

def _span(row: str, suffix: str) -> str:
    m = re.search(r'id="[^"]*_%s"[^>]*>(.*?)</span>' % re.escape(suffix), row, re.S)
    return clean(m.group(1)) if m else ""


def clean(s: str) -> str:
    s = re.sub(r"<[^>]+>", " ", s or "")
    return re.sub(r"\s+", " ", html.unescape(s)).strip()


def parse_index(path: Path) -> list:
    h = path.read_text(encoding="utf-8", errors="replace")
    grid = h.find('id="ctl00_Main_GrdVwAbtracts"')
    if grid < 0:
        sys.exit(f"✗ {path} does not look like the AbstractNotation list page "
                 "(no ctl00_Main_GrdVwAbtracts grid).")
    rows = re.split(r'<tr class="(?:alt)?gvRow"', h[grid:])[1:]
    out = []
    for r in rows:
        r = r.split("</tr>", 1)[0] if "</table>" not in r.split("</tr>", 1)[0] else r
        url = re.search(r'urlabstractreviewer="([^"]+)"', r)
        if not url:
            continue
        url = html.unescape(url.group(1))
        q = dict(kv.split("=", 1) for kv in url.split("?", 1)[1].split("&") if "=" in kv)
        num = _span(r, "HdnFldAbstractPref_Num")
        full_title = _span(r, "LblNOrdreFormat")
        title = re.sub(r"^\s*%s\s*-\s*" % re.escape(num), "", full_title) if num else full_title
        sugg = re.search(r'DrpDwnLstTypeSuggested".*?<option selected="selected" value="(\d+)">(.*?)</option>', r, re.S)
        sub = re.search(r'LblAbstractSubmissionDate" title="([^"]*)"', r)
        out.append({
            "abstract_number": num or q.get("ai"),
            "abstract_id":     q.get("ai"),
            "reviewer_id":     q.get("r"),
            "title":           title,
            "category":        _span(r, "ABSTRACT_CATEGORY_NAME"),
            "theme":           _span(r, "LblTheme"),
            "reviewer":        _span(r, "LblUser"),
            "type_requested":  _span(r, "LblTypeAsked"),
            "type_suggested":  clean(sugg.group(2)) if sugg else "",
            "submitted":       sub.group(1) if sub else _span(r, "LblAbstractSubmissionDate"),
            "url":             urljoin(BASE, url),
        })
    # de-duplicate (same abstract can't appear twice for one reviewer, but be safe)
    seen, uniq = set(), []
    for a in out:
        if a["abstract_id"] not in seen:
            seen.add(a["abstract_id"]); uniq.append(a)
    return uniq


# ── 2. Parse a downloaded abstract page ───────────────────────────────────────

class _Extract(HTMLParser):
    SKIP = {"script", "style", "noscript", "head", "select", "option", "textarea"}
    BLOCK = {"p", "div", "br", "tr", "li", "h1", "h2", "h3", "h4", "h5", "h6",
             "table", "section", "article", "ul", "ol"}

    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.depth_skip = 0
        self.parts = []
        self.assets = []   # (tag, url)

    def handle_starttag(self, tag, attrs):
        a = dict(attrs)
        if tag in self.SKIP:
            self.depth_skip += 1
        if tag in self.BLOCK:
            self.parts.append("\n")
        if tag == "td":
            self.parts.append(" | ")
        if tag == "img" and a.get("src"):
            self.assets.append(("img", a["src"]))
        if tag == "a" and a.get("href") and ATTACH_EXT.search(a["href"]):
            self.assets.append(("a", a["href"]))

    def handle_startendtag(self, tag, attrs):
        self.handle_starttag(tag, attrs)
        if tag in self.SKIP:
            self.depth_skip -= 1

    def handle_endtag(self, tag):
        if tag in self.SKIP and self.depth_skip:
            self.depth_skip -= 1
        if tag in self.BLOCK:
            self.parts.append("\n")

    def handle_data(self, data):
        if not self.depth_skip:
            self.parts.append(data)

    def text(self) -> str:
        t = "".join(self.parts).replace("\xa0", " ")
        t = re.sub(r"[ \t]+", " ", t)
        t = re.sub(r" *\n *", "\n", t)
        t = re.sub(r"\n(\s*\|\s*)+", "\n", t)
        return re.sub(r"\n{3,}", "\n\n", t).strip()


def looks_like_login(page: str, final_url: str = "") -> bool:
    return ("login" in urlparse(final_url).path.lower()
            or bool(re.search(r'type=["\']?password|loginObject_Password', page, re.I)))


# ── 3. HTTP ───────────────────────────────────────────────────────────────────

def get(url: str, cookie: str, referer: str = BASE) -> tuple:
    if urlparse(url).netloc != HOST:
        # never send the session cookie to a third-party host
        req = urllib.request.Request(url, headers={"User-Agent": UA})
    else:
        req = urllib.request.Request(url, headers={
            "User-Agent": UA, "Cookie": cookie, "Referer": referer})
    with urllib.request.urlopen(req, timeout=60) as r:
        return r.read(), r.headers.get("Content-Type", ""), r.geturl()


def safe_name(url: str, i: int, ctype: str) -> str:
    name = unquote(Path(urlparse(url).path).name) or f"file{i}"
    name = re.sub(r"[^A-Za-z0-9._-]+", "_", name)[:80]
    if "." not in name:
        ext = {"image/png": ".png", "image/jpeg": ".jpg", "image/gif": ".gif",
               "application/pdf": ".pdf"}.get(ctype.split(";")[0].strip(), "")
        name += ext
    return f"{i:02d}_{name}"


# ── 4. Main ───────────────────────────────────────────────────────────────────

def write_index(abstracts: list, out: Path):
    out.mkdir(parents=True, exist_ok=True)
    (out / "index.json").write_text(json.dumps(abstracts, indent=2, ensure_ascii=False))
    with open(out / "index.csv", "w", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, fieldnames=list(abstracts[0].keys()))
        w.writeheader(); w.writerows(abstracts)


def fetch_one(a: dict, out: Path, cookie: str, force: bool, delay: float) -> str:
    d = out / a["abstract_number"]
    if (d / "abstract.html").exists() and not force:
        return "skipped (already downloaded)"
    d.mkdir(parents=True, exist_ok=True)
    (d / "metadata.json").write_text(json.dumps(a, indent=2, ensure_ascii=False))

    raw, ctype, final = get(a["url"], cookie)
    page = raw.decode("utf-8", errors="replace")
    if looks_like_login(page, final):
        raise PermissionError("got the login page — cookie missing or expired")

    p = _Extract(); p.feed(page)
    text = p.text()
    (d / "abstract.txt").write_text(text, encoding="utf-8")

    # assets
    img_dir = d / "images"
    manifest, local = [], page
    for i, (tag, src) in enumerate(p.assets, 1):
        if src.startswith("data:"):
            continue
        absu = urljoin(final, html.unescape(src))
        if CHROME_PAT.search(absu):
            continue
        try:
            time.sleep(delay / 3)
            blob, ct, _ = get(absu, cookie, referer=a["url"])
            if "text/html" in ct and looks_like_login(blob.decode("utf-8", "replace")):
                raise PermissionError("login page returned for asset")
            img_dir.mkdir(exist_ok=True)
            fn = safe_name(absu, i, ct)
            (img_dir / fn).write_bytes(blob)
            manifest.append({"file": f"images/{fn}", "url": absu, "kind": tag, "content_type": ct})
            local = local.replace(src, f"images/{fn}")
        except Exception as e:  # keep going; record the failure
            manifest.append({"file": None, "url": absu, "kind": tag, "error": str(e)})
    (d / "abstract.html").write_text(local, encoding="utf-8")
    if manifest:
        (d / "assets.json").write_text(json.dumps(manifest, indent=2))

    n_ok = sum(1 for m in manifest if m.get("file"))
    warn = "  ⚠ very little text extracted — check abstract.html" if len(text) < 300 else ""
    return f"ok ({len(text):,} chars, {n_ok} file(s)){warn}"


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--index", required=True, help="saved AbstractNotation.aspx page (.html)")
    ap.add_argument("--out", default=str(Path(__file__).resolve().parent / "data" / "abstracts"),
                    help="output folder, one subfolder per abstract (default: <repo>/data/abstracts)")
    ap.add_argument("--cookie-file", help="file containing the Cookie header value (else $K4_COOKIE)")
    ap.add_argument("--only", nargs="*", help="only these abstract numbers, e.g. 00250 00659")
    ap.add_argument("--delay", type=float, default=1.5, help="seconds between abstracts (be polite)")
    ap.add_argument("--force", action="store_true", help="re-download folders that already exist")
    ap.add_argument("--dry-run", action="store_true", help="parse the list + write index only")
    args = ap.parse_args()

    out = Path(args.out).expanduser()
    abstracts = parse_index(Path(args.index).expanduser())
    if args.only:
        abstracts = [a for a in abstracts if a["abstract_number"] in set(args.only)]
    if not abstracts:
        sys.exit("✗ no abstracts found in the list page")
    write_index(abstracts, out)
    print(f"  {len(abstracts)} abstracts in list → {out/'index.csv'}")

    if args.dry_run:
        for a in abstracts:
            print(f"    {a['abstract_number']}  [{a['type_requested']:<18}] {a['title'][:90]}")
        return

    cookie = (Path(args.cookie_file).expanduser().read_text().strip()
              if args.cookie_file else os.environ.get("K4_COOKIE", "").strip())
    if cookie.lower().startswith("cookie:"):
        cookie = cookie.split(":", 1)[1].strip()
    if not cookie:
        sys.exit("✗ no cookie: set K4_COOKIE or pass --cookie-file (see the docstring)")

    failed = []
    for n, a in enumerate(abstracts, 1):
        print(f"  [{n:>2}/{len(abstracts)}] {a['abstract_number']} … ", end="", flush=True)
        try:
            print(fetch_one(a, out, cookie, args.force, args.delay))
        except PermissionError as e:
            print(f"✗ {e}")
            sys.exit("  Stopping: log in again in Chrome, copy a fresh cookie, and re-run "
                     "(already-downloaded abstracts are skipped).")
        except (urllib.error.URLError, OSError) as e:
            print(f"✗ {e}"); failed.append(a["abstract_number"])
        time.sleep(args.delay)

    print(f"\n  Done: {len(abstracts)-len(failed)} ok, {len(failed)} failed")
    if failed:
        print("  Retry with:  --only " + " ".join(failed))


if __name__ == "__main__":
    main()
