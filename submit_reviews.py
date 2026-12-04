#!/usr/bin/env python3
"""
submit_reviews.py — send your abstract scores from the review form to Key4events
================================================================================
Reads the CSV exported from the Abstract review form ("Download CSV") and saves each
review on Key4events, using the same request the site sends when you press "Save":

    POST https://escmid.reg.key4events.com/admin/API.aspx?op=SetGrilleNotation
         &e=48&id=<abstract_id>&reviewer=<reviewer_id>&typeSuggested=<id>&acceptance=<id>
    body: note=<qid>=<score>;<qid>=<score>;…&comment=<comment>

Safety
------
- DRY RUN BY DEFAULT: prints exactly what would be sent. Nothing changes on the site
  unless you add --submit.
- With a cookie, the dry run also asks Key4events (read-only) for the scoring grid, the
  "Suggested type" options and the server-computed average, so you can check the mapping.
- --confirm asks y/N before each abstract.
- Skips abstracts that are not fully scored, have no suggested type, or are marked COI
  (declare COI on the site yourself).
- Shows which abstracts already have the same scores on the site (re-sending is harmless).
- After each save it reads the grid back and checks that the scores were stored.
- It only does the draft save. Validation ("Permanently save selected reviews") stays a
  manual step on the site.
- Your cookie is read from $K4_COOKIE (or --cookie-file) and is only ever sent to
  escmid.reg.key4events.com. Abstract text is never sent; only scores, type,
  recommendation and your comment, which is what the site's own Save button sends.

Usage
-----
    export K4_COOKIE='…'                                   # from DevTools, as for fetch_abstracts.py
    python submit_reviews.py --csv abstract_review_2026-11-30.csv              # dry run
    python submit_reviews.py --csv abstract_review_2026-11-30.csv --only 00659 # one abstract
    python submit_reviews.py --csv abstract_review_2026-11-30.csv --submit --confirm
"""

import argparse, csv, html, json, os, re, sys, time
import urllib.request, urllib.error
from pathlib import Path
from urllib.parse import quote, urlencode, urlparse

ROOT = Path(__file__).resolve().parent
sys.path.insert(0, str(ROOT))
import abstract_reviewer as ar   # CRITERIA, ORAL_THRESHOLD (no network at import)

BASE = "https://escmid.reg.key4events.com/admin/"
HOST = urlparse(BASE).netloc
EVENT = "48"
CULTURE = "en-US"
UA = ("Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 "
      "(KHTML, like Gecko) Chrome/130.0 Safari/537.36")
MAX_COMMENT = 2000

# Question ids seen on the 2027 reviewer grid (GetGrilleNotationNew, --debug run). Only used for the
# offline dry run and --debug; a real --submit always maps ids from the grid labels (or --question-ids).
DEFAULT_QIDS = {"relevance": "202", "methodology": "199", "scientific_quality": "201",
                "novelty": "200", "clarity": "197"}
DEFAULT_TYPES = {"Oral presentation": "36", "Poster": "37", "Reject": "38"}
ACCEPTANCE = {"": "0", "Accept": "1", "Reject": "2"}       # "Recommended to" dropdown (ddlAcceptation)

LABEL_RX = {
    "relevance": r"relevan",
    "methodology": r"method",
    "scientific_quality": r"scientific|quality",
    "novelty": r"novel|origin",
    "clarity": r"clarity|presentation",
}


# ── HTTP (cookie only ever goes to HOST) ──────────────────────────────────────

class K4:
    def __init__(self, cookie: str, base: str = BASE, event: str = EVENT):
        self.cookie, self.base, self.event = cookie, base, event
        self.host = urlparse(base).netloc

    def _req(self, url, data=None):
        if urlparse(url).netloc != self.host:
            raise RuntimeError(f"refusing to send cookie to {urlparse(url).netloc}")
        headers = {"User-Agent": UA, "Cookie": self.cookie, "Accept": "*/*",
                   "Origin": f"{urlparse(self.base).scheme}://{self.host}",
                   "Referer": f"{self.base}AbstractNotation.aspx?e={self.event}"}
        body = None
        if data is not None:
            body = data.encode("utf-8")
            headers["Content-Type"] = "application/x-www-form-urlencoded"
        req = urllib.request.Request(url, data=body, headers=headers, method="POST" if body is not None else "GET")
        with urllib.request.urlopen(req, timeout=60) as r:
            final = r.geturl()
            text = r.read().decode("utf-8", errors="replace")
        if "login" in urlparse(final).path.lower() or re.search(r'type=["\']?password', text, re.I):
            raise PermissionError("Key4events returned the login page: cookie missing or expired")
        return text

    def api(self, op, params, data=None):
        q = "&".join([f"op={op}", f"e={self.event}"] + [f"{k}={quote(str(v))}" for k, v in params.items()])
        return self._req(f"{self.base}API.aspx?{q}", data)

    # read-only
    def grid(self, aid, rid):
        return self.api("GetGrilleNotationNew", {"id": aid, "reviewer": rid, "local": 0})

    def types(self, aid, rid):
        txt = self.api("AbstractListTypeSuggested", {"AbstractID": aid, "Culture": CULTURE, "ReviewerId": rid})
        try:
            return {x["ABSTRACT_TYPE_LABEL"].strip(): str(x["ABSTRACT_TYPE_ID"]) for x in json.loads(txt)}
        except Exception:
            return {}

    def preview_avg(self, aid, rid, type_id, acc_id, note):
        return self.api("GetNotationScore", {"id": aid, "reviewer": rid, "typeSuggested": type_id,
                                             "acceptance": acc_id}, "note=" + quote(note, safe=""))

    def note_status(self, aid, rid):
        """CheckAbstractNoteStatus: the site's status for this abstract/reviewer (read-only)."""
        return self.api("CheckAbstractNoteStatus", {"abstractId": aid, "reviewerId": rid})

    # write
    def send_coi(self, aid, rid, reason):
        """Same request as the site's conflict-of-interest dialog (SendCOI, a GET)."""
        return self.api("SendCOI", {"abstractId": aid, "reviewerId": rid, "comments": reason})

    def save(self, aid, rid, type_id, acc_id, note, comment):
        return self.api("SetGrilleNotation", {"id": aid, "reviewer": rid, "typeSuggested": type_id,
                                              "acceptance": acc_id},
                        "note=" + quote(note, safe="") + "&comment=" + quote(comment, safe=""))


# ── Grid parsing ──────────────────────────────────────────────────────────────

def parse_grid(grid_html: str) -> dict:
    """{criterion_key: {"qid", "label", "options": {score_text: value}, "current": value}}"""
    from bs4 import BeautifulSoup
    txt = (grid_html or "").strip()
    if txt.startswith('"'):                       # HTML wrapped in a JSON string
        try:
            txt = json.loads(txt)
        except Exception:
            pass
    if "&lt;select" in txt and "<select" not in txt:
        txt = html.unescape(txt)
    if txt.startswith("{"):                       # {"d": "<html>"} style wrappers
        try:
            obj = json.loads(txt)
            txt = next((v for v in obj.values() if isinstance(v, str) and "select" in v), txt)
        except Exception:
            pass
    soup = BeautifulSoup(txt, "html.parser")
    out, unlabelled = {}, []
    for sel in soup.find_all("select"):
        m = re.search(r"\d+", (sel.get("title") or "").strip()) or \
            re.search(r"AbstractQ(\d+)", sel.get("id") or "")
        if not m:
            continue
        qid = m.group(1) if m.re.groups else m.group(0)
        label = _label_for(sel)
        key = next((k for k, rx in LABEL_RX.items() if re.search(rx, label, re.I) and k not in out), None)
        if key is None:
            unlabelled.append((qid, label, sel))
            continue
        out[key] = _entry(qid, label, sel)
    return out


def _clean(t):
    t = re.sub(r"\s+", " ", t or "").strip()
    return re.sub(r"\s*\*\s*$", "", t).strip()


def _label_for(sel) -> str:
    """Question label, e.g. '1- Relevance (Weight 20%)'. The 2027 grid wraps each question as
    <div class="AbstractNoteQuestion"><label>1- Relevance (Weight 20%)<font>*</font></label><select title="202">."""
    box = sel.find_parent(lambda t: t.name == "div" and "AbstractNoteQuestion" in (t.get("class") or []))
    if box is not None:
        lab = box.find("label")
        if lab is not None and _clean(lab.get_text(" ")):
            return _clean(lab.get_text(" "))
    sid = sel.get("id")
    if sid:
        lab = sel.find_previous("label", attrs={"for": sid})
        if lab is not None and _clean(lab.get_text(" ")):
            return _clean(lab.get_text(" "))
    lab = sel.find_previous("label")
    if lab is not None and lab.find_next("select") is sel and _clean(lab.get_text(" ")):
        return _clean(lab.get_text(" "))
    # last resort: the text between the previous <select> and this one
    bits = []
    for prev in sel.find_all_previous(string=True):
        if prev.find_parent(["select", "option"]):
            break
        if prev.find_parent(["script", "style"]):
            continue
        t = re.sub(r"\s+", " ", prev).strip()
        if t:
            bits.insert(0, t)
        if sum(len(b) for b in bits) > 200:
            break
    return _clean(" ".join(bits))


def _entry(qid, label, sel):
    opts, cur = {}, ""
    for o in sel.find_all("option"):
        v = (o.get("value") or "").strip()
        opts[re.sub(r"\s+", " ", o.get_text()).strip() or v] = v
        if o.has_attr("selected"):
            cur = v
    return {"qid": qid, "label": label, "options": opts, "current": cur}


def grid_skeleton(grid_html: str) -> str:
    """Structure of the grid response with text redacted (criterion labels and short numbers kept)."""
    from bs4 import BeautifulSoup
    keep = re.compile(r"^(?:\d{1,2}(?:\.\d+)?|[\w\s\-\.()%:/&]*(?:relevan|method|quality|novel|clarity|presentation|"
                      r"weight|scor|comment|average|min|max)[\w\s\-\.()%:/&]*)$", re.I)
    soup = BeautifulSoup(grid_html, "html.parser")
    lines = [f"[{len(grid_html)} chars; starts with {grid_html.strip()[:1]!r}]"]

    def walk(node, depth):
        for ch in node.children:
            if getattr(ch, "name", None):
                if ch.name in ("script", "style"):
                    lines.append("  " * depth + f"<{ch.name}> [{len(ch.get_text())} chars]")
                    continue
                attrs = " ".join(f'{k}="{(" ".join(v) if isinstance(v, list) else v)[:40]}"' for k, v in ch.attrs.items()
                                 if k in ("id", "class", "name", "title", "type", "value", "selected"))
                lines.append("  " * depth + f"<{ch.name}{' ' + attrs if attrs else ''}>")
                if ch.name == "textarea":
                    lines.append("  " * (depth + 1) + f"[{len(ch.get_text())} chars]")
                    continue
                walk(ch, depth + 1)
            else:
                t = re.sub(r"\s+", " ", str(ch)).strip()
                if t:
                    lines.append("  " * depth + (t if keep.match(t) and len(t) < 80 else f"[{len(t)} chars]"))
    walk(soup, 0)
    if not soup.find(True):
        lines.append(f"(not HTML) first 120 chars, letters redacted: {re.sub(r'[A-Za-z]', 'x', grid_html[:120])!r}")
    return "\n".join(lines[:400])


def parse_avg(text):
    """GetNotationScore / SetGrilleNotation return a plain average such as '3.4' (or '3,4')."""
    m = re.search(r"\d+(?:[.,]\d+)?", text or "")
    return float(m.group(0).replace(",", ".")) if m else None


def score_value(entry: dict, score: int) -> str:
    """Option value for a 0-6 score (matches option text first, then value)."""
    if not entry or not entry.get("options"):
        return str(score)
    for text, val in entry["options"].items():
        if re.match(rf"^\s*{score}\b", text):
            return val
    if str(score) in entry["options"].values():
        return str(score)
    raise ValueError(f"score {score} not offered for {entry.get('label')}: {list(entry['options'])}")


# ── Input ─────────────────────────────────────────────────────────────────────

def load_csv(path: Path) -> list:
    with open(path, encoding="utf-8-sig", newline="") as f:
        return list(csv.DictReader(f))


def load_meta(abstracts_dir: Path) -> dict:
    meta = {}
    for p in abstracts_dir.glob("*/metadata.json"):
        m = json.loads(p.read_text(encoding="utf-8"))
        meta[m.get("abstract_number") or p.parent.name] = m
    return meta


def plan_row(row: dict, meta: dict) -> dict:
    num = (row.get("number") or "").strip()
    m = meta.get(num, {})
    plan = {"number": num, "title": row.get("title") or m.get("title", ""),
            "abstract_id": (row.get("abstract_id") or m.get("abstract_id") or "").strip(),
            "reviewer_id": str(m.get("reviewer_id") or "").strip(), "skip": None}
    if (row.get("coi") or "").strip().lower() == "yes":
        plan["skip"] = "marked COI: declare it on Key4events yourself"
        return plan
    scores = {}
    for k, *_ in ar.CRITERIA:
        v = (row.get(k) or "").strip()
        if v == "":
            plan["skip"] = "not fully scored"
            return plan
        if not re.fullmatch(r"[0-6]", v):
            plan["skip"] = f"invalid score {k}={v!r}"
            return plan
        scores[k] = int(v)
    plan["scores"] = scores
    plan["avg"] = ar.weighted_average(scores)
    plan["type"] = (row.get("suggested_type") or "").strip()
    acc = (row.get("recommended_to") or "").strip()
    if not plan["type"] and acc == "Reject":
        plan["type"] = "Reject"            # Key4events' "Reject" suggested type (id 38)
    if not plan["type"]:
        plan["skip"] = "no suggested type"
        return plan
    if not acc:
        plan["skip"] = "no 'Recommended to' (Accept / Reject) — sending it blank would clear it on the site"
        return plan
    if acc not in ACCEPTANCE:
        plan["skip"] = f"'Recommended to' must be Accept or Reject (got {acc!r})"
        return plan
    plan["acceptance"] = acc
    plan["comment"] = (row.get("comment") or "").replace("\r\n", "\n")
    if len(plan["comment"]) > MAX_COMMENT:
        plan["skip"] = f"comment is {len(plan['comment'])} characters (max {MAX_COMMENT})"
        return plan
    if not plan["abstract_id"] or not plan["reviewer_id"]:
        plan["skip"] = "abstract/reviewer id unknown (metadata.json missing in data/abstracts)"
    return plan


def build_note(scores: dict, grid: dict) -> tuple:
    parts, mapping = [], []
    for k, label, *_ in ar.CRITERIA:
        e = grid.get(k)
        qid = e["qid"] if e else DEFAULT_QIDS[k]
        val = score_value(e, scores[k]) if e else str(scores[k])
        parts.append(f"{qid}={quote(val, safe='')};")
        mapping.append((label, qid, val, e["label"] if e else "(default id, unverified)"))
    return "".join(parts), mapping


# ── One abstract: check (read-only) and save ──────────────────────────────────
# Shared by the command line below and the copilot server's Key4events panel.

def check_one(k4, p: dict, override: dict = None, types_cache: dict = None) -> dict:
    """Read-only. Maps the grid, builds the request and asks the site for its average.
    Raises PermissionError (cookie expired) or RuntimeError/ValueError (cannot send safely)."""
    aid, rid = p["abstract_id"], p["reviewer_id"]
    grid = parse_grid(k4.grid(aid, rid)) if k4 else {}
    if override:
        grid = {k: dict(grid.get(k, {"label": "(override)", "options": {}, "current": ""}), qid=q)
                for k, q in override.items()}
    elif k4 and len(grid) < len(ar.CRITERIA):
        missing = [k for k, *_ in ar.CRITERIA if k not in grid]
        raise RuntimeError(f"could not match grid questions for {', '.join(missing)}; not sending "
                           "anything for this abstract (run --debug, or pass --question-ids)")
    if types_cache is None:
        types_cache = {}
    if k4 and not types_cache:
        types_cache.update(k4.types(aid, rid) or DEFAULT_TYPES)
    types = types_cache or DEFAULT_TYPES
    type_id = types.get(p["type"])
    if type_id is None:
        raise RuntimeError(f"suggested type {p['type']!r} not in {list(types)}")
    acc_id = ACCEPTANCE[p["acceptance"]]
    note, mapping = build_note(p["scores"], grid)
    site_avg, same = None, False
    if k4:
        readable = all(grid[k].get("options") for k, *_ in ar.CRITERIA)
        same = readable and all(grid[k]["current"] == score_value(grid[k], p["scores"][k]) for k, *_ in ar.CRITERIA)
        try:
            site_avg = parse_avg(k4.preview_avg(aid, rid, type_id, acc_id, note))
        except PermissionError:
            raise
        except Exception:
            site_avg = None
    mismatch = site_avg is not None and abs(site_avg - p["avg"]) >= 0.06
    return {"grid": grid, "type_id": type_id, "acc_id": acc_id, "note": note, "mapping": mapping,
            "site_avg": site_avg, "mismatch": mismatch, "same": same}


def save_one(k4, p: dict, chk: dict) -> dict:
    """Draft save (the site's own Save button), then read the grid back.
    status: verified | unverified (grid not readable back) | different"""
    aid, rid = p["abstract_id"], p["reviewer_id"]
    resp = k4.save(aid, rid, chk["type_id"], chk["acc_id"], chk["note"], p["comment"]).strip()
    site_avg = parse_avg(resp.split("/")[-1]) if resp else None
    time.sleep(0.5)
    back = parse_grid(k4.grid(aid, rid))
    readback = {k: back.get(k, {}).get("current") for k, *_ in ar.CRITERIA}
    if len(back) < len(ar.CRITERIA):
        status = "unverified"
    elif all(back[k]["current"] == score_value(back[k], p["scores"][k]) for k, *_ in ar.CRITERIA):
        status = "verified"
    else:
        status = "different"
    return {"status": status, "site_avg": site_avg, "readback": readback}


MAX_COI_REASON = 500


def _short(text, n=160):
    """Plain-text summary of a site response (tags stripped, whitespace collapsed)."""
    t = re.sub(r"<[^>]+>", " ", text or "")
    t = re.sub(r"\s+", " ", html.unescape(t)).strip()
    return t[:n] + ("…" if len(t) > n else "")


def declare_coi(k4, abstract_id: str, reviewer_id: str, reason: str) -> dict:
    """Declare a conflict of interest on Key4events, then read the abstract's status back.
    Raises ValueError for a missing/too-long reason, PermissionError if the cookie expired."""
    reason = (reason or "").strip()
    if not reason:
        raise ValueError("a reason is required to declare a conflict of interest")
    if len(reason) > MAX_COI_REASON:
        raise ValueError(f"reason is {len(reason)} characters (max {MAX_COI_REASON})")
    if not abstract_id or not reviewer_id:
        raise ValueError("abstract/reviewer id unknown (metadata.json missing in data/abstracts)")
    resp = k4.send_coi(abstract_id, reviewer_id, reason)
    time.sleep(0.3)
    try:
        status = _short(k4.note_status(abstract_id, reviewer_id))
    except PermissionError:
        raise
    except Exception as e:
        status = f"(could not read status: {e})"
    return {"coi": "sent", "response": _short(resp), "site_status": status}


# ── Main ──────────────────────────────────────────────────────────────────────

def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--csv", required=True, help="CSV from the review form's Download CSV")
    ap.add_argument("--abstracts", default=str(ROOT / "data" / "abstracts"), help="for abstract/reviewer ids")
    ap.add_argument("--only", nargs="*", help="only these abstract numbers")
    ap.add_argument("--submit", action="store_true", help="actually save on Key4events (default: dry run)")
    ap.add_argument("--confirm", action="store_true", help="ask y/N before each abstract")
    ap.add_argument("--cookie-file", help="file with the Cookie header (else $K4_COOKIE)")
    ap.add_argument("--delay", type=float, default=1.5)
    ap.add_argument("--question-ids", help="override grid question ids, e.g. "
                    "relevance=202,methodology=199,scientific_quality=201,novelty=200,clarity=197")
    ap.add_argument("--debug", action="store_true",
                    help="print the structure of Key4events' grid response (text redacted) and exit")
    ap.add_argument("--base", default=BASE, help=argparse.SUPPRESS)   # tests only
    args = ap.parse_args()

    rows = load_csv(Path(args.csv).expanduser())
    meta = load_meta(Path(args.abstracts).expanduser())
    plans = [plan_row(r, meta) for r in rows]
    if args.only:
        plans = [p for p in plans if p["number"] in set(args.only)]

    cookie = (Path(args.cookie_file).expanduser().read_text().strip() if args.cookie_file
              else os.environ.get("K4_COOKIE", "").strip())
    if cookie.lower().startswith("cookie:"):
        cookie = cookie.split(":", 1)[1].strip()
    if args.submit and not cookie:
        sys.exit("✗ --submit needs your session cookie in $K4_COOKIE (or --cookie-file)")
    k4 = K4(cookie, base=args.base) if cookie else None

    override = {}
    if args.question_ids:
        for part in args.question_ids.split(","):
            k, _, q = part.partition("=")
            if k.strip() not in DEFAULT_QIDS or not q.strip().isdigit():
                sys.exit(f"✗ bad --question-ids entry {part!r}")
            override[k.strip()] = q.strip()
        if set(override) != set(DEFAULT_QIDS):
            sys.exit(f"✗ --question-ids needs all of: {', '.join(DEFAULT_QIDS)}")
    if args.debug and not k4:
        sys.exit("✗ --debug needs your cookie in $K4_COOKIE")
    if args.debug:
        plans = [p for p in plans if not p["skip"]][:1] or sys.exit("✗ no fully scored abstract to inspect")

    mode = "SUBMIT" if args.submit else ("DRY RUN (checking against Key4events, read-only)" if k4 else "DRY RUN (offline)")
    print(f"\n  {mode}: {len(plans)} rows in CSV\n")
    stats = {"sent": 0, "verified": 0, "skipped": 0, "unchanged": 0, "failed": 0}
    types_cache = {}

    for p in plans:
        head = f"  {p['number']}  {p['title'][:70]}"
        if p["skip"]:
            print(f"{head}\n      – skip: {p['skip']}")
            stats["skipped"] += 1
            continue
        aid, rid = p["abstract_id"], p["reviewer_id"]
        try:
            if args.debug:
                raw = k4.grid(aid, rid)
                print(f"{head}\n--- GetGrilleNotationNew response structure (text redacted) ---")
                print(grid_skeleton(raw))
                types_dbg = k4.types(aid, rid)
                print(f"--- AbstractListTypeSuggested → {types_dbg or '(empty / not JSON)'}")
                note_dbg = "".join(f"{DEFAULT_QIDS[k]}={p['scores'][k]};" for k, *_ in ar.CRITERIA)
                for acc_dbg in ("0", ACCEPTANCE[p["acceptance"]]):
                    try:
                        r = k4.preview_avg(aid, rid, (types_dbg or DEFAULT_TYPES).get(p["type"], "0"), acc_dbg, note_dbg)
                        red = re.sub(r"[A-Za-z]", "x", r[:200])
                        print(f"--- GetNotationScore (acceptance={acc_dbg}) → {len(r)} chars: {red!r}")
                    except Exception as e:
                        print(f"--- GetNotationScore (acceptance={acc_dbg}) → error {e}")
                print("--- end (nothing was saved) ---")
                return
            chk = check_one(k4, p, override, types_cache)
        except PermissionError as e:
            sys.exit(f"{head}\n      ✗ {e}. Copy a fresh cookie and re-run.")
        except Exception as e:
            print(f"{head}\n      ✗ {e}")
            stats["failed"] += 1
            continue

        note = chk["note"]
        print(f"{head}")
        print(f"      scores  " + "  ".join(f"{lab.split()[0]}={p['scores'][k]}" for (k, lab, *_) in ar.CRITERIA)
              + f"   → weighted avg {p['avg']:.2f}" + ("  (≥ oral threshold)" if p["avg"] >= ar.ORAL_THRESHOLD else ""))
        print(f"      type    {p['type']} (id {chk['type_id']})   recommended to: {p['acceptance'] or '—'} (id {chk['acc_id']})")
        print(f"      comment {len(p['comment'])} chars")
        print(f"      request id={aid} reviewer={rid} typeSuggested={chk['type_id']} acceptance={chk['acc_id']}")
        print(f"      body    note={quote(note, safe='')}&comment=…")
        if not k4:
            print("      ids     " + ", ".join(f"{l}→{q}" for l, q, _, _ in chk["mapping"]) + "  (defaults; give a cookie to verify)")
        else:
            if chk["site_avg"] is None:
                print("      Key4events average: (site returned nothing)")
            else:
                flag = f"   ⚠ differs from your {p['avg']:.2f}: check the mapping" if chk["mismatch"] else ""
                print(f"      Key4events average for these scores: {chk['site_avg']:.2f}{flag}")
            if chk["same"]:
                print("      = site already has these scores (type and comment will be re-sent)")
                stats["unchanged"] += 1

        if not args.submit:
            continue
        if args.confirm and input("      Save this review on Key4events? [y/N] ").strip().lower() != "y":
            print("      – not sent")
            stats["skipped"] += 1
            continue
        try:
            res = save_one(k4, p, chk)
            stats["sent"] += 1
            avg_s = f"{res['site_avg']:.2f}" if res["site_avg"] is not None else "?"
            if res["status"] == "unverified":
                print(f"      ✓ saved (site average {avg_s}); could not read the grid back, so check this one on the site")
            elif res["status"] == "verified":
                stats["verified"] += 1
                print(f"      ✓ saved and verified (site average {avg_s})")
            else:
                print("      ⚠ saved, but reading back gave different values: "
                      + ", ".join(f"{k}={v}" for k, v in res["readback"].items()))
        except PermissionError as e:
            sys.exit(f"      ✗ {e}. Copy a fresh cookie and re-run (re-sending already-saved abstracts is harmless).")
        except (urllib.error.URLError, OSError) as e:
            print(f"      ✗ {e}")
            stats["failed"] += 1
        time.sleep(args.delay)

    print("\n  " + "  ".join(f"{k}: {v}" for k, v in stats.items()))
    if args.submit and stats["sent"]:
        print(f"\n  {stats['sent']} review(s) saved as drafts. To finalise them on Key4events: tick each row on the\n"
              "  reviewing page, click 'Permanently save selected reviews', then confirm. This script never does that step.")
    if not args.submit:
        print("  Nothing was changed on Key4events. Add --submit (and --confirm) to save.")


if __name__ == "__main__":
    main()
