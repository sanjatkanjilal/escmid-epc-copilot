#!/usr/bin/env python3
"""
ESCMID EPC Copilot — local server
=================================
One command to open every copilot dashboard:

    python copilot_server.py            # → http://localhost:8080/  (opens your browser)
    python run.py --serve               # same, after running the pipeline

- Serves data/output/ on 127.0.0.1 only (not reachable from other machines).
- "/" is a home page linking the Programme dashboard, Proposal review and Abstract review.
- Every dashboard gets a navigation bar at the top: "← EPC Copilot" goes back to the
  home page, and the module links switch between dashboards.
- Saved ratings live in your browser per address: always use the same URL
  (http://localhost:8080). A different port or 127.0.0.1 is a different store.
- Abstract review -> "Key4events" tab: paste your Key4events cookie, check your scores
  against the site (read-only) and save selected reviews as drafts. The cookie is kept in
  this process's memory only (never written to disk, the browser or logs) and is gone
  when the server stops. Validation on the site stays manual.
- Stop with Ctrl+C.
"""

import argparse, hmac, html, json, re, secrets, sys, threading, time, webbrowser
from functools import partial
from http.server import SimpleHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path

ROOT = Path(__file__).parent
OUTPUT = ROOT / "data" / "output"
DEFAULT_PORT = 8080
ABSTRACTS = ROOT / "data" / "abstracts"      # metadata.json -> abstract / reviewer ids

# Key4events session for the "Key4events" panel. Memory only: never written to disk,
# the page, localStorage or logs; cleared on auth failure and when the server stops.
TOKEN = secrets.token_urlsafe(24)            # per-run token, only readable by pages this server serves
K4_BASE = None                               # None -> submit_reviews.BASE (tests point it at a mock)
_K4 = {"cookie": "", "types": {}, "since": None}
_K4_LOCK = threading.Lock()                  # one Key4events request at a time
MAX_BODY = 64 * 1024

PAGES = [
    # (file, key, short name, title, description)
    ("ESCMID_Dashboard.html", "programme", "Programme", "Programme intelligence",
     "Six years of ESCMID Global sessions, classified into the 12 ESCMID categories and a 94-tag "
     "clinical taxonomy. Trends, heatmaps, topic network, under-represented areas and a faculty index."),
    ("Proposal_Review.html", "proposals", "Proposals", "Session proposal review",
     "Submitted session proposals scored for novelty against past programmes and topic trend, "
     "with a structured review form for the 11 EPC criteria."),
    ("Abstract_Review.html", "abstracts", "Abstracts", "Research abstract review",
     "Assigned abstracts with reporting checks and closest past ESCMID talks. Scored on the five-criterion "
     "weighted grid. An average of 3.5 or more qualifies for oral consideration."),
]

ICONS = {
    "programme": '<svg viewBox="0 0 24 24" width="22" height="22" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><path d="M3 3v18h18"/><path d="M7 15l4-5 3 3 5-7"/></svg>',
    "proposals": '<svg viewBox="0 0 24 24" width="22" height="22" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><rect x="3" y="4" width="18" height="16" rx="2"/><path d="M7 9h10M7 13h6M7 17h8"/></svg>',
    "abstracts": '<svg viewBox="0 0 24 24" width="22" height="22" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><path d="M14 3H6a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V9z"/><path d="M14 3v6h6"/><path d="M8 14l2.5 2.5L16 11"/></svg>',
}
MARK = ('<svg viewBox="0 0 32 32" width="{s}" height="{s}" aria-hidden="true"><defs><linearGradient id="mk{u}" x1="0" y1="0" x2="1" y2="1">'
        '<stop offset="0" stop-color="#4fc3f7"/><stop offset="1" stop-color="#34d399"/></linearGradient></defs>'
        '<rect x="1" y="1" width="30" height="30" rx="8" fill="url(#mk{u})"/>'
        '<path d="M9 21l5-10 4 6 5-8" fill="none" stroke="#06121f" stroke-width="2.6" stroke-linecap="round" stroke-linejoin="round"/></svg>')


def _load_json(name):
    p = OUTPUT / name
    try:
        return json.loads(p.read_text(encoding="utf-8")) if p.exists() else None
    except Exception:
        return None


def _scoring_config():
    try:
        import abstract_reviewer as ar
        return [[k, lab, w] for k, lab, w, _ in ar.CRITERIA], ar.ORAL_THRESHOLD, ar.STORE_KEY
    except Exception:
        return ([["relevance", "Relevance", .2], ["methodology", "Methodology", .3],
                 ["scientific_quality", "Scientific quality", .3], ["novelty", "Novelty", .1],
                 ["clarity", "Clarity and presentation", .1]], 3.5, "escmid_2027_abstract_review")


def _stats() -> dict:
    st = {}
    sess = _load_json("sessions_raw.json")
    if isinstance(sess, list):
        years = sorted({str(x.get("year", "")) for x in sess if x.get("year")})
        st["programme"] = {"sessions": len(sess), "talks": sum(len(x.get("talks") or []) for x in sess),
                           "years": f"{years[0]}–{years[-1]}" if years else ""}
    props = _load_json("proposals_tagged.json")
    if isinstance(props, list):
        st["proposals"] = {"total": len(props), "ids": [str(p.get("proposal_id", "")) for p in props]}
    abss = _load_json("abstracts_parsed.json")
    if isinstance(abss, list):
        st["abstracts"] = {"total": len(abss), "ids": [a.get("number") for a in abss],
                           "flagged": sum(1 for a in abss if any(f.get("level") in ("warn", "bad")
                                                                for f in a.get("checks", {}).get("flags", [])))}
    return st


_BAR_CSS = (
    "#copilot-bar{display:flex;align-items:center;gap:6px;height:40px;flex:0 0 40px;padding:0 16px;"
    "background:linear-gradient(90deg,#061224,#0b1d36);border-bottom:1px solid #1e3450;"
    "font:600 12px system-ui,-apple-system,'Segoe UI',sans-serif;color:#c8d8ec;z-index:100000;position:relative}"
    "#copilot-bar a{color:#9fb4cc;text-decoration:none;padding:6px 10px;border-radius:6px;white-space:nowrap}"
    "#copilot-bar a:hover{color:#e8f4ff;background:rgba(79,195,247,.10)}"
    "#copilot-bar a.cb-home{display:flex;align-items:center;gap:8px;color:#e8f4ff;border:1px solid #1e3450;padding:4px 12px 4px 8px}"
    "#copilot-bar a.cb-home:hover{border-color:#4fc3f7}"
    "#copilot-bar .cb-sep{width:1px;height:20px;background:#1e3450;margin:0 8px}"
    "#copilot-bar a.cb-on{color:#4fc3f7;box-shadow:inset 0 -2px 0 #4fc3f7;border-radius:0}"
    "#copilot-bar .cb-r{margin-left:auto;font-weight:500;font-size:11px;color:#7890ab;display:flex;align-items:center;gap:6px}"
    "#copilot-bar .cb-dot{width:7px;height:7px;border-radius:50%;background:#34d399;box-shadow:0 0 6px #34d399}"
)


def _nav_bar(current: str) -> str:
    links = []
    for f, key, short, _, _ in PAGES:
        if (OUTPUT / f).exists():
            cls = ' class="cb-on"' if f == current else ""
            links.append(f'<a href="/{f}"{cls}>{html.escape(short)}</a>')
    return (f"<style>{_BAR_CSS}</style>"
            '<nav id="copilot-bar" aria-label="Copilot navigation">'
            f'<a class="cb-home" href="/" title="Back to the copilot home page">&#8592;&nbsp;{MARK.format(s=18, u="b")}'
            '<span>EPC Copilot</span></a><span class="cb-sep"></span>' + "".join(links) +
            '<span class="cb-r"><span class="cb-dot"></span>Local session · data stays on this computer</span></nav>')


def _inject_bar(page: str, current: str) -> str:
    bar = _nav_bar(current) + '<meta name="copilot-token" content="' + TOKEN + '">'
    m = re.search(r"<body[^>]*>", page, re.I)
    if m:
        return page[:m.end()] + bar + page[m.end():]
    return bar + page


def _home_page() -> str:
    import datetime
    st = _stats()
    crit, thr, akey = _scoring_config()
    cards = []
    for f, key, short, title, desc in PAGES:
        p = OUTPUT / f
        built = datetime.datetime.fromtimestamp(p.stat().st_mtime).strftime("%d %b %Y, %H:%M") if p.exists() else None
        if key == "programme" and "programme" in st:
            g = st["programme"]
            kpis = [(f"{g['sessions']:,}", "sessions"), (f"{g['talks']:,}", "talks"), (g["years"], "editions")]
        elif key == "proposals" and "proposals" in st:
            kpis = [(str(st["proposals"]["total"]), "proposals"), ('<span id="k-prev">–</span>', "reviewed"),
                    ('<span id="k-ppct">–</span>', "complete")]
        elif key == "abstracts" and "abstracts" in st:
            kpis = [(str(st["abstracts"]["total"]), "assigned"), ('<span id="k-arev">–</span>', "scored"),
                    ('<span id="k-aoral">–</span>', f"≥ {thr} (oral)")]
        else:
            kpis = []
        kp = "".join(f'<div class="kpi"><div class="kv">{v}</div><div class="kl">{html.escape(l)}</div></div>' for v, l in kpis)
        prog = (f'<div class="bar"><div class="fill" id="pb-{key}"></div></div>' if key in ("proposals", "abstracts") and key in st else "")
        if built:
            cards.append(f'<a class="card" href="/{f}"><div class="ch"><span class="ic ic-{key}">{ICONS[key]}</span>'
                         f'<span class="cn">{html.escape(short)}</span></div><h3>{html.escape(title)}</h3>'
                         f'<p>{html.escape(desc)}</p><div class="kpis">{kp}</div>{prog}'
                         f'<div class="cf"><span>Updated {built}</span><span class="go">Open &#8594;</span></div></a>')
        else:
            cards.append(f'<div class="card off"><div class="ch"><span class="ic ic-{key}">{ICONS[key]}</span>'
                         f'<span class="cn">{html.escape(short)}</span></div><h3>{html.escape(title)}</h3>'
                         f'<p>{html.escape(desc)}</p><div class="cf"><span>Not built yet: run <code>python run.py</code></span></div></div>')
    cfg = json.dumps({"crit": crit, "thr": thr, "akey": akey, "pkey": "escmid_2027_review",
                      "aids": st.get("abstracts", {}).get("ids", []), "pids": st.get("proposals", {}).get("ids", [])})
    today = datetime.date.today().strftime("%d %B %Y")
    flagged = st.get("abstracts", {}).get("flagged")
    return _HOME.format(mark=MARK.format(s=34, u="h"), cards="".join(cards), cfg=cfg.replace("</", "<\\/"),
                        today=today, thr=thr,
                        flagged=(f'<li><b>{flagged}</b> {"abstract has" if flagged == 1 else "abstracts have"} reporting warnings worth checking first</li>' if flagged else ""))


_HOME = """<!DOCTYPE html><html lang="en"><head><meta charset="UTF-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<meta name="robots" content="noindex"><title>EPC Copilot · ESCMID Global 2027</title>
<style>
:root{{--bg:#060c18;--s1:#0c1a2e;--s2:#11233b;--bd:#1c3352;--tx:#c9d7ea;--dim:#7d93ae;--hi:#eef6ff;--ac:#4fc3f7;--gr:#34d399;--ye:#fbbf24}}
*{{box-sizing:border-box;margin:0;padding:0}}
body{{background:var(--bg);color:var(--tx);font:14px/1.55 system-ui,-apple-system,'Segoe UI',sans-serif;min-height:100vh;display:flex;flex-direction:column}}
.top{{display:flex;align-items:center;gap:12px;padding:14px 40px;border-bottom:1px solid var(--bd);background:rgba(6,12,24,.9)}}
.brand{{display:flex;align-items:center;gap:12px}}.brand b{{color:var(--hi);font-size:16px;letter-spacing:.01em}}
.brand span{{display:block;font-size:11px;color:var(--dim);letter-spacing:.08em;text-transform:uppercase}}
.top .r{{margin-left:auto;display:flex;align-items:center;gap:8px;font-size:12px;color:var(--dim)}}
.dot{{width:8px;height:8px;border-radius:50%;background:var(--gr);box-shadow:0 0 8px var(--gr)}}
.hero{{position:relative;overflow:hidden;padding:56px 40px 44px;border-bottom:1px solid var(--bd);
  background:radial-gradient(1200px 400px at 85% -10%,rgba(79,195,247,.18),transparent 60%),radial-gradient(900px 380px at 0% 120%,rgba(52,211,153,.10),transparent 60%),linear-gradient(180deg,#081428,#060c18)}}
.hero:after{{content:"";position:absolute;inset:0;background-image:linear-gradient(rgba(79,195,247,.05) 1px,transparent 1px),linear-gradient(90deg,rgba(79,195,247,.05) 1px,transparent 1px);background-size:40px 40px;mask-image:linear-gradient(180deg,#000,transparent 85%);pointer-events:none}}
.eyebrow{{font-size:12px;font-weight:700;letter-spacing:.16em;text-transform:uppercase;color:var(--ac)}}
.hero h1{{font-size:38px;line-height:1.15;color:var(--hi);margin:10px 0 12px;font-weight:750;letter-spacing:-.01em;max-width:860px}}
.hero h1 em{{font-style:normal;background:linear-gradient(90deg,var(--ac),var(--gr));-webkit-background-clip:text;background-clip:text;color:transparent}}
.hero p{{max-width:760px;color:#a9bdd6;font-size:15px}}
.meta{{display:flex;flex-wrap:wrap;gap:10px;margin-top:22px}}
.chip{{font-size:12px;border:1px solid var(--bd);background:rgba(12,26,46,.7);border-radius:999px;padding:5px 12px;color:var(--tx)}}
.chip b{{color:var(--hi)}}
main{{flex:1;padding:36px 40px 20px;max-width:1320px;width:100%;margin:0 auto}}
.sh{{display:flex;align-items:baseline;gap:12px;margin:0 0 14px}}.sh h2{{font-size:13px;letter-spacing:.14em;text-transform:uppercase;color:var(--dim);font-weight:700}}
.grid{{display:grid;grid-template-columns:repeat(auto-fill,minmax(340px,1fr));gap:18px}}
.card{{display:flex;flex-direction:column;background:linear-gradient(180deg,var(--s1),#0a1628);border:1px solid var(--bd);border-radius:14px;padding:22px 22px 16px;text-decoration:none;color:inherit;transition:transform .15s,border-color .15s,box-shadow .15s}}
a.card:hover{{transform:translateY(-3px);border-color:var(--ac);box-shadow:0 12px 32px rgba(0,0,0,.45),0 0 0 1px rgba(79,195,247,.25)}}
.card.off{{opacity:.55}}
.ch{{display:flex;align-items:center;gap:10px;margin-bottom:12px}}
.ic{{width:40px;height:40px;border-radius:10px;display:flex;align-items:center;justify-content:center}}
.ic-programme{{background:rgba(79,195,247,.12);color:var(--ac)}}.ic-proposals{{background:rgba(251,191,36,.12);color:var(--ye)}}.ic-abstracts{{background:rgba(52,211,153,.12);color:var(--gr)}}
.cn{{font-size:11px;letter-spacing:.14em;text-transform:uppercase;color:var(--dim);font-weight:700}}
.card h3{{font-size:19px;color:var(--hi);margin-bottom:6px;font-weight:700}}
.card p{{font-size:13px;color:#9fb2ca;flex:1}}
.kpis{{display:grid;grid-template-columns:repeat(3,1fr);gap:8px;margin-top:16px}}
.kpi{{background:rgba(6,12,24,.55);border:1px solid var(--bd);border-radius:9px;padding:9px 10px}}
.kv{{font:700 18px/1.1 ui-monospace,SFMono-Regular,Menlo,monospace;color:var(--hi)}}.kl{{font-size:10.5px;color:var(--dim);margin-top:3px;text-transform:uppercase;letter-spacing:.06em}}
.bar{{height:5px;border-radius:3px;background:#0a1526;border:1px solid var(--bd);margin-top:12px;overflow:hidden}}.fill{{height:100%;width:0;background:linear-gradient(90deg,var(--ac),var(--gr));transition:width .6s}}
.cf{{display:flex;justify-content:space-between;align-items:center;margin-top:14px;padding-top:12px;border-top:1px solid var(--bd);font-size:11.5px;color:var(--dim)}}
.go{{color:var(--ac);font-weight:700;font-size:13px}}
.row2{{display:grid;grid-template-columns:1.25fr 1fr;gap:18px;margin-top:30px}}
.panel{{background:var(--s1);border:1px solid var(--bd);border-radius:14px;padding:20px 22px}}
.panel h4{{font-size:12px;letter-spacing:.14em;text-transform:uppercase;color:var(--dim);margin-bottom:14px}}
.steps{{display:grid;grid-template-columns:repeat(3,1fr);gap:12px;counter-reset:s}}
.step{{position:relative;padding:12px 14px 12px 14px;border:1px solid var(--bd);border-radius:10px;background:rgba(6,12,24,.45)}}
.step:before{{counter-increment:s;content:counter(s);display:inline-flex;align-items:center;justify-content:center;width:22px;height:22px;border-radius:50%;background:var(--s2);border:1px solid var(--ac);color:var(--ac);font:700 11px ui-monospace,monospace;margin-bottom:8px}}
.step b{{display:block;color:var(--hi);font-size:13.5px;margin-bottom:3px}}.step span{{font-size:12px;color:#9fb2ca}}
ul.notes{{list-style:none;font-size:13px}}ul.notes li{{padding:7px 0;border-bottom:1px solid var(--bd)}}ul.notes li:last-child{{border:none}}
ul.notes b{{color:var(--hi)}}
code{{font-family:ui-monospace,Menlo,monospace;color:var(--ye);font-size:12px}}
footer{{padding:18px 40px;border-top:1px solid var(--bd);font-size:11.5px;color:var(--dim);display:flex;gap:14px;flex-wrap:wrap}}
footer span+span:before{{content:"·";margin-right:14px;color:var(--bd)}}
@media(max-width:900px){{.row2{{grid-template-columns:1fr}}.steps{{grid-template-columns:1fr}}.hero h1{{font-size:28px}}}}
</style></head><body>
<div class="top"><div class="brand">{mark}<div><b>EPC Copilot</b><span>Educational Programme Committee</span></div></div>
<div class="r"><span class="dot"></span>Local session · 127.0.0.1</div></div>
<section class="hero">
  <div class="eyebrow">ESCMID Global 2027 · Stockholm</div>
  <h1>Evidence-based programme building for <em>ESCMID Global 2027</em></h1>
  <p>Analyse the historical programme, review session proposals and score research abstracts in one place.
     Every module runs on this computer. Submissions are confidential and never leave it.</p>
  <div class="meta"><span class="chip">Review cycle <b>2027</b></span><span class="chip">Oral threshold <b>&ge; {thr}</b> weighted average</span>
  <span class="chip">Today <b>{today}</b></span></div>
</section>
<main>
  <div class="sh"><h2>Modules</h2></div>
  <div class="grid">{cards}</div>
  <div class="row2">
    <div class="panel"><h4>Review workflow</h4><div class="steps">
      <div class="step"><b>Know the programme</b><span>Check what ESCMID covered in 2021–2026, which topics are growing, and where the gaps are.</span></div>
      <div class="step"><b>Shape the sessions</b><span>Review proposals against the 11 EPC criteria, with novelty and duplication checks.</span></div>
      <div class="step"><b>Select the science</b><span>Score abstracts on the weighted grid, then enter the results in Key4events.</span></div>
    </div></div>
    <div class="panel"><h4>Your progress</h4><ul class="notes" id="notes">
      <li id="n-abs">No abstract scores saved in this browser yet</li>
      <li id="n-prop">No proposal reviews saved in this browser yet</li>{flagged}
      <li>Back up ratings with <b>Download CSV</b> in each review form</li>
    </ul></div>
  </div>
</main>
<footer><span>EPC Copilot, local instance</span><span>No network calls are made for abstract review</span><span>Ratings are stored in this browser at this address</span></footer>
<script>
(function(){{var C={cfg};
function load(k){{try{{return JSON.parse(localStorage.getItem(k)||"{{}}")}}catch(e){{return {{}}}}}}
function set(id,v){{var e=document.getElementById(id);if(e)e.innerHTML=v}}
var A=load(C.akey),n=0,oral=0,sum=0;
C.aids.forEach(function(id){{var r=A[id];if(!r||r.coi||!r.crit)return;var ok=true,s=0;C.crit.forEach(function(c){{var v=r.crit[c[0]];if(v===null||v===undefined||v==="")ok=false;else s+=c[2]*v}});
  if(ok){{n++;sum+=s;if(s>=C.thr)oral++}}}});
if(C.aids.length){{set("k-arev",n+"/"+C.aids.length);set("k-aoral",n?oral:"–");var f=document.getElementById("pb-abstracts");if(f)f.style.width=(100*n/C.aids.length)+"%";
  if(n)set("n-abs","<b>"+n+"</b> of "+C.aids.length+" abstracts scored. <b>"+oral+"</b> reach the oral threshold, mean "+(sum/n).toFixed(2))}}
var P=load(C.pkey),m=0;C.pids.forEach(function(id){{var r=P[id];if(r&&r.overall)m++}});
if(C.pids.length){{set("k-prev",m);set("k-ppct",Math.round(100*m/C.pids.length)+"%");var g=document.getElementById("pb-proposals");if(g)g.style.width=(100*m/C.pids.length)+"%";
  if(m)set("n-prop","<b>"+m+"</b> of "+C.pids.length+" proposals reviewed")}}
}})();
</script></body></html>"""


def _k4_status() -> dict:
    return {"cookie": bool(_K4["cookie"]), "since": _K4["since"]}


def _k4_row(row: dict, save: bool) -> dict:
    """Check (read-only) or save one review, using the same code as submit_reviews.py.
    A save re-checks first and refuses when the grid can't be mapped or the site's
    average differs from ours."""
    import submit_reviews as sr
    row = {str(k): ("" if v is None else str(v)) for k, v in (row or {}).items()}
    out = {"number": row.get("number", "")}
    with _K4_LOCK:
        if not _K4["cookie"]:
            return dict(out, auth=True, error="no Key4events cookie set")
        p = sr.plan_row(row, sr.load_meta(ABSTRACTS))
        if p["skip"]:
            return dict(out, skip=p["skip"])
        out.update(avg=round(p["avg"], 2), type=p["type"], acceptance=p["acceptance"])
        k4 = sr.K4(_K4["cookie"], base=K4_BASE or sr.BASE)
        try:
            chk = sr.check_one(k4, p, None, _K4["types"])
            out.update(site_avg=chk["site_avg"], mismatch=chk["mismatch"], same=chk["same"],
                       mapping=[[lab, qid, val] for lab, qid, val, _ in chk["mapping"]])
            if save:
                if chk["mismatch"]:
                    return dict(out, error=f"Key4events average {chk['site_avg']:.2f} differs from yours "
                                           f"{p['avg']:.2f}; not saved")
                out.update(sr.save_one(k4, p, chk))
        except PermissionError as e:
            _K4.update(cookie="", types={}, since=None)
            out.update(auth=True, error=f"{e}. Paste a fresh cookie.")
        except Exception as e:
            out["error"] = str(e)
    return out


def _k4_coi(number: str, reason: str) -> dict:
    """Declare a conflict of interest for one abstract (explicit, single-abstract action)."""
    import submit_reviews as sr
    out = {"number": number}
    with _K4_LOCK:
        if not _K4["cookie"]:
            return dict(out, auth=True, error="no Key4events cookie set")
        m = sr.load_meta(ABSTRACTS).get(number)
        if not m:
            return dict(out, error=f"abstract {number!r} not found in data/abstracts")
        k4 = sr.K4(_K4["cookie"], base=K4_BASE or sr.BASE)
        try:
            out.update(sr.declare_coi(k4, str(m.get("abstract_id") or ""), str(m.get("reviewer_id") or ""), reason))
        except PermissionError as e:
            _K4.update(cookie="", types={}, since=None)
            out.update(auth=True, error=f"{e}. Paste a fresh cookie.")
        except Exception as e:
            out["error"] = str(e)
    return out


class Handler(SimpleHTTPRequestHandler):
    def log_message(self, fmt, *args):   # quieter console
        pass

    _MAGIC = ((b"\x89PNG\r\n\x1a\n", "image/png"), (b"\xff\xd8\xff", "image/jpeg"), (b"GIF8", "image/gif"),
              (b"%PDF", "application/pdf"), (b"BM", "image/bmp"), (b"II*\x00", "image/tiff"), (b"MM\x00*", "image/tiff"))

    def guess_type(self, path):
        """Figures downloaded from Key4events often have names like 01_GetImage.ashx, which
        would be served as application/octet-stream (the browser downloads them). Detect the
        real type from the file's first bytes so they open in a browser tab instead."""
        t = super().guess_type(path)
        if t.startswith(("image/", "text/", "application/json", "application/javascript", "application/pdf")):
            return t
        try:
            with open(path, "rb") as f:
                head = f.read(16)
        except OSError:
            return t
        for sig, mime in self._MAGIC:
            if head.startswith(sig):
                return mime
        if head[:4] == b"RIFF" and head[8:12] == b"WEBP":
            return "image/webp"
        if head.lstrip()[:5].lower() in (b"<svg ", b"<?xml"):
            return "image/svg+xml"
        return t

    def end_headers(self):
        self.send_header("Cache-Control", "no-store")
        super().end_headers()

    def do_GET(self):
        path = self.path.split("?", 1)[0].split("#", 1)[0]
        if path.startswith("/api/"):
            return self._api("GET", path)
        if path in ("/", "/index.html"):
            return self._send_html(_home_page())
        name = path.lstrip("/")
        if name.endswith(".html") and "/" not in name and (OUTPUT / name).is_file():
            page = (OUTPUT / name).read_text(encoding="utf-8", errors="replace")
            return self._send_html(_inject_bar(page, name))
        return super().do_GET()

    def do_POST(self):
        path = self.path.split("?", 1)[0]
        if path.startswith("/api/"):
            return self._api("POST", path)
        self.send_error(405)

    # ── Key4events API (local page → this server → Key4events) ──
    def _send_json(self, obj, code=200):
        body = json.dumps(obj).encode("utf-8")
        self.send_response(code)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def _guard(self, method) -> str:
        """'' if the request comes from a copilot page on this machine, else the reason."""
        port = self.server.server_address[1]
        allowed = {f"localhost:{port}", f"127.0.0.1:{port}"}
        if self.client_address[0] != "127.0.0.1":
            return "not local"
        if (self.headers.get("Host") or "") not in allowed:
            return "bad host"
        origin = self.headers.get("Origin")
        if origin is not None and origin not in {f"http://{h}" for h in allowed}:
            return "bad origin"
        if method == "POST":
            if origin is None:
                return "missing origin"
            if not (self.headers.get("Content-Type") or "").startswith("application/json"):
                return "bad content type"
        if not hmac.compare_digest(self.headers.get("X-Copilot-Token") or "", TOKEN):
            return "bad token (reload the page)"
        return ""

    def _api(self, method, path):
        why = self._guard(method)
        if why:
            return self._send_json({"error": f"forbidden: {why}"}, 403)
        data = {}
        if method == "POST":
            n = int(self.headers.get("Content-Length") or 0)
            if n > MAX_BODY:
                return self._send_json({"error": "request too large"}, 413)
            try:
                data = json.loads(self.rfile.read(n) or b"{}")
            except Exception:
                return self._send_json({"error": "bad JSON"}, 400)
        try:
            if path == "/api/k4/status" and method == "GET":
                return self._send_json(_k4_status())
            if path == "/api/k4/cookie" and method == "POST":
                c = str(data.get("cookie") or "").strip()
                if c.lower().startswith("cookie:"):
                    c = c.split(":", 1)[1].strip()
                if "\n" in c or "\r" in c or len(c) > 16000:
                    return self._send_json({"error": "that does not look like a Cookie header value"}, 400)
                with _K4_LOCK:
                    _K4.update(cookie=c, types={}, since=time.strftime("%H:%M") if c else None)
                return self._send_json(_k4_status())
            if path == "/api/k4/coi" and method == "POST":
                return self._send_json(_k4_coi(str(data.get("number") or ""), str(data.get("reason") or "")))
            if path in ("/api/k4/check", "/api/k4/save") and method == "POST":
                return self._send_json(_k4_row(data.get("row") or {}, save=path.endswith("save")))
        except Exception as e:      # never echo request headers
            return self._send_json({"error": f"{type(e).__name__}: {e}"}, 500)
        return self._send_json({"error": "not found"}, 404)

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
    for f, _, short, _, _ in PAGES:
        if (OUTPUT / f).exists():
            print(f"    {short:<12} {url}{f}")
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
