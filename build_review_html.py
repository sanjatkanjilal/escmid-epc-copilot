"""
ESCMID 2027 Proposal Review — HTML generator.
Importable as a module or run directly.

Usage:
    python build_review_html.py               # reads data/output/proposals_tagged.json
    import build_review_html; html = build_review_html.generate_html(data_dict)
"""
import json
from pathlib import Path

CRITERIA = [
    ("C1","Hot / Timely / Controversial","Is the topic hot, timely, or controversial? Does it reflect current scientific priorities?"),
    ("C2","Not Duplicated","Not duplicated from ESCMID Global 2024/2025/2026, unless new developments justify resubmission."),
    ("C3","Cross-Disciplinary","Combines CM/ID/IC aspects; engages different disciplines (nurses, pharmacists) or age groups."),
    ("C4","Basic + Clinical Integration","Combines basic, translational, applied, and clinical aspects where applicable."),
    ("C5","Appropriate Format","The chosen session format is appropriate to meet the stated session goals."),
    ("C6","Relevant Collaborators","Study Groups, Affiliated Societies, or other organisations are appropriately involved."),
    ("C7","Adheres to Format Rules","Strictly adheres to format guidelines (number of talks, duration, etc.)."),
    ("C8","Proper Description","Proper description highlighting importance, relevance, and educational goals."),
    ("C9","Gender & Geographic Balance","Adequate balance. Underrepresented: young/female speakers, Eastern Europe, low-resource countries."),
    ("C10","Best Speakers / Not Self-Serving","Best speakers chosen; free from self-serving bias."),
    ("C11","Engages Young Investigators","Engages young investigators or new faces where applicable."),
]


def generate_html(data) -> str:
    """Generate the full review dashboard HTML.
    Accepts either a dict {proposals:[...], ...} or a bare list of proposals.
    """
    if isinstance(data, list):
        data = {"proposals": data, "tag_palette": {}, "total_hist": 0}

    proposals = data.get("proposals", [])
    n_prop    = len(proposals)
    n_hist    = data.get("total_hist", 0)

    # Clean surrogates before JSON serialisation
    raw       = json.dumps(data, ensure_ascii=True)
    data_json = raw

    crit_json   = json.dumps(CRITERIA, ensure_ascii=True)
    tag_pal_json = json.dumps(data.get("tag_palette", {}), ensure_ascii=True)

    return (_TEMPLATE
        .replace("__DATA_JSON__",   data_json)
        .replace("__CRIT_JSON__",   crit_json)
        .replace("__TAG_PAL_JSON__", tag_pal_json)
        .replace("__N_PROP__",      str(n_prop))
        .replace("__N_HIST__",      str(n_hist))
    )


_TEMPLATE = r"""
<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width,initial-scale=1.0">
<title>ESCMID 2027 Proposal Review</title>
<style>
:root{--bg:#080e1a;--surf:#0f1d2e;--surf2:#162336;--bdr:#1e3450;--text:#c8d8ec;--dim:#617d9b;--acc:#4fc3f7;--green:#34d399;--yellow:#fbbf24;--red:#f87171}
*{box-sizing:border-box;margin:0;padding:0}
body{background:var(--bg);color:var(--text);font-family:system-ui,sans-serif;font-size:13px;line-height:1.6;height:100vh;display:flex;flex-direction:column;overflow:hidden}
header{padding:10px 24px;border-bottom:1px solid var(--bdr);background:#0a1830;flex-shrink:0;display:flex;align-items:center;gap:14px}
.logo{font-size:15px;font-weight:700;color:#e8f4ff}.logo span{color:var(--acc)}
.hstats{display:flex;gap:14px;margin-left:auto}
.stat{display:flex;flex-direction:column}
.sn{font-family:monospace;font-size:17px;font-weight:700;line-height:1}
.sl{font-size:10px;color:var(--dim);text-transform:uppercase;letter-spacing:.1em}
.tabbar{display:flex;background:#080e1a;border-bottom:1px solid var(--bdr);flex-shrink:0;padding:0 24px}
.tab{padding:9px 13px;font-size:11px;font-weight:600;color:var(--dim);background:none;border:none;border-bottom:2px solid transparent;cursor:pointer;letter-spacing:.04em;text-transform:uppercase;white-space:nowrap;font-family:inherit;transition:color .15s,border-color .15s}
.tab:hover{color:var(--text)}.tab.active{color:var(--acc);border-color:var(--acc)}
.content{flex:1;min-height:0;position:relative}
.pane{display:none;position:absolute;inset:0;overflow-y:auto;padding:18px 24px}
.pane.active{display:block}
.card{background:var(--surf);border:1px solid var(--bdr);border-radius:8px;padding:14px 18px;margin-bottom:12px}
.filters{display:flex;flex-wrap:wrap;gap:8px;margin-bottom:12px;align-items:center}
.sb{flex:1;min-width:140px;max-width:240px;background:var(--surf2);border:1px solid var(--bdr);color:var(--text);padding:5px 11px;border-radius:16px;font-size:12px;font-family:inherit;outline:none}
.sb:focus,.esel:focus{border-color:var(--acc)}
.esel{background:var(--surf2);border:1px solid var(--bdr);color:var(--text);padding:5px 9px;border-radius:16px;font-size:11px;font-family:inherit;outline:none;cursor:pointer}
.tc{font-family:monospace;font-size:11px;color:var(--dim);margin-left:auto}
.ptable{width:100%;border-collapse:collapse;font-size:11px}
.ptable th{background:var(--surf2);color:var(--dim);font-weight:600;font-size:10px;text-transform:uppercase;padding:7px 9px;border:1px solid var(--bdr);text-align:left;white-space:nowrap}
.ptable td{padding:8px 9px;border:1px solid var(--bdr);vertical-align:top}
.ptable tr.cr{cursor:pointer}.ptable tr.cr:hover td{background:rgba(79,195,247,.05)}
.tp{display:inline-block;font-size:8px;padding:1px 5px;border-radius:8px;font-family:monospace;margin:1px 1px 1px 0;white-space:nowrap}
.badge{font-family:monospace;font-size:10px;padding:2px 6px;border-radius:8px;white-space:nowrap;display:inline-block}
#pane-review{display:none;position:absolute;inset:0;flex-direction:column;overflow:hidden;padding:0}
#pane-review.active{display:flex}
.rev-top{display:flex;align-items:center;gap:8px;padding:7px 18px;border-bottom:1px solid var(--bdr);background:var(--surf);flex-shrink:0;flex-wrap:wrap}
.rnbtn{background:var(--surf2);border:1px solid var(--bdr);color:var(--text);padding:4px 12px;border-radius:5px;font-size:11px;cursor:pointer;font-family:inherit;font-weight:600}
.rnbtn:hover{border-color:var(--acc);color:var(--acc)}
.rpos{font-family:monospace;font-size:11px;color:var(--dim);min-width:80px;text-align:center}
.rprog{font-size:11px;color:var(--green);margin-left:auto;font-family:monospace}
.savest{font-size:11px;color:var(--dim);font-family:monospace}
.dlbtn{background:rgba(52,211,153,.15);border:1px solid rgba(52,211,153,.4);color:var(--green);padding:4px 12px;border-radius:5px;font-size:11px;cursor:pointer;font-family:inherit;font-weight:600}
.dlbtn:hover{background:rgba(52,211,153,.25)}
.rev-body{display:grid;grid-template-columns:58% 42%;flex:1;overflow:hidden;min-height:0}
.rleft{overflow-y:auto;padding:16px 20px;border-right:1px solid var(--bdr)}
.rright{overflow-y:auto;padding:14px 16px;background:var(--surf2)}
.rleft::-webkit-scrollbar,.rright::-webkit-scrollbar{width:4px}
.rleft::-webkit-scrollbar-thumb,.rright::-webkit-scrollbar-thumb{background:var(--bdr)}
.sech{font-size:10px;font-weight:600;text-transform:uppercase;letter-spacing:.1em;color:var(--dim);margin:12px 0 5px}
.sech:first-child{margin-top:0}
.fg{display:grid;grid-template-columns:120px 1fr;gap:4px 8px;margin-bottom:8px}
.fl{font-size:10px;font-weight:600;text-transform:uppercase;letter-spacing:.07em;color:var(--dim);padding-top:2px}
.fv{font-size:12px;color:var(--text);line-height:1.5}
.trow{padding:5px 0;border-bottom:1px solid var(--bdr)}
.ttit{font-size:12px;color:#e8f4ff}.tspk{font-size:10px;color:var(--dim);margin-top:2px}
.crow{display:flex;align-items:center;gap:5px;padding:6px 0;border-bottom:1px solid rgba(30,52,80,.6)}
.clbl{position:relative;font-family:monospace;font-size:11px;color:var(--acc);cursor:help;min-width:30px;font-weight:700;user-select:none}
.ctip{display:none;position:fixed;background:#0a1525;border:1px solid var(--acc);border-radius:6px;padding:9px 13px;font-size:11px;color:var(--text);width:260px;z-index:9999;line-height:1.6;pointer-events:none;box-shadow:0 8px 24px rgba(0,0,0,.7)}
.clbl:hover .ctip{display:block}
.rgrp{display:flex;gap:3px}
.rb{width:30px;height:24px;border:1px solid var(--bdr);background:var(--surf);color:var(--dim);font-size:10px;font-family:monospace;border-radius:4px;cursor:pointer;display:flex;align-items:center;justify-content:center;transition:all .12s;flex-shrink:0;user-select:none}
.rb:hover{border-color:var(--acc);color:var(--acc)}
.rb.sel{background:var(--acc);border-color:var(--acc);color:#000;font-weight:700}
.rb.na{font-size:8px}.rb.na.sel{background:var(--dim);border-color:var(--dim);color:#fff}
.rb.ns{font-size:10px}
.rb.ns.sel{background:var(--yellow);border-color:var(--yellow);color:#000;font-weight:700}
.airow{margin-left:auto;display:flex;align-items:center;gap:2px;flex-shrink:0}
.aidot{width:7px;height:7px;border-radius:50%}
.ailbl{font-size:8px;color:var(--dim);font-family:monospace;min-width:14px;text-align:right}
.cshort{font-size:10px;color:var(--dim);min-width:110px;flex-shrink:0}
.stars{display:flex;gap:6px;margin:10px 0 4px}
.star{font-size:22px;cursor:pointer;user-select:none;line-height:1;transition:transform .1s}
.star:hover{transform:scale(1.2)}
.nota{width:100%;background:var(--surf);border:1px solid var(--bdr);color:var(--text);padding:8px 10px;border-radius:6px;font-size:12px;font-family:inherit;resize:vertical;min-height:80px;outline:none;margin-top:6px}
.nota:focus{border-color:var(--acc)}
.stype-card{background:var(--surf2);border:1px solid var(--bdr);border-radius:7px;padding:12px 16px;margin-bottom:10px}
.stype-head{font-size:13px;font-weight:700;color:#e8f4ff;margin-bottom:5px}
.stype-dur{font-size:10px;font-weight:600;color:var(--acc);background:rgba(79,195,247,.12);border:1px solid rgba(79,195,247,.25);border-radius:10px;padding:1px 8px;margin-left:8px;vertical-align:middle}
.stype-desc{font-size:12px;color:#b0c4d8;line-height:1.6;margin-bottom:8px}
.stype-rules{display:flex;flex-direction:column;gap:3px}
.stype-rule{font-size:11px;color:var(--dim);display:flex;align-items:baseline;gap:6px}
.stype-tip{cursor:help;border-bottom:1px dashed var(--dim)}
#stip-box{display:none;position:fixed;background:#0a1525;border:1px solid var(--acc);border-radius:6px;padding:10px 14px;font-size:11px;color:var(--text);width:300px;z-index:99999;line-height:1.7;pointer-events:none;box-shadow:0 8px 24px rgba(0,0,0,.8)}
.sr-icon{font-size:11px;flex-shrink:0;width:18px}

.people-block{margin-bottom:6px}
.plabel{font-size:9px;font-weight:700;text-transform:uppercase;letter-spacing:.1em;color:var(--acc);margin:8px 0 3px}
.prow{padding:3px 0;line-height:1.5}
.prow.speaker{padding-left:10px}
.pname{font-size:12px;color:#e8f4ff;font-weight:600}
.ploc{font-size:11px;color:var(--dim)}
.topic-block{padding:6px 0;border-bottom:1px solid var(--bdr)}
.topic-block:last-child{border-bottom:none}
.sim-card{padding:9px 0;border-bottom:1px solid var(--bdr)}
.sim-card:last-child{border-bottom:none}
.sim-split{display:grid;grid-template-columns:1fr 1fr;gap:12px;align-items:start}
.sim-left{}
.sim-right{padding-left:10px;border-left:1px solid var(--bdr)}
.sim-head{display:flex;align-items:center;gap:6px;flex-wrap:wrap;margin-bottom:4px}
.sim-pct{font-family:monospace;font-size:10px;font-weight:700;padding:1px 7px;border-radius:9px;border:1px solid;background:rgba(0,0,0,.2)}
.sim-tc{font-size:10px;padding:1px 7px;border-radius:9px;border:1px solid;background:rgba(0,0,0,.2);cursor:help}
.sim-code{font-family:monospace;font-size:11px;color:var(--acc)}
.sim-type{font-size:10px;color:var(--dim);background:var(--surf2);border:1px solid var(--bdr);padding:1px 6px;border-radius:8px}
.sim-title{font-size:12px;color:#e8f4ff;font-weight:600;margin-bottom:3px}
.sim-chairs{font-size:11px;color:var(--dim);margin-bottom:3px}
.sim-clbl{font-size:9px;font-weight:700;text-transform:uppercase;letter-spacing:.07em;color:var(--dim);margin-right:4px}
.sim-tags{margin-top:3px}
.sim-talks-list{margin:0 0 0 14px;padding:0;list-style:decimal}
.sim-talks-list li{font-size:11px;color:#b0c4d8;line-height:1.5;margin-bottom:2px}
.jumpsel{background:var(--surf2);border:1px solid var(--bdr);color:var(--text);padding:4px 8px;border-radius:5px;font-size:11px;font-family:monospace;outline:none;cursor:pointer;max-width:260px}
.sbarwrap{display:flex;align-items:center;gap:8px;margin:3px 0;cursor:pointer;padding:3px 4px;border-radius:4px;transition:background .15s}
.sbarwrap:hover{background:rgba(79,195,247,.07)}
.sbarlbl{font-size:11px;min-width:220px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
.sbar{flex:1;height:8px;background:var(--surf2);border-radius:4px;overflow:hidden}
.sbarfill{height:100%;border-radius:4px}
.ccard{background:var(--surf2);border:1px solid var(--bdr);border-radius:7px;padding:13px 17px;margin-bottom:8px;display:grid;grid-template-columns:50px 180px 1fr;gap:10px;align-items:start}
.ccode{font-family:monospace;font-size:14px;font-weight:700;color:var(--acc)}
.cname{font-size:12px;font-weight:600;color:#e8f4ff;line-height:1.4}
.cdesc{font-size:12px;color:var(--dim);line-height:1.6}
</style>
</head>
<body>
<header>
  <div class="logo">ESCMID 2027 <span>Proposal Review</span></div>
  <div class="hstats">
    <div class="stat"><span class="sn" style="color:var(--acc)" id="hn">__N_PROP__</span><span class="sl">Proposals</span></div>
    <div class="stat"><span class="sn" style="color:var(--yellow)">__N_HIST__</span><span class="sl">Hist. sessions</span></div>
    <div class="stat"><span class="sn" style="color:var(--green)" id="hrev">0</span><span class="sl">Reviewed</span></div>
  </div>
</header>
<div class="tabbar">
  <button class="tab active" data-tab="proposals">Proposals</button>
  <button class="tab" data-tab="review">Review Form</button>
  <button class="tab" data-tab="scores">Scores</button>
  <button class="tab" data-tab="criteria">Criteria</button>
</div>
<div class="content">
  <div class="pane active" id="pane-proposals">
    <h2 style="font-size:14px;font-weight:700;color:#e8f4ff;margin-bottom:4px">All Proposals</h2>
    <p style="font-size:12px;color:var(--dim);margin-bottom:12px">Click any row to open the Review Form. N=Novelty, T=Trend, AI=heuristic score.</p>
    <div class="card" style="padding:12px 16px">
      <div class="filters">
        <input class="sb" id="ps" placeholder="Search...">
        <select class="esel" id="pc"><option value="">All categories</option></select>
        <select class="esel" id="pt"><option value="">All types</option></select>
        <select class="esel" id="po">
          <option value="id">Sort: ID</option>
          <option value="novelty">Sort: Novelty</option>
          <option value="trend">Sort: Trend</option>
          <option value="ai">Sort: AI score</option>
        </select>
        <span class="tc" id="pct"></span>
      </div>
      <div style="overflow-x:auto">
        <table class="ptable">
          <thead><tr><th>ID</th><th>Title</th><th>Category</th><th>Type</th><th>Tags</th><th>N</th><th>T</th><th>AI</th><th>Done</th></tr></thead>
          <tbody id="ptb"></tbody>
        </table>
      </div>
    </div>
  </div>
  <div id="pane-review">
    <div class="rev-top">
      <button class="rnbtn" id="btnprev">&#8592; Prev</button>
      <div class="rpos" id="rpos">1 / __N_PROP__</div>
      <button class="rnbtn" id="btnnext">Next &#8594;</button>
      <select class="jumpsel" id="rjump"><option value="">Jump to proposal...</option></select>
      <input class="jumpsel" id="rjump-pos" type="number" min="1" max="__N_PROP__" placeholder="Go to #" title="Type position (1–208) or proposal ID and press Enter" style="width:90px;font-family:monospace">
      <span class="savest" id="savest"></span>
      <span class="rprog" id="rprog">0 / __N_PROP__ reviewed</span>
      <button class="dlbtn" id="btncsv">Download CSV</button>
      <button class="dlbtn" id="btnimport" style="background:rgba(251,191,36,.12);border-color:rgba(251,191,36,.4);color:var(--yellow)">Import CSV</button>
      <input type="file" id="csv-file-input" accept=".csv" style="display:none">
    </div>
    <div class="rev-body">
      <div class="rleft" id="rleft">Select a proposal to begin.</div>
      <div class="rright" id="rright"></div>
    </div>
  </div>
  <div class="pane" id="pane-scores">
    <h2 style="font-size:14px;font-weight:700;color:#e8f4ff;margin-bottom:4px">Scores</h2>
    <p style="font-size:12px;color:var(--dim);margin-bottom:12px">Click any bar to open that proposal in the Review Form.</p>
    <div style="display:grid;grid-template-columns:1fr 1fr;gap:14px">
      <div class="card" style="display:flex;flex-direction:column">
        <div style="font-size:10px;font-weight:600;text-transform:uppercase;letter-spacing:.1em;color:var(--dim);margin-bottom:8px;flex-shrink:0">Novelty (highest first)</div>
        <div id="nb" style="overflow-y:auto;flex:1;max-height:calc(100vh - 230px)"></div>
      </div>
      <div class="card" style="display:flex;flex-direction:column">
        <div style="font-size:10px;font-weight:600;text-transform:uppercase;letter-spacing:.1em;color:var(--dim);margin-bottom:8px;flex-shrink:0">Trend (positive = growing)</div>
        <div id="tb" style="overflow-y:auto;flex:1;max-height:calc(100vh - 230px)"></div>
      </div>
    </div>
  </div>
  <div class="pane" id="pane-criteria">
    <h2 style="font-size:14px;font-weight:700;color:#e8f4ff;margin-bottom:4px">Scoring Criteria</h2>
    <p style="font-size:12px;color:var(--dim);margin-bottom:16px">Session format reference and EPC scoring criteria. Score each criterion 1–5 or N/A in the Review Form. Hover criterion labels for descriptions.</p>
    <div id="stlist">
<div style="margin-bottom:20px">
  <div style="font-size:13px;font-weight:700;color:#e8f4ff;margin-bottom:14px;padding-bottom:6px;border-bottom:1px solid var(--bdr)">
    Session Formats
  </div>

  <!-- Scientific Programme -->
  <div style="font-size:10px;font-weight:700;text-transform:uppercase;letter-spacing:.12em;color:var(--acc);margin-bottom:10px">
    Scientific Programme (~2/3 of proposals)
  </div>

  <div class="stype-card">
    <div class="stype-head">Keynote Lecture <span class="stype-dur">60 min</span></div>
    <div class="stype-desc">State-of-the-art review of a hot CM/ID topic for a broad audience (specialists and non-specialists). Speaker is a field leader.</div>
    <div class="stype-rules">
      <div class="stype-rule"><span class="sr-icon">🎤</span> 45 min talk + Q&amp;A</div>
      <div class="stype-rule"><span class="sr-icon">👤</span> 1 speaker</div>
      <div class="stype-rule"><span class="sr-icon">🪑</span> 2 chairpersons from 2 different countries</div>
    </div>
  </div>

  <div class="stype-card">
    <div class="stype-head">Keynote Scientific Interview <span class="stype-dur">60 min</span></div>
    <div class="stype-desc">Two experts as interviewer (chair-moderator) and interviewee (keynote speaker) discuss current experience and future challenges. May feature differing opinions or contrasting approaches.</div>
    <div class="stype-rules">
      <div class="stype-rule"><span class="sr-icon">🎤</span> 45–50 min interview + Q&amp;A</div>
      <div class="stype-rule"><span class="sr-icon">👥</span> 1 speaker + 1 chairperson from different countries</div>
    </div>
  </div>

  <div class="stype-card">
    <div class="stype-head">Symposium <span class="stype-dur">60 or 120 min</span></div>
    <div class="stype-desc">Renowned speakers covering CM/ID/IC/PH topics: recent developments, literature reviews, or pro/con debates. Multidisciplinary sessions combining fundamental, translational, applied and clinical aspects are encouraged.</div>
    <div class="stype-rules">
      <div class="stype-rule" style="font-weight:600;color:#e8f4ff">1-hour symposium</div>
      <div class="stype-rule"><span class="sr-icon">🎤</span> 2 talks × 25 min + 5 min Q&amp;A each</div>
      <div class="stype-rule"><span class="sr-icon">👤</span> 2 speakers from 2 different countries</div>
      <div class="stype-rule"><span class="sr-icon">🪑</span> 2 chairpersons from 2 additional countries</div>
      <div class="stype-rule" style="font-weight:600;color:#e8f4ff;margin-top:6px">2-hour symposium</div>
      <div class="stype-rule"><span class="sr-icon">🎤</span> 4 talks × 25 min + 5 min Q&amp;A each</div>
      <div class="stype-rule"><span class="sr-icon">👤</span> 4 speakers from ≥3 different countries</div>
      <div class="stype-rule"><span class="sr-icon">🪑</span> 2 chairpersons from 2 additional countries (if possible)</div>
    </div>
  </div>

  <!-- Educational Programme -->
  <div style="font-size:10px;font-weight:700;text-transform:uppercase;letter-spacing:.12em;color:var(--acc);margin:18px 0 10px">
    Educational Programme (~1/3 of proposals)
  </div>

  <div class="stype-card">
    <div class="stype-head">Meet-the-Expert <span class="stype-dur">60 min</span></div>
    <div class="stype-desc">Practical, discussion-focused sessions targeting a smaller audience. Experts exchange personal views, discuss cases and experiences ("how best to…" format). Lively discussion and audience engagement are central.</div>
    <div class="stype-rules">
      <div class="stype-rule"><span class="sr-icon">🎤</span> 2 × 10–12 min short talks + lively discussion</div>
      <div class="stype-rule"><span class="sr-icon">👥</span> 2 speakers (Experts) from different countries</div>
      <div class="stype-rule"><span class="sr-icon">🪑</span> No chairperson</div>
    </div>
  </div>

  <div class="stype-card">
    <div class="stype-head">Educational Session <span class="stype-dur">120 min (or 180 min)</span></div>
    <div class="stype-desc">Interactive education through review talks and/or case studies on core CM/ID/IC/PH topics. Talks should be complementary and cohesive. 3-hour sessions may be considered in special circumstances.</div>
    <div class="stype-rules">
      <div class="stype-rule"><span class="sr-icon">🎤</span> 4 talks × 20 min + 40 min discussion</div>
      <div class="stype-rule"><span class="sr-icon">👤</span> 4 speakers from ≥3 different countries</div>
      <div class="stype-rule"><span class="sr-icon">🪑</span> 2 chairpersons from 2 additional countries (if possible)</div>
    </div>
  </div>
</div>
</div><div id="critlist"></div>
  </div>
</div>
<script>
var D=__DATA_JSON__;
var PP=D.proposals||[];
var CR=__CRIT_JSON__;
var TP=__TAG_PAL_JSON__;
var STORE='escmid_2027_review';
function tclr(t){var k=Object.keys(TP);for(var i=0;i<k.length;i++){if(t.indexOf(k[i])===0)return TP[k[i]];}return'#617d9b';}
function h2r(h,a){var r=parseInt(h.slice(1,3),16),g=parseInt(h.slice(3,5),16),b=parseInt(h.slice(5,7),16);return'rgba('+r+','+g+','+b+','+a+')';}
function nc(n){return n>0.7?'var(--green)':n>0.4?'var(--yellow)':'var(--red)';}
function tc2(t){return t>0.1?'var(--green)':t<-0.1?'var(--red)':'var(--yellow)';}
function sc(n){return n>=4?'var(--green)':n>=3?'var(--yellow)':'var(--red)';}
function loadAll(){try{var s=localStorage.getItem(STORE);return s?JSON.parse(s):{};}catch(e){return{};}}
function saveAll(d){try{localStorage.setItem(STORE,JSON.stringify(d));}catch(e){}}
function loadR(pid){var a=loadAll();return a[String(pid)]||{};}
function saveR(pid,r){var a=loadAll();a[String(pid)]=r;saveAll(a);updateProgress();var el=document.getElementById('savest');if(el)el.textContent='Saved';}
function countReviewed(){return PP.filter(function(p){return loadR(p.proposal_id).overall;}).length;}
function updateProgress(){var n=countReviewed();var h=document.getElementById('hrev');if(h)h.textContent=n;var rp=document.getElementById('rprog');if(rp)rp.textContent=n+' / '+PP.length+' reviewed';}
updateProgress();
document.querySelectorAll('.tab').forEach(function(b){b.addEventListener('click',function(){
  document.querySelectorAll('.tab').forEach(function(x){x.classList.remove('active');});b.classList.add('active');
  var tab=b.getAttribute('data-tab');
  document.querySelectorAll('.pane').forEach(function(p){p.classList.remove('active');});
  var rv=document.getElementById('pane-review');rv.classList.remove('active');
  if(tab==='review'){rv.classList.add('active');if(!revInited)initReview();renderReview();}
  else{var pane=document.getElementById('pane-'+tab);if(pane)pane.classList.add('active');if(tab==='scores'&&!barsBuilt)buildBars();if(tab==='criteria'&&!critBuilt)buildCriteria();}
});});
var cats=[],types=[];
PP.forEach(function(p){if(p.category&&cats.indexOf(p.category)<0)cats.push(p.category);if(p.session_type&&types.indexOf(p.session_type)<0)types.push(p.session_type);});
cats.sort();types.sort();
var pcEl=document.getElementById('pc');cats.forEach(function(c){pcEl.innerHTML+='<option>'+c+'</option>';});
var ptEl=document.getElementById('pt');types.forEach(function(t){ptEl.innerHTML+='<option>'+t+'</option>';});
var pS='',pC='',pT='',pO='id';
function trClick(el){ openInReview(parseInt(el.getAttribute('data-idx'))); }
function importCSV(){
  document.getElementById('csv-file-input').click();
}
document.addEventListener('DOMContentLoaded', function(){
  var inp = document.getElementById('csv-file-input');
  if(inp) inp.addEventListener('change', function(e){
    var file = e.target.files[0];
    if(!file) return;
    var reader = new FileReader();
    reader.onload = function(ev){
      var text = ev.target.result;
      var rows = text.split('\n');
      if(rows.length < 2){ alert('CSV appears empty.'); return; }
      // Parse header
      var hdr = parseCSVRow(rows[0]);
      var idIdx      = hdr.indexOf('ID');
      var overallIdx = hdr.indexOf('Overall');
      var notesIdx   = hdr.indexOf('Personal Notes') >= 0 ? hdr.indexOf('Personal Notes') : hdr.indexOf('Notes');
      var notes2Idx  = hdr.indexOf('EPC 1 Meeting Notes');
      var critCodes  = ['C1','C2','C3','C4','C5','C6','C7','C8','C9','C10','C11'];
      var critIdxs   = critCodes.map(function(c){ return hdr.indexOf(c); });
      if(idIdx < 0){ alert('CSV missing ID column.'); return; }
      var imported = 0, skipped = 0;
      for(var i=1; i<rows.length; i++){
        var row = parseCSVRow(rows[i]);
        if(!row || !row[idIdx]) continue;
        var pid = String(row[idIdx]).trim();
        var r = loadR(pid);
        critCodes.forEach(function(code, ci){
          var val = critIdxs[ci] >= 0 ? (row[critIdxs[ci]]||'').trim() : '';
          if(val !== '') r[code] = isNaN(Number(val)) ? val : Number(val);
        });
        if(overallIdx >= 0){
          var ov = (row[overallIdx]||'').trim();
          if(ov !== '') r.overall = isNaN(Number(ov)) ? ov : Number(ov);
        }
        if(notesIdx >= 0){
          var notes = (row[notesIdx]||'').trim();
          if(notes !== '') r.notes = notes;
        }
        if(typeof notes2Idx !== 'undefined' && notes2Idx >= 0){
          var notes2 = (row[notes2Idx]||'').trim();
          if(notes2 !== '') r.notes2 = notes2;
        }
        saveR(pid, r);
        if(r.overall) imported++; else skipped++;
      }
      updateProgress();
      renderTable();
      alert('Import complete: ' + imported + ' rated, ' + skipped + ' unrated rows restored.');
      e.target.value = ''; // reset so same file can be re-imported
    };
    reader.readAsText(file);
  });
});
function parseCSVRow(row){
  // Handles quoted fields with commas inside
  var result = [], cur = '', inQ = false;
  for(var i=0; i<row.length; i++){
    var ch = row[i];
    if(ch==='"' && !inQ){ inQ=true; continue; }
    if(ch==='"' && inQ){
      if(row[i+1]==='"'){ cur+='"'; i++; } // escaped quote
      else inQ=false;
      continue;
    }
    if(ch===',' && !inQ){ result.push(cur); cur=''; continue; }
    cur+=ch;
  }
  result.push(cur);
  return result;
}


function rbClick(el){var pid=el.getAttribute('data-pid'),code=el.getAttribute('data-code'),val=el.getAttribute('data-val');var r=loadR(pid);if(String(r[code])===String(val)){delete r[code];saveR(pid,r);renderReview();}else{setScore(pid,code,val);}}
function starClick(el){var pid=el.getAttribute('data-pid'),val=parseInt(el.getAttribute('data-val'));var r=loadR(pid);if(r.overall===val){delete r.overall;saveR(pid,r);renderReview();}else{setScore(pid,'overall',val);}}
function renderTable(){
  var q=pS.toLowerCase();
  var f=PP.filter(function(p){
    if(pC&&(p.category||'')!==pC)return false;
    if(pT&&(p.session_type||'')!==pT)return false;
    if(q&&[(p.session_title||''),(p.category||''),(p.motivation||'')].join(' ').toLowerCase().indexOf(q)<0)return false;
    return true;
  });
  if(pO==='novelty')f.sort(function(a,b){return(b.score_novelty||0)-(a.score_novelty||0);});
  else if(pO==='trend')f.sort(function(a,b){return(b.score_trend||0)-(a.score_trend||0);});
  else if(pO==='ai')f.sort(function(a,b){return((b.ai_rating&&b.ai_rating.overall)||0)-((a.ai_rating&&a.ai_rating.overall)||0);});
  else f.sort(function(a,b){return String(a.proposal_id).localeCompare(String(b.proposal_id));});
  document.getElementById('pct').textContent=f.length+' proposals';
  var rows='';
  f.forEach(function(p){
    var idx=PP.indexOf(p);
    var tags=(p.tags||[]).slice(0,3).map(function(t){return'<span class="tp" style="background:'+h2r(tclr(t),.18)+';color:'+tclr(t)+';border:1px solid '+h2r(tclr(t),.3)+'">'+t.replace(/^[a-z_]+_/,'')+'</span>';}).join('');
    var n=p.score_novelty||0,tr=p.score_trend||0,ai=p.ai_rating&&p.ai_rating.overall;
    var nb='<span class="badge" style="background:'+h2r(nc(n),.18)+';color:'+nc(n)+';border:1px solid '+h2r(nc(n),.35)+'">'+n.toFixed(2)+'</span>';
    var tb='<span class="badge" style="background:'+h2r(tc2(tr),.18)+';color:'+tc2(tr)+';border:1px solid '+h2r(tc2(tr),.35)+'">'+(tr>0?'+':'')+tr.toFixed(2)+'</span>';
    var aib=ai?'<span class="badge" style="background:'+h2r(sc(ai),.18)+';color:'+sc(ai)+';border:1px solid '+h2r(sc(ai),.35)+'">'+ai+'/5</span>':'--';
    var done=loadR(p.proposal_id).overall?'&#10003;':'';
    rows+='<tr class="cr" data-idx="'+idx+'" onclick="trClick(this)"><td style="font-family:monospace;font-size:10px;color:var(--acc);white-space:nowrap">#'+p.proposal_id+'</td>';
    rows+='<td style="max-width:280px"><strong style="color:#e8f4ff">'+(p.session_title||'(no title)')+'</strong></td>';
    rows+='<td style="max-width:130px;color:var(--dim);font-size:11px">'+((p.category||'').replace(/^\\d+\.\\s*/,''))+'</td>';
    rows+='<td style="white-space:nowrap;font-size:11px;color:var(--dim)">'+(p.session_type||'')+'</td>';
    rows+='<td>'+tags+'</td><td>'+nb+'</td><td>'+tb+'</td><td>'+aib+'</td>';
    rows+='<td style="text-align:center;color:var(--green);font-weight:700">'+done+'</td></tr>';
  });
  document.getElementById('ptb').innerHTML=rows;
}
renderTable();
document.getElementById('ps').addEventListener('input',function(e){pS=e.target.value;renderTable();});
document.getElementById('pc').addEventListener('change',function(e){pC=e.target.value;renderTable();});
document.getElementById('pt').addEventListener('change',function(e){pT=e.target.value;renderTable();});
document.getElementById('po').addEventListener('change',function(e){pO=e.target.value;renderTable();});
var curIdx=0,revInited=false;
function initReview(){
  revInited=true;
  var sel=document.getElementById('rjump');
  PP.forEach(function(p,i){sel.innerHTML+='<option value="'+i+'">#'+p.proposal_id+' '+(p.session_title||'').substring(0,50)+'</option>';});
  document.getElementById('btnprev').addEventListener('click',function(){curIdx=Math.max(0,curIdx-1);renderReview();});
  document.getElementById('btnnext').addEventListener('click',function(){curIdx=Math.min(PP.length-1,curIdx+1);renderReview();});
  document.getElementById('rjump').addEventListener('change',function(e){if(e.target.value!==''){curIdx=parseInt(e.target.value);renderReview();}});
  document.getElementById('rjump-pos').addEventListener('keydown',function(e){
    if(e.key!=='Enter') return;
    var raw=parseInt(e.target.value); if(isNaN(raw)) return;
    // Try as position first (1-based), then as proposal ID
    var byPos=raw>=1 && raw<=PP.length ? raw-1 : -1;
    var byId =PP.findIndex(function(p){return String(p.proposal_id)===String(raw);});
    var target = byId >= 0 ? byId : byPos;
    if(target >= 0){ curIdx=target; renderReview(); e.target.value=''; e.target.blur(); }
    else{ e.target.style.borderColor='var(--red)'; setTimeout(function(){e.target.style.borderColor='';},1000); }
  });
  document.getElementById('btncsv').addEventListener('click',downloadCSV);
  document.getElementById('btnimport').addEventListener('click',importCSV);
  document.addEventListener('keydown',function(e){
    var rv=document.getElementById('pane-review');
    if(rv&&rv.classList.contains('active')){if(e.key==='ArrowRight'){curIdx=Math.min(PP.length-1,curIdx+1);renderReview();}if(e.key==='ArrowLeft'){curIdx=Math.max(0,curIdx-1);renderReview();}}
  });
}
function openInReview(idx){
  curIdx=idx;
  document.querySelectorAll('.tab').forEach(function(x){x.classList.remove('active');});
  document.querySelectorAll('.pane').forEach(function(x){x.classList.remove('active');});
  var rv=document.getElementById('pane-review');rv.classList.add('active');
  document.querySelector('.tab[data-tab="review"]').classList.add('active');
  if(!revInited)initReview();
  renderReview();
}
var SESSION_DESCS = {
  'Keynote lecture':              '<strong>Keynote Lecture (60 min)</strong><br>State-of-the-art review of a hot CM/ID topic for a broad audience. 45 min talk + Q&amp;A.<br>• 1 speaker<br>• 2 chairs from different countries',
  'Keynote Scientific Interview': '<strong>Keynote Scientific Interview (60 min)</strong><br>Interviewer (chair) + interviewee (speaker) discussing current experience and future challenges. May feature differing opinions. 45–50 min + Q&amp;A.<br>• 1 speaker + 1 chair from different countries',
  '1-hour Symposium':             '<strong>1-Hour Symposium (60 min)</strong><br>Overview of recent developments, literature review, or pro/con debate.<br>• 2 talks × 25 min + 5 min Q&amp;A each<br>• 2 speakers from 2 different countries<br>• 2 chairs from 2 additional countries',
  '2-hour Symposium':             '<strong>2-Hour Symposium (120 min)</strong><br>Broader coverage of CM/ID/IC/PH topics. Multidisciplinary sessions encouraged.<br>• 4 talks × 25 min + 5 min Q&amp;A each<br>• 4 speakers from ≥3 different countries<br>• 2 chairs from 2 additional countries (if possible)',
  'Meet-the-Expert':              '<strong>Meet-the-Expert (60 min)</strong><br>Practical, interactive sessions targeting a smaller audience. Exchange of personal views, case discussion, direct Q&amp;A.<br>• 2 experts × 10–12 min short talks + lively discussion<br>• No chairperson',
  '2-hour Educational Session':   '<strong>2-Hour Educational Session (120 min)</strong><br>Interactive education via review talks and/or case studies. Talks should be complementary and cohesive.<br>• 4 talks × 20 min + 40 min discussion<br>• 4 speakers from ≥3 different countries<br>• 2 chairs from 2 additional countries (if possible)',
  '3-hour Educational Session':   '<strong>3-Hour Educational Session (180 min)</strong><br>Extended educational format for special circumstances. Same structure as 2h with additional depth.<br>• Speakers from ≥3 different countries<br>• 2 chairs (if possible)',
  'Oral Session':    '<strong>Oral Session</strong><br>Competitive oral abstract presentations on a focused topic.',
  'ePoster Flash':   '<strong>ePoster Flash Session</strong><br>Short ePoster presentations with audience interaction.',
  'Late-Breaking':   '<strong>Late-Breaking Session</strong><br>Late-breaking oral abstract presentations.',
  'Case Session':    '<strong>Case Session</strong><br>Interactive case-based presentations and discussion.',
  'Pipeline':        '<strong>Pipeline Session</strong><br>Industry pipeline presentations.',
};


// Session type tooltip — uses fixed positioning to avoid clip issues
document.addEventListener('mouseover', function(e){
  var el = e.target.closest ? e.target.closest('.stype-tip') : null;
  if(!el) return;
  var stype = el.getAttribute('data-stype');
  var desc  = SESSION_DESCS[stype] || stype;
  var box   = document.getElementById('stip-box');
  if(!box) return;
  box.innerHTML = desc;
  box.style.display = 'block';
  var r = el.getBoundingClientRect();
  var bw = 300, bh = box.offsetHeight || 120;
  var left = Math.min(r.left, window.innerWidth - bw - 10);
  var top  = r.bottom + 6;
  if(top + bh > window.innerHeight) top = r.top - bh - 6;
  box.style.left = left + 'px';
  box.style.top  = top  + 'px';
});
document.addEventListener('mouseout', function(e){
  var el = e.target.closest ? e.target.closest('.stype-tip') : null;
  if(!el) return;
  var box = document.getElementById('stip-box');
  if(box) box.style.display = 'none';
});

var CSHORT={"C1": "Hot/Timely", "C2": "Not duplicate", "C3": "Cross-disciplinary", "C4": "Basic+Clinical", "C5": "Format", "C6": "Collaborators", "C7": "Follows rules", "C8": "Description", "C9": "Balance", "C10": "Best speakers", "C11": "Young faces"};
function renderReview(){
  var p=PP[curIdx]; if(!p) return;
  document.getElementById('rpos').textContent=(curIdx+1)+' / '+PP.length;
  document.getElementById('rjump').value=curIdx;
  var r=loadR(p.proposal_id), ai=p.ai_rating||{}, n=p.score_novelty||0, tr=p.score_trend||0;

  // ── Person name helpers ────────────────────────────────────────────────────
  function stripPerson(raw){
    // Remove email (everything after |)
    var s=raw.split('|')[0].trim();
    // Strip honorifics: Mr, Ms, Mrs, Dr, Prof, combinations
    s=s.replace(/^(Mr\s+Prof\.|Ms\s+Dr\.|Mr\s+Dr\.|Ms\s+Prof\.|Prof\.|Dr\.|Mr|Ms|Mrs)\s+/i,'');
    // Normalize multiple spaces
    return s.replace(/\s{2,}/g,' ').trim();
  }
  function parsePeople(fieldStr){
    // Split by ; and clean each entry
    if(!fieldStr) return [];
    return fieldStr.split(';').map(function(p){ return stripPerson(p); }).filter(Boolean);
  }
  function personTag(nameWithLoc){
    // Split "Luigia Scudeller, Pavia, Italy" → name + location
    var idx=nameWithLoc.indexOf(',');
    if(idx<0) return '<span class="pname">'+nameWithLoc+'</span>';
    var name=nameWithLoc.slice(0,idx).trim();
    var loc =nameWithLoc.slice(idx+1).trim();
    return '<span class="pname">'+name+'</span><span class="ploc"> &middot; '+loc+'</span>';
  }
  function renderPeopleBlock(label, fieldStr){
    var people=parsePeople(fieldStr);
    if(!people.length) return '';
    var rows=people.map(function(p){
      return '<div class="prow">'+personTag(p)+'</div>';
    }).join('');
    return '<div class="plabel">'+label+'</div>'+rows;
  }

  // ── Tags ──────────────────────────────────────────────────────────────────
  var tags=(p.tags||[]).map(function(t){
    return '<span class="tp" style="background:'+h2r(tclr(t),.18)+';color:'+tclr(t)+';border:1px solid '+h2r(tclr(t),.3)+'">'+t+'</span>';
  }).join(' ');

  // ── Topics + Speakers ─────────────────────────────────────────────────────
  var topicsHtml='';
  var tits=(p.topic_titles||'').split('|');
  var spkGroups=(p.topic_speakers||'').split('|');
  var numTopics=Math.max(tits.length, spkGroups.length);
  var hasAnyContent=false;
  for(var ti=0; ti<numTopics; ti++){
    var tit=(tits[ti]||'').trim();
    var spkRaw=(spkGroups[ti]||'').trim();
    var spks=spkRaw?parsePeople(spkRaw):[];
    if(!tit && !spks.length) continue;
    hasAnyContent=true;
    topicsHtml+='<div class="topic-block">';
    if(tit) topicsHtml+='<div class="ttit">'+tit+'</div>';
    if(spks.length){
      topicsHtml+=spks.map(function(s){
        return '<div class="prow speaker">'+personTag(s)+'</div>';
      }).join('');
    }
    topicsHtml+='</div>';
  }

  // ── Similar sessions ──────────────────────────────────────────────────────
  var simsHtml='';
  (p.similar_sessions||[]).forEach(function(s){
    var pct=(s.similarity*100).toFixed(0);
    var col=s.similarity>0.5?'var(--red)':s.similarity>0.25?'var(--yellow)':'var(--green)';
    var sharedTags=(s.shared_tags||[]).map(function(t){
      return '<span class="tp" style="background:'+h2r(tclr(t),.18)+';color:'+tclr(t)+';border:1px solid '+h2r(tclr(t),.3)+'">'+t.replace(/^[a-z_]+_/,'')+'</span>';
    }).join('');
    var otherTags=(s.tags||[]).filter(function(t){return !(s.shared_tags||[]).includes(t);}).map(function(t){
      return '<span class="tp" style="background:rgba(97,125,155,.12);color:var(--dim);border:1px solid rgba(97,125,155,.25)">'+t.replace(/^[a-z_]+_/,'')+'</span>';
    }).join('');
    var chairs='';
    if(s.chairs){
      chairs=s.chairs.split(';').map(function(c){
        // Take only the part before | (strip email), strip honorific, normalise spaces
        var n=c.split('|')[0].replace(/^(Mr|Ms|Mrs|Dr|Prof\.?|Mr Prof\.|Ms Dr\.?)\s+/i,'').replace(/\s{2,}/g,' ').trim();
        // Truncate if bio text has leaked in (anything > 80 chars is suspicious)
        if(n.length>80) n=n.substring(0,77)+'...';
        return n;
      }).filter(Boolean).join(' &middot; ');
    }
    var talks=s.talk_titles||[];
    // Strip speaker bios from talk titles
    // Bios typically start with: 'Name is a...', 'Name studied...', 'Name completed...'
    function cleanTalkTitle(t){
      // Split on common bio trigger phrases (sentence after speaker name)
      var bioTriggers=/\b(is a |studied |completed |works at |graduated |was born |received |obtained |joined |leads |heads |serves |currently |has been |has more than )\d{0,4}/i;
      var dotIdx=t.search(bioTriggers);
      if(dotIdx>30) t=t.substring(0,dotIdx).trim().replace(/[·\s]+$/,'');
      // Also hard-truncate anything over 160 chars
      if(t.length>160) t=t.substring(0,157)+'...';
      return t;
    }
    var talksList=talks.length
      ? '<ol class="sim-talks-list">'+talks.map(function(t){var ct=cleanTalkTitle(t);return ct?'<li>'+ct+'</li>':'';}).filter(Boolean).join('')+'</ol>'
      : '<span style="color:var(--dim);font-size:11px;font-style:italic">No talk data</span>';
    // Type compatibility badge
    var tcPct=s.type_compat!=null?Math.round(s.type_compat*100):null;
    var tcCol=tcPct==null?'var(--dim)':tcPct>=90?'var(--green)':tcPct>=65?'var(--yellow)':'var(--red)';
    var tcLabel=tcPct!=null?'<span class="sim-tc" style="color:'+tcCol+';border-color:'+tcCol+'" title="Format compatibility: how likely this historical session represents a true duplicate given its session type">'+tcPct+'% format match</span>':'';
    // Raw tag overlap (before type adjustment)
    var rawPct=s.tag_overlap!=null?Math.round(s.tag_overlap*100):pct;
    simsHtml+='<div class="sim-card">'
      +'<div class="sim-split">'
      +'<div class="sim-left">'
      +'<div class="sim-head">'
      +'<span class="sim-pct" style="color:'+col+';border-color:'+col+'" title="Type-adjusted overlap: tag similarity × format compatibility">'+pct+'% adj. overlap</span>'
      +'<span class="sim-pct" style="color:var(--dim);border-color:var(--dim);opacity:0.7" title="Raw tag overlap (Jaccard similarity of 94-tag sets)">'+rawPct+'% tags</span>'
      +tcLabel
      +'<span class="sim-code">'+s.year+' '+s.code+'</span>'
      +(s.type?'<span class="sim-type">'+s.type+'</span>':'')
      +'</div>'
      +'<div class="sim-title">'+s.title+'</div>'
      +(chairs?'<div class="sim-chairs"><span class="sim-clbl">Chairs</span> '+chairs+'</div>':'')
      +((sharedTags||otherTags)?'<div class="sim-tags">'+sharedTags+otherTags+'</div>':'')
      +'</div>'
      +'<div class="sim-right">'
      +'<div class="sim-clbl" style="margin-bottom:4px">Talk titles</div>'
      +talksList
      +'</div>'
      +'</div>'
      +'</div>';
  });;

  // ── Build left panel ──────────────────────────────────────────────────────
  var lh='';
  lh+='<div style="font-size:11px;color:var(--dim);margin-bottom:4px">#'+p.proposal_id
    +(p.session_type?' &middot; <span class="stype-tip" data-stype="'+p.session_type+'">'+p.session_type+'</span>':'')+(p.category?' &middot; '+p.category:'')+'</div>';
  lh+='<div style="font-size:17px;font-weight:700;color:#e8f4ff;line-height:1.35;margin-bottom:10px">'+(p.session_title||'(no title)')+'</div>';
  if(tags) lh+='<div style="margin-bottom:8px;line-height:1.8">'+tags+'</div>';

  // Scores row
  lh+='<div style="display:flex;gap:8px;margin-bottom:10px;flex-wrap:wrap">';
  lh+='<span class="badge" style="background:'+h2r(nc(n),.18)+';color:'+nc(n)+';border:1px solid '+h2r(nc(n),.35)+'">Novelty '+n.toFixed(2)+'</span>';
  lh+='<span class="badge" style="background:'+h2r(tc2(tr),.18)+';color:'+tc2(tr)+';border:1px solid '+h2r(tc2(tr),.35)+'">Trend '+(tr>0?'+':'')+tr.toFixed(2)+'</span>';
  if(ai.overall) lh+='<span class="badge" style="background:'+h2r(sc(ai.overall),.18)+';color:'+sc(ai.overall)+';border:1px solid '+h2r(sc(ai.overall),.35)+'">AI '+ai.overall+'/5</span>';
  lh+='</div>';

  if(ai.rationale) lh+='<div style="font-size:11px;color:var(--dim);font-style:italic;margin-bottom:12px;padding:8px 12px;background:var(--surf2);border-radius:6px;border-left:3px solid var(--acc)">AI: '+ai.rationale+'</div>';

  // People section
  var peopleHtml='';
  peopleHtml+=renderPeopleBlock('Chair', p.chairs);
  peopleHtml+=renderPeopleBlock('Reserve Chair', p.reserve_chairs);
  if(p.champion){
    var champ=stripPerson(p.champion);
    peopleHtml+='<div class="plabel">Champion</div><div class="prow">'+personTag(champ)+'</div>';
  }
  if(p.proposing_entities){
    peopleHtml+='<div class="plabel">Proposing Entity</div><div class="prow"><span class="pname">'+p.proposing_entities+'</span></div>';
  }
  if(peopleHtml){
    lh+='<div class="sech">People</div><div class="people-block">'+peopleHtml+'</div>';
  }

  // Topics / Speakers
  if(hasAnyContent){
    lh+='<div class="sech">Topics &amp; Speakers ('+p.num_topics+')</div>'+topicsHtml;
  }

  // Description
  if(p.motivation){
    lh+='<div class="sech">Description</div>'
      +'<div style="font-size:12px;color:#b0c4d8;line-height:1.75;white-space:pre-wrap">'+p.motivation+'</div>';
  }

  // Similar sessions
  if(simsHtml){
    lh+='<div class="sech" style="margin-top:14px">Similar Historical Sessions</div>'+simsHtml;
  }

  document.getElementById('rleft').innerHTML=lh;

  // ── Right panel — rating form ─────────────────────────────────────────────
  var pid=String(p.proposal_id);
  var rh='<div style="font-size:12px;font-weight:600;color:#e8f4ff;margin-bottom:12px">Your Rating</div>';
  CR.forEach(function(crit){
    var code=crit[0], name=crit[1], desc=crit[2], aiVal=ai[code], saved=r[code];
    var opts=[1,2,3,4,5,'N/A','?'].map(function(v){
      var isSel=String(saved)===String(v);
      var cls='rb'+(v==='N/A'?' na':v==='?'?' ns':'')+(isSel?' sel':'');
      return '<div class="'+cls+'" data-pid="'+pid+'" data-code="'+code+'" data-val="'+v+'" onclick="rbClick(this)">'+v+'</div>';
    }).join('');
    var aiHtml='';
    if(typeof aiVal==='number'){
      var dots='';
      for(var di=1;di<=5;di++) dots+='<div class="aidot" style="background:'+(di<=aiVal?'var(--acc)':'rgba(255,255,255,.15)')+'"></div>';
      aiHtml='<div class="airow">'+dots+'<div class="ailbl">'+aiVal+'</div></div>';
    }
    rh+='<div class="crow">'
      +'<div class="clbl">'+code+'<div class="ctip"><strong>'+name+'</strong><br>'+desc+'</div></div>'
      +'<div class="cshort">'+(CSHORT[code]||'')+'</div>'
      +'<div class="rgrp">'+opts+'</div>'+aiHtml+'</div>';
  });

  // Stars
  var ov=r.overall||0, starsHtml='';
  for(var si=1;si<=5;si++){
    starsHtml+='<div class="star" data-pid="'+pid+'" data-val="'+si+'" onclick="starClick(this)">'+(si<=ov?'&#9733;':'&#9734;')+'</div>';
  }
  rh+='<div style="font-size:11px;font-weight:600;color:var(--dim);text-transform:uppercase;letter-spacing:.1em;margin-top:10px">Overall Rating</div>';
  rh+='<div class="stars">'+starsHtml+'</div>';
  rh+='<div style="font-size:11px;font-weight:600;color:var(--dim);text-transform:uppercase;letter-spacing:.1em;margin-top:10px">Personal Notes</div>';
  rh+='<textarea class="nota" id="nota_'+pid+'">'+(r.notes||'')+'</textarea>';
  rh+='<div style="font-size:11px;font-weight:600;color:var(--yellow);text-transform:uppercase;letter-spacing:.1em;margin-top:12px">EPC 1 Meeting Notes</div>';
  rh+='<textarea class="nota" id="nota2_'+pid+'" style="border-color:rgba(251,191,36,.35)">'+(r.notes2||'')+'</textarea>';
  document.getElementById('rright').innerHTML=rh;
  var ta=document.getElementById('nota_'+pid);
  if(ta) ta.addEventListener('input',function(){ saveNotes(pid); });
  var ta2=document.getElementById('nota2_'+pid);
  if(ta2) ta2.addEventListener('input',function(){ saveNotes2(pid); });
}

function setScore(pid,code,val){var r=loadR(pid);r[code]=isNaN(Number(val))?val:Number(val)||val;saveR(pid,r);renderReview();}
function saveNotes(pid){var ta=document.getElementById('nota_'+pid);if(!ta)return;var r=loadR(pid);r.notes=ta.value;saveR(pid,r);}
function saveNotes2(pid){var ta=document.getElementById('nota2_'+pid);if(!ta)return;var r=loadR(pid);r.notes2=ta.value;saveR(pid,r);}
var barsBuilt=false;
function buildBars(){
  barsBuilt=true;
  var byN=PP.slice().sort(function(a,b){return(b.score_novelty||0)-(a.score_novelty||0);});
  var nh='';
  byN.forEach(function(p){var idx=PP.indexOf(p),n=p.score_novelty||0,col=nc(n);nh+='<div class="sbarwrap" data-idx="'+idx+'" onclick="trClick(this)"><div class="sbarlbl">#'+p.proposal_id+' '+(p.session_title||'').substring(0,42)+'</div><div class="sbar"><div class="sbarfill" style="width:'+(n*100).toFixed(0)+'%;background:'+col+'"></div></div><span style="font-family:monospace;font-size:10px;color:'+col+';min-width:34px">'+n.toFixed(2)+'</span></div>';});
  document.getElementById('nb').innerHTML=nh;
  var byT=PP.slice().sort(function(a,b){return(b.score_trend||0)-(a.score_trend||0);});
  var th='';
  byT.forEach(function(p){var idx=PP.indexOf(p),t=p.score_trend||0,col=tc2(t),pct=Math.min(Math.abs(t)*50,50);th+='<div class="sbarwrap" data-idx="'+idx+'" onclick="trClick(this)"><div class="sbarlbl">#'+p.proposal_id+' '+(p.session_title||'').substring(0,42)+'</div><div class="sbar" style="display:flex"><div style="flex:1;display:flex;justify-content:flex-end"><div style="width:'+(t<0?pct:0)+'%;background:var(--red);height:8px;border-radius:2px 0 0 2px"></div></div><div style="width:1px;background:var(--bdr)"></div><div style="flex:1"><div style="width:'+(t>0?pct:0)+'%;background:var(--green);height:8px;border-radius:0 2px 2px 0"></div></div></div><span style="font-family:monospace;font-size:10px;color:'+col+';min-width:44px">'+(t>0?'+':'')+t.toFixed(2)+'</span></div>';});
  document.getElementById('tb').innerHTML=th;
}
var critBuilt=false;
function buildCriteria(){critBuilt=true;var h='';CR.forEach(function(c){h+='<div class="ccard"><div class="ccode">'+c[0]+'</div><div class="cname">'+c[1]+'</div><div class="cdesc">'+c[2]+'</div></div>';});document.getElementById('critlist').innerHTML=h;}
function downloadCSV(){
  var hdrs=['ID','Title','Category','Type','Chairs','Tags','Novelty','Trend','AI Overall'];
  CR.forEach(function(c){hdrs.push(c[0]);});hdrs.push('Overall','Personal Notes','EPC 1 Meeting Notes');
  var rows=[hdrs];
  PP.forEach(function(p){var r=loadR(p.proposal_id),ai=p.ai_rating||{};var row=[p.proposal_id,p.session_title||'',p.category||'',p.session_type||'',(p.chairs||'').replace(/\\s*\|\\s*/g,' | '),(p.tags||[]).join('; '),p.score_novelty||'',p.score_trend||'',ai.overall||''];CR.forEach(function(c){row.push(r[c[0]]||'');});row.push(r.overall||'',r.notes||'',r.notes2||'');rows.push(row);});
  var csv=rows.map(function(r){return r.map(function(v){return'"'+String(v==null?'':v).replace(/"/g,'""')+'"';}).join(',');}).join('\n');
  var blob=new Blob([csv],{type:'text/csv;charset=utf-8;'});var url=URL.createObjectURL(blob);var a=document.createElement('a');a.href=url;a.download='proposal_ratings_escmid_2027.csv';document.body.appendChild(a);a.click();document.body.removeChild(a);URL.revokeObjectURL(url);
}
</script>
<div id="stip-box"></div>
</body>
</html>
"""



if __name__ == "__main__":
    import sys
    candidates = [
        Path("data/output/proposals_tagged.json"),
        Path("data/output/Proposal_Review_data.json"),
    ]
    src = next((p for p in candidates if p.exists()), None)
    if not src:
        print("No proposals JSON found. Run proposal_reviewer.py first.")
        sys.exit(1)
    with open(src) as f:
        raw = json.load(f)
    html = generate_html(raw)
    out = Path("data/output/Proposal_Review.html")
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text(html, encoding="utf-8")
    print(f"Written {len(html):,} bytes to {out}")
