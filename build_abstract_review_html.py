"""
ESCMID abstract review form — HTML generator (used by abstract_reviewer.py).

The page is fully self-contained (no CDN, no network). Ratings are stored in the
browser's localStorage and can be exported / imported as CSV.
"""
import json


def generate_html(data: dict) -> str:
    blob = json.dumps(data, ensure_ascii=True).replace("</", "<\\/")
    return _TEMPLATE.replace("__DATA_JSON__", blob).replace("__N__", str(len(data.get("abstracts", []))))


_TEMPLATE = r"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width,initial-scale=1.0">
<meta name="robots" content="noindex">
<title>ESCMID 2027 Abstract Review</title>
<style>
:root{--bg:#080e1a;--surf:#0f1d2e;--surf2:#162336;--bdr:#1e3450;--text:#c8d8ec;--dim:#7890ab;--acc:#4fc3f7;--green:#34d399;--yellow:#fbbf24;--red:#f87171}
*{box-sizing:border-box;margin:0;padding:0}
body{background:var(--bg);color:var(--text);font-family:system-ui,sans-serif;font-size:13px;line-height:1.6;height:100vh;display:flex;flex-direction:column;overflow:hidden}
header{padding:10px 24px;border-bottom:1px solid var(--bdr);background:#0a1830;display:flex;align-items:center;gap:14px;flex-shrink:0}
.logo{font-size:15px;font-weight:700;color:#e8f4ff}.logo span{color:var(--acc)}
.conf{font-size:10px;color:var(--yellow);border:1px solid rgba(251,191,36,.4);border-radius:10px;padding:1px 8px}
.hstats{display:flex;gap:16px;margin-left:auto}.stat{display:flex;flex-direction:column}
.sn{font-family:monospace;font-size:17px;font-weight:700;line-height:1}.sl{font-size:10px;color:var(--dim);text-transform:uppercase;letter-spacing:.1em}
.tabbar{display:flex;border-bottom:1px solid var(--bdr);padding:0 24px;flex-shrink:0}
.tab{padding:9px 13px;font-size:11px;font-weight:600;color:var(--dim);background:none;border:none;border-bottom:2px solid transparent;cursor:pointer;text-transform:uppercase;letter-spacing:.04em;font-family:inherit}
.tab:hover{color:var(--text)}.tab.active{color:var(--acc);border-color:var(--acc)}
.content{flex:1;min-height:0;position:relative}
.pane{display:none;position:absolute;inset:0;overflow-y:auto;padding:18px 24px}.pane.active{display:block}
.card{background:var(--surf);border:1px solid var(--bdr);border-radius:8px;padding:14px 18px;margin-bottom:12px}
.filters{display:flex;flex-wrap:wrap;gap:8px;margin-bottom:12px;align-items:center}
.sb,.esel{background:var(--surf2);border:1px solid var(--bdr);color:var(--text);padding:5px 11px;border-radius:16px;font-size:12px;font-family:inherit;outline:none}
.sb{flex:1;min-width:160px;max-width:280px}
.tc{font-family:monospace;font-size:11px;color:var(--dim);margin-left:auto}
table.t{width:100%;border-collapse:collapse;font-size:11px}
table.t th{background:var(--surf2);color:var(--dim);font-size:10px;text-transform:uppercase;padding:7px 9px;border:1px solid var(--bdr);text-align:left;white-space:nowrap;cursor:pointer}
table.t td{padding:7px 9px;border:1px solid var(--bdr);vertical-align:top}
table.t tr.cr{cursor:pointer}table.t tr.cr:hover td{background:rgba(79,195,247,.05)}
.tp{display:inline-block;font-size:9px;padding:1px 6px;border-radius:8px;font-family:monospace;margin:1px 2px 1px 0;white-space:nowrap;border:1px solid}
.badge{font-family:monospace;font-size:10px;padding:1px 7px;border-radius:8px;display:inline-block;white-space:nowrap}
.fl-bad{color:var(--red)}.fl-warn{color:var(--yellow)}.fl-info{color:var(--dim)}
#pane-review{display:none;position:absolute;inset:0;flex-direction:column;overflow:hidden;padding:0}#pane-review.active{display:flex}
.rev-top{display:flex;align-items:center;gap:8px;padding:7px 18px;border-bottom:1px solid var(--bdr);background:var(--surf);flex-wrap:wrap;flex-shrink:0}
.btn{background:var(--surf2);border:1px solid var(--bdr);color:var(--text);padding:4px 12px;border-radius:5px;font-size:11px;cursor:pointer;font-family:inherit;font-weight:600}
.btn:hover{border-color:var(--acc);color:var(--acc)}
.btn.g{background:rgba(52,211,153,.13);border-color:rgba(52,211,153,.4);color:var(--green)}
.btn.y{background:rgba(251,191,36,.1);border-color:rgba(251,191,36,.4);color:var(--yellow)}
.rpos{font-family:monospace;font-size:11px;color:var(--dim);min-width:70px;text-align:center}
.rprog{font-size:11px;color:var(--green);margin-left:auto;font-family:monospace}
.rev-body{display:grid;grid-template-columns:60% 40%;flex:1;min-height:0;overflow:hidden}
.rleft{overflow-y:auto;padding:16px 22px;border-right:1px solid var(--bdr)}
.rright{overflow-y:auto;padding:14px 18px;background:var(--surf2)}
.atitle{font-size:16px;font-weight:700;color:#e8f4ff;line-height:1.4;margin:4px 0 8px}
.meta{font-size:11px;color:var(--dim);margin-bottom:6px}.meta b{color:var(--text);font-weight:600}
.sech{font-size:10px;font-weight:700;text-transform:uppercase;letter-spacing:.1em;color:var(--acc);margin:16px 0 5px}
.sect{font-size:13.5px;line-height:1.7;color:#dbe7f5;white-space:pre-wrap}
.flags{margin:8px 0;padding:8px 12px;background:rgba(0,0,0,.2);border:1px solid var(--bdr);border-radius:6px}
.flags div{font-size:12px}
.figs{display:flex;flex-wrap:wrap;gap:12px}
.fig{background:var(--surf);border:1px solid var(--bdr);border-radius:6px;padding:8px;max-width:100%}
.fig img{max-width:100%;max-height:420px;display:block;cursor:zoom-in;background:#fff}
.fig .cap{font-size:11px;color:var(--dim);margin-top:4px}
.kv{display:grid;grid-template-columns:220px 1fr;gap:3px 10px;font-size:12px}.kv .k{color:var(--dim)}
.simrow{padding:5px 0;border-bottom:1px solid var(--bdr);font-size:12px}.simrow:last-child{border:none}
.pct{font-family:monospace;font-size:10px;border:1px solid;border-radius:9px;padding:0 6px;margin-right:6px}
.lbl{font-size:10px;font-weight:700;text-transform:uppercase;letter-spacing:.1em;color:var(--dim);margin:14px 0 6px}
.lbl:first-child{margin-top:0}
.sgrid{display:grid;grid-template-columns:repeat(7,1fr);gap:4px}
.sbtn{border:1px solid var(--bdr);background:var(--surf);color:var(--dim);border-radius:5px;padding:5px 2px;cursor:pointer;text-align:center;font-family:inherit;user-select:none}
.sbtn .v{font-family:monospace;font-size:15px;font-weight:700;display:block;line-height:1.1}
.sbtn .w{font-size:8.5px;line-height:1.15;display:block}
.sbtn:hover{border-color:var(--acc);color:var(--acc)}
.sbtn.sel{background:var(--acc);border-color:var(--acc);color:#000}
.tgrid{display:flex;gap:6px}
.tbtn{flex:1;border:1px solid var(--bdr);background:var(--surf);color:var(--dim);border-radius:5px;padding:6px;cursor:pointer;font-family:inherit;font-size:12px;font-weight:600}
.tbtn:hover{border-color:var(--acc);color:var(--acc)}
.tbtn.sel.t0{background:var(--green);border-color:var(--green);color:#000}
.tbtn.sel.t1{background:var(--acc);border-color:var(--acc);color:#000}
.tbtn.sel.t2{background:var(--red);border-color:var(--red);color:#000}
.rrow{display:flex;align-items:center;gap:6px;padding:4px 0;border-bottom:1px solid rgba(30,52,80,.6)}
.rcode{font-family:monospace;font-size:11px;color:var(--acc);font-weight:700;min-width:24px;cursor:help}
.rname{font-size:11px;min-width:150px;cursor:help}
.rb{width:26px;height:22px;border:1px solid var(--bdr);background:var(--surf);color:var(--dim);font-size:10px;font-family:monospace;border-radius:4px;cursor:pointer;display:flex;align-items:center;justify-content:center}
.rb:hover{border-color:var(--acc)}.rb.sel{background:var(--acc);border-color:var(--acc);color:#000;font-weight:700}
.hint{font-size:11px;color:var(--dim);margin-top:4px}
textarea.ta{width:100%;background:var(--surf);border:1px solid var(--bdr);color:var(--text);padding:8px 10px;border-radius:6px;font-size:12.5px;font-family:inherit;resize:vertical;min-height:110px;outline:none}
textarea.ta:focus{border-color:var(--acc)}
.cc{font-size:10px;color:var(--dim);text-align:right;font-family:monospace}
.chk{display:flex;align-items:center;gap:6px;font-size:12px;margin-top:10px}
.hist{display:flex;align-items:flex-end;gap:10px;height:170px;padding:10px 0}
.hbar{flex:1;display:flex;flex-direction:column;align-items:center;justify-content:flex-end;height:100%}
.hbar .b{width:100%;background:var(--acc);border-radius:4px 4px 0 0;min-height:2px}
.hbar .n{font-family:monospace;font-size:12px;margin-bottom:3px}
.hbar .x{font-size:10px;color:var(--dim);margin-top:4px;text-align:center;line-height:1.2}
.hide{display:none}
.avgbox{display:flex;align-items:center;gap:14px;background:var(--surf);border:1px solid var(--bdr);border-radius:8px;padding:10px 14px}
.avl{font-size:10px;text-transform:uppercase;letter-spacing:.1em;color:var(--dim)}
.avn{font-family:monospace;font-size:26px;font-weight:700;line-height:1.1}
.avm{font-size:12px;line-height:1.4}
.crow{display:flex;align-items:center;justify-content:space-between;gap:6px;padding:5px 6px;border:1px solid transparent;border-bottom:1px solid rgba(30,52,80,.6);border-radius:5px}
.crow.act{border-color:var(--acc);background:rgba(79,195,247,.06)}
.cname{font-size:12px;cursor:help}.cw{font-family:monospace;font-size:10px;color:var(--acc);margin-left:4px}
.cbtns{display:flex;gap:3px}
.ti{width:100%;background:var(--surf);border:1px solid var(--bdr);color:var(--text);padding:6px 10px;border-radius:6px;font-size:12.5px;font-family:inherit;outline:none}
.ti:focus{border-color:var(--acc)}
</style>
</head>
<body>
<header>
  <div class="logo">ESCMID 2027 <span>Abstract Review</span></div>
  <span class="conf" title="This page runs entirely in your browser. Nothing is uploaded.">Confidential · local only</span>
  <div class="hstats">
    <div class="stat"><span class="sn" style="color:var(--acc)">__N__</span><span class="sl">Abstracts</span></div>
    <div class="stat"><span class="sn" style="color:var(--green)" id="hrev">0</span><span class="sl">Reviewed</span></div>
    <div class="stat"><span class="sn" style="color:var(--yellow)" id="havg">–</span><span class="sl">Mean avg</span></div>
  </div>
</header>
<div class="tabbar">
  <button class="tab active" data-tab="list">Abstracts</button>
  <button class="tab" data-tab="review">Review form</button>
  <button class="tab" data-tab="summary">Summary</button>
  <button class="tab" data-tab="k4">Key4events</button>
  <button class="tab" data-tab="guide">Guide</button>
</div>
<div class="content">
  <div class="pane active" id="pane-list">
    <div class="card">
      <div class="filters">
        <input class="sb" id="fs" placeholder="Search title / text / tags…">
        <select class="esel" id="fth"><option value="">All themes</option></select>
        <select class="esel" id="fty"><option value="">All requested types</option></select>
        <select class="esel" id="fst"><option value="">All</option><option value="todo">To do</option><option value="done">Reviewed</option></select>
        <span class="tc" id="fct"></span>
      </div>
      <table class="t"><thead><tr>
        <th data-s="number">#</th><th data-s="title">Title</th><th data-s="type">Requested</th><th>Design</th><th>Tags</th>
        <th data-s="novelty" title="1 − similarity to the closest past ESCMID session / talk title">Novelty</th>
        <th data-s="flags">Flags</th><th data-s="score" title="Weighted average of the 5 criteria (0–6)">Avg</th><th data-s="sugg">Suggested</th>
      </tr></thead><tbody id="tb"></tbody></table>
    </div>
  </div>

  <div id="pane-review">
    <div class="rev-top">
      <button class="btn" id="bprev">&#8592; Prev</button><div class="rpos" id="rpos"></div><button class="btn" id="bnext">Next &#8594;</button>
      <button class="btn" id="bnexttodo" title="Jump to next abstract without all 5 criteria + type">Next to-do</button>
      <select class="esel" id="rjump"></select>
      <span class="hint" id="savest"></span>
      <span class="rprog" id="rprog"></span>
      <button class="btn g" id="bcsv">Download CSV</button>
      <button class="btn y" id="bimp">Import CSV</button><input type="file" id="fimp" accept=".csv" class="hide">
    </div>
    <div class="rev-body"><div class="rleft" id="rleft"></div><div class="rright" id="rright"></div></div>
  </div>

  <div class="pane" id="pane-summary">
    <div style="display:grid;grid-template-columns:1fr 1fr;gap:14px">
      <div class="card"><div class="lbl">Weighted-average distribution</div><div class="hist" id="shist"></div><div class="hint" id="sthr"></div></div>
      <div class="card"><div class="lbl">Suggested type</div><div id="stype"></div>
        <div class="lbl">Requested → suggested</div><div id="sxt"></div></div>
    </div>
    <div class="card"><div class="lbl">Ranking (click to open)</div>
      <table class="t"><thead><tr><th>Rank</th><th>#</th><th>Title</th><th>Requested</th><th id="srankcrit" colspan="5">Rel · Meth · Qual · Nov · Clar</th><th>Avg</th><th>Suggested</th><th>Comment</th></tr></thead><tbody id="srank"></tbody></table>
    </div>
  </div>

  <div class="pane" id="pane-k4">
    <div class="card hide" id="k4off"><div class="lbl">Key4events</div>
      <div style="font-size:12.5px">Saving to Key4events works only when this page is opened through the copilot server:
      run <code>python copilot_server.py</code> and use <code>http://localhost:8080</code>.</div></div>
    <div id="k4on">
      <div class="card"><div class="lbl">1 · Key4events session</div>
        <div class="filters">
          <input type="password" class="sb" id="k4c" placeholder="Paste the Cookie request header value" autocomplete="off" spellcheck="false" style="max-width:520px">
          <button class="btn g" id="k4set">Use cookie</button><button class="btn" id="k4clr">Forget</button>
          <span class="hint" id="k4st"></span>
        </div>
        <div class="hint">Log in to Key4events, open DevTools → Network, click any request to escmid.reg.key4events.com and copy the
        <b>Cookie</b> request header. The copilot server keeps it in memory only. It is not saved to disk or to this browser,
        it is sent only to escmid.reg.key4events.com, and it is forgotten when you stop the server.</div>
      </div>
      <div class="card"><div class="lbl">2 · Check, then save drafts</div>
        <div class="filters">
          <button class="btn" id="k4chk">Check against Key4events (read-only)</button>
          <button class="btn g" id="k4save" disabled>Save selected as drafts</button>
          <label class="hint" style="cursor:pointer"><input type="checkbox" id="k4all"> select all not yet submitted</label>
          <span class="tc" id="k4prog"></span>
        </div>
        <div style="font-size:12px;color:var(--yellow);border:1px solid rgba(251,191,36,.4);border-radius:6px;padding:7px 11px;margin-bottom:10px">
          Saving here is the same as pressing <b>Save</b> on the Key4events grid: it stores a draft. To finalise, tick the rows on the
          Key4events reviewing page, click <b>Permanently save selected reviews</b> and confirm. The copilot never does that step.</div>
        <table class="t"><thead><tr><th></th><th>#</th><th>Title</th><th title="Weighted average in this form">Your avg</th>
          <th title="Average Key4events calculates for the same scores">Site avg</th><th>Type</th><th>Recommended</th><th>Status</th></tr></thead>
          <tbody id="k4tb"></tbody></table>
      </div>
    </div>
  </div>

  <div class="pane" id="pane-guide">
    <div class="card" id="guide"></div>
  </div>
</div>
<div id="tip" style="display:none;position:fixed;z-index:9999;background:#0a1525;border:1px solid var(--acc);border-radius:6px;padding:8px 12px;font-size:11px;max-width:300px;pointer-events:none"></div>
<script>
"use strict";
var D=__DATA_JSON__;
var A=D.abstracts, SC=D.score_scale, TY=D.types, CR=D.criteria, THR=D.oral_threshold, TP=D.tag_palette||{}, BASE=D.img_base||"";
var KEY=D.store_key||"escmid_abstract_review";
var R={}; try{R=JSON.parse(localStorage.getItem(KEY)||"{}")}catch(e){R={}}
/* migrate ratings saved under the earlier per-folder key (same browser origin only) */
(function(){try{if(Object.keys(R).length)return;var best=null,bn=0;for(var i=0;i<localStorage.length;i++){var k=localStorage.key(i);
  if(k!==KEY&&k.indexOf("escmid_abstract_review_")===0){var v=JSON.parse(localStorage.getItem(k)||"{}"),n=Object.keys(v).length;if(n>bn){best=v;bn=n}}}
  if(best){R=best;localStorage.setItem(KEY,JSON.stringify(R))}}catch(e){}})();
var cur=0, sortKey="number", sortDir=1, showAuthors=false, activeCrit=0;

function $(id){return document.getElementById(id)}
function esc(s){return String(s==null?"":s).replace(/[&<>"']/g,function(c){return {"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]})}
function rec(n){if(!R[n])R[n]={crit:{},type:"",recto:"",comment:"",notes:"",coi:false};if(!R[n].crit)R[n].crit={};return R[n]}
function critVal(r,k){var v=r&&r.crit?r.crit[k]:undefined;return (v===null||v===undefined||v==="")?null:+v}
function nCrit(r){return CR.filter(function(c){return critVal(r,c[0])!==null}).length}
/* weighted average, Key4events style: sum(weight x score) over the 5 criteria; null until all are scored */
function wavg(r){if(!r||nCrit(r)<CR.length)return null;var s=0;CR.forEach(function(c){s+=c[2]*critVal(r,c[0])});return Math.round(s*100)/100}
function partialAvg(r){var s=0,w=0;CR.forEach(function(c){var v=critVal(r,c[0]);if(v!==null){s+=c[2]*v;w+=c[2]}});return w?s/w:null}
function fmtAvg(v){return v===null?"":v.toFixed(2)}
function avgColor(v){return v===null?"var(--dim)":v>=THR?"var(--green)":v>=3?"var(--yellow)":"var(--red)"}
function isDone(n){var r=R[n];return !!(r&&(r.coi||(wavg(r)!==null&&r.type)))}
function save(){try{localStorage.setItem(KEY,JSON.stringify(R));$("savest").textContent="saved "+new Date().toLocaleTimeString()}catch(e){$("savest").textContent="⚠ not saved (open via http://, not file://)"}updateHeader()}
function tagColor(t){for(var p in TP){if(t.indexOf(p)===0)return TP[p]}return "#617d9b"}
function tagPill(t){var c=tagColor(t),lab=t.indexOf("_")>0?t.replace(/^[a-z_]+?_(?=[A-Z0-9])/,""):t;return '<span class="tp" style="color:'+c+';border-color:'+c+'55" title="'+esc(t)+'">'+esc(lab)+'</span>'}
function scoreLabel(v){for(var i=0;i<SC.length;i++)if(SC[i][0]===v)return SC[i][1];return ""}
function nFlags(a){return a.checks.flags.filter(function(f){return f.level!=="info"}).length}
function pctColor(x){return x>=.5?"var(--red)":x>=.3?"var(--yellow)":"var(--green)"}

/* ── tabs ── */
document.querySelectorAll(".tab").forEach(function(b){b.onclick=function(){showTab(b.dataset.tab)}});
function showTab(t){document.querySelectorAll(".tab").forEach(function(b){b.classList.toggle("active",b.dataset.tab===t)});
  ["list","review","summary","k4","guide"].forEach(function(p){$("pane-"+p).classList.toggle("active",p===t)});
  if(t==="list")renderList(); if(t==="review")renderReview(); if(t==="summary")renderSummary(); if(t==="k4")renderK4();}

/* ── list ── */
(function initFilters(){var th={},ty={};A.forEach(function(a){th[a.theme]=1;ty[a.type_requested]=1});
  Object.keys(th).sort().forEach(function(t){if(t)$("fth").insertAdjacentHTML("beforeend",'<option>'+esc(t)+'</option>')});
  Object.keys(ty).sort().forEach(function(t){if(t)$("fty").insertAdjacentHTML("beforeend",'<option>'+esc(t)+'</option>')});
  ["fs","fth","fty","fst"].forEach(function(id){$(id).oninput=renderList});
  document.querySelectorAll("th[data-s]").forEach(function(th){th.onclick=function(){var k=th.dataset.s;sortDir=(sortKey===k)?-sortDir:1;sortKey=k;renderList()}});
  A.forEach(function(a,i){$("rjump").insertAdjacentHTML("beforeend",'<option value="'+i+'">'+esc(a.number+" — "+a.title.slice(0,60))+'</option>')});
  $("rjump").onchange=function(){cur=+this.value;renderReview()};
})();
function filtered(){var q=$("fs").value.toLowerCase(),th=$("fth").value,ty=$("fty").value,st=$("fst").value;
  return A.map(function(a,i){return i}).filter(function(i){var a=A[i];
    if(th&&a.theme!==th)return false; if(ty&&a.type_requested!==ty)return false;
    if(st==="done"&&!isDone(a.number))return false; if(st==="todo"&&isDone(a.number))return false;
    if(q){var hay=(a.number+" "+a.title+" "+a.body+" "+a.tags.join(" ")).toLowerCase(); if(hay.indexOf(q)<0)return false}
    return true});}
function sortVal(a){var r=R[a.number]||{};switch(sortKey){case "title":return a.title.toLowerCase();case "type":return a.type_requested;
  case "novelty":return a.score_novelty==null?-1:a.score_novelty;case "flags":return nFlags(a);
  case "score":var w=wavg(r);return w===null?-1:w;case "sugg":return r.type||"";default:return a.number}}
function renderList(){var ix=filtered().sort(function(x,y){var a=sortVal(A[x]),b=sortVal(A[y]);return (a<b?-1:a>b?1:0)*sortDir});
  $("fct").textContent=ix.length+" / "+A.length;
  $("tb").innerHTML=ix.map(function(i){var a=A[i],r=R[a.number]||{},nf=nFlags(a);
    return '<tr class="cr" data-i="'+i+'"><td style="font-family:monospace">'+esc(a.number)+(isDone(a.number)?' <span style="color:var(--green)">✓</span>':'')+'</td>'+
      '<td style="color:#e8f4ff">'+esc(a.title)+'</td><td>'+esc(a.type_requested)+'</td><td>'+esc(a.checks.designs.join(", "))+'</td>'+
      '<td>'+a.tags.slice(0,4).map(tagPill).join("")+'</td>'+
      '<td style="font-family:monospace">'+(a.score_novelty==null?"–":a.score_novelty.toFixed(2))+'</td>'+
      '<td>'+(nf?'<span class="fl-warn">⚠ '+nf+'</span>':'')+'</td>'+
      '<td style="font-family:monospace;color:'+avgColor(wavg(r))+'">'+(r.coi?'COI':(wavg(R[a.number])===null?(nCrit(r)?'<span style="color:var(--dim)">'+nCrit(r)+'/'+CR.length+'</span>':""):fmtAvg(wavg(r))))+'</td><td>'+esc(r.type||"")+typeWarn(r)+'</td></tr>'}).join("");
  document.querySelectorAll("#tb tr").forEach(function(tr){tr.onclick=function(){cur=+tr.dataset.i;showTab("review")}});}

/* ── review ── */
function section(h,body){return '<div class="sech">'+esc(h)+'</div>'+body}
function renderReview(keep){var sl=$("rleft").scrollTop,sr=$("rright").scrollTop;var a=A[cur],r=rec(a.number);$("rjump").value=cur;$("rpos").textContent=(cur+1)+" / "+A.length;
  var L='<div class="meta"><b style="font-family:monospace;color:var(--acc)">'+esc(a.number)+'</b> · '+esc(a.category)+' · '+esc(a.theme)+'</div>'+
    '<div class="atitle">'+esc(a.title)+'</div>'+
    '<div class="meta">Requested: <b>'+esc(a.type_requested)+'</b>'+(a.subcategories.length?' · Sub-category: <b>'+esc(a.subcategories.join("; "))+'</b>':'')+
      ' · '+a.checks.word_count+' words'+(a.char_count?' ('+a.char_count+' chars)':'')+' · '+a.checks.n_figures+' figure(s)'+(a.submitted?' · submitted '+esc(a.submitted):'')+'</div>'+
    '<div>'+a.tags.map(tagPill).join("")+(a.checks.designs.length?' <span class="badge" style="background:var(--surf2);border:1px solid var(--bdr)">'+esc(a.checks.designs.join(" · "))+'</span>':'')+'</div>';
  if(a.checks.flags.length){L+='<div class="flags">'+a.checks.flags.map(function(f){return '<div class="fl-'+f.level+'">'+(f.level==="bad"?"✖ ":f.level==="warn"?"⚠ ":"· ")+esc(f.text)+'</div>'}).join("")+'</div>'}
  a.sections.forEach(function(s){L+=section(s.heading,'<div class="sect">'+esc(s.text)+'</div>')});
  if(a.figures.length){L+=section("Figures / tables",'<div class="figs">'+a.figures.map(function(f){var src=f.file?BASE+encodeURIComponent(a.folder)+"/"+f.file.split("/").map(encodeURIComponent).join("/"):"";
    return '<div class="fig">'+(src?'<a href="'+esc(src)+'" target="_blank"><img src="'+esc(src)+'" alt="'+esc(f.label)+'" onerror="this.parentNode.outerHTML=\'<div class=cap>Image not loaded: serve the abstracts folder over http (see Guide)</div>\'"></a>':'')+
      '<div class="cap"><b>'+esc(f.label)+'</b> '+esc(f.legend)+'</div></div>'}).join("")+'</div>')}
  if(a.items.length){L+=section("Declarations",'<div class="kv">'+a.items.map(function(it){return '<div class="k">'+esc(it.label)+'</div><div>'+esc(it.value||"—")+'</div>'}).join("")+'</div>')}
  L+=section("Authors ("+a.n_authors+(a.countries.length?"; "+esc(a.countries.join(", ")):"")+")",
    '<button class="btn" id="btoggleauth">'+(showAuthors?"Hide":"Show")+' author list</button>'+
    (showAuthors?'<div style="margin-top:6px">'+a.authors.map(function(x){return '<div style="font-size:12px">'+esc(x.first+" "+x.last)+(x.presenting?' <span class="badge" style="color:var(--acc)">presenting</span>':'')+' <span style="color:var(--dim)">— '+esc([x.affiliation,x.city,x.country].filter(Boolean).join(", "))+'</span></div>'}).join("")+'</div>':''));
  if(a.similar_batch.length){L+=section("Most similar abstracts in your batch",a.similar_batch.map(function(s){var j=A.findIndex(function(b){return b.number===s.number});
    return '<div class="simrow"><span class="pct" style="color:'+pctColor(s.similarity)+'">'+Math.round(s.similarity*100)+'%</span><a href="#" data-j="'+j+'" class="jb" style="color:var(--acc)">'+esc(s.number)+'</a> '+esc(s.title)+(s.shared_authors.length?' <span class="fl-warn">shared authors: '+esc(s.shared_authors.join(", "))+'</span>':'')+'</div>'}).join(""))}
  if(a.similar_past.length){L+=section("Closest past ESCMID sessions / talks (novelty "+(a.score_novelty==null?"–":a.score_novelty.toFixed(2))+(a.score_trend==null?"":", topic trend "+(a.score_trend>0?"+":"")+a.score_trend.toFixed(2))+")",
    a.similar_past.map(function(s){return '<div class="simrow"><span class="pct" style="color:'+pctColor(s.similarity)+'">'+Math.round(s.similarity*100)+'%</span><span style="font-family:monospace;color:var(--acc)">'+esc(s.year+" "+s.code)+'</span> '+esc(s.title)+(s.kind==="talk"?' <span style="color:var(--dim)">(talk in: '+esc(s.session)+')</span>':'')+'</div>'}).join(""))}
  $("rleft").innerHTML=L;$("rleft").scrollTop=keep?sl:0;
  var bt=$("btoggleauth"); if(bt)bt.onclick=function(){showAuthors=!showAuthors;renderReview(true)};
  document.querySelectorAll(".jb").forEach(function(x){x.onclick=function(e){e.preventDefault();cur=+x.dataset.j;renderReview()}});

  /* right panel */
  var Rh='<div class="avgbox" id="avgbox"></div>'+
    '<div class="lbl">Research abstract scoring (0 = min, 6 = max) — keys 0–6 fill the highlighted row</div>'+
    CR.map(function(c,ci){var v=critVal(r,c[0]);return '<div class="crow'+(ci===activeCrit?" act":"")+'" data-ci="'+ci+'"><div class="cname" data-tip="'+esc(c[3])+'">'+(ci+1)+'. '+esc(c[1])+' <span class="cw">'+Math.round(c[2]*100)+'%</span></div>'+
      '<div class="cbtns">'+[0,1,2,3,4,5,6].map(function(n){return '<div class="rb'+(v===n?" sel":"")+'" data-c="'+c[0]+'" data-ci="'+ci+'" data-n="'+n+'">'+n+'</div>'}).join("")+'</div></div>'}).join("")+
    '<div class="lbl">Suggested type — keys O / P / R</div><div class="tgrid">'+TY.map(function(t,i){return '<button class="tbtn t'+i+(r.type===t?" sel":"")+'" data-t="'+esc(t)+'">'+esc(t)+'</button>'}).join("")+'</div>'+
    '<div class="hint" id="typehint"></div>'+
    '<div class="lbl">Recommended to</div><div class="tgrid">'+recOptions().map(function(o,i){return '<button class="tbtn rbt'+(i===0?" t0":" t2")+(r.recto===o?" sel":"")+'" data-rt="'+esc(o)+'">'+esc(o)+'</button>'}).join("")+'</div>'+
    '<div class="lbl">Comments (to paste into Key4events, max 2000)</div><textarea class="ta" id="tcom" maxlength="2000" placeholder="Strengths, weaknesses, reason for score / type…">'+esc(r.comment)+'</textarea><div class="cc" id="ccom"></div>'+
    '<button class="btn" id="bcopy" style="margin-top:4px">Copy comment</button>'+
    '<div class="lbl">Private notes (not for submission)</div><textarea class="ta" id="tnot" style="min-height:70px">'+esc(r.notes)+'</textarea>'+
    '<label class="chk"><input type="checkbox" id="ccoi"'+(r.coi?" checked":"")+'> Conflict of interest (declare it in Key4events instead of scoring)</label>'+
    (r.score!=null&&nCrit(r)===0?'<div class="hint" style="margin-top:8px">Earlier single overall score: '+r.score+' ('+esc(scoreLabel(r.score))+'). Please re-score using the 5 criteria.</div>':'');
  $("rright").innerHTML=Rh;$("rright").scrollTop=keep?sr:0;
  document.querySelectorAll(".rb").forEach(function(b){b.onclick=function(){activeCrit=+b.dataset.ci;setCrit(+b.dataset.n)}});
  document.querySelectorAll(".crow").forEach(function(row){row.onmousedown=function(e){if(!e.target.classList.contains("rb")){activeCrit=+row.dataset.ci;renderReview(true)}}});
  document.querySelectorAll(".tbtn[data-t]").forEach(function(b){b.onclick=function(){setType(b.dataset.t)}});
  document.querySelectorAll("[data-tip]").forEach(function(el){el.onmouseenter=function(e){var t=$("tip");t.textContent=el.dataset.tip;t.style.display="block";t.style.left=(e.clientX+12)+"px";t.style.top=(e.clientY+12)+"px"};el.onmouseleave=function(){$("tip").style.display="none"}});
  $("tcom").oninput=function(){r.comment=this.value;$("ccom").textContent=this.value.length+" / 2000";save()};$("ccom").textContent=r.comment.length+" / 2000";
  $("tnot").oninput=function(){r.notes=this.value;save()};
  document.querySelectorAll(".rbt").forEach(function(b){b.onclick=function(){r.recto=(r.recto===b.dataset.rt)?"":b.dataset.rt;save();renderReview(true)}});
  $("ccoi").onchange=function(){r.coi=this.checked;save()};
  $("bcopy").onclick=function(){navigator.clipboard&&navigator.clipboard.writeText(r.comment).then(function(){$("savest").textContent="comment copied"})};
  renderAvg(r);
  updateHeader();}
function recOptions(){return (D.recommended_to&&D.recommended_to.length)?D.recommended_to:["Accept","Reject"]}
function typeWarn(r){var w=wavg(r);if(!r||!r.type||w===null)return "";
  if(r.type===TY[0]&&w<THR)return ' <span class="fl-warn" title="Below the oral threshold ('+THR+')">⚠</span>';return ""}
function renderAvg(r){var w=wavg(r),p=partialAvg(r),n=nCrit(r),box=$("avgbox"),h=$("typehint");
  var big=w!==null?w.toFixed(2):(p!==null?"~"+p.toFixed(2):"–");
  var msg=w===null?(n?n+" / "+CR.length+" criteria scored"+(p!==null?" (provisional average of scored criteria)":""):"Score all 5 criteria"):
    (w>=THR?"At or above the oral threshold ("+THR+"): can be considered for an oral presentation":"Below the oral threshold ("+THR+"): poster (or reject) rather than oral");
  box.innerHTML='<div><div class="avl">Weighted average</div><div class="avn" style="color:'+avgColor(w)+'">'+big+'</div></div><div class="avm" style="color:'+(w===null?"var(--dim)":avgColor(w))+'">'+esc(msg)+'</div>';
  h.innerHTML=(w!==null&&r.type===TY[0]&&w<THR)?'<span class="fl-warn">⚠ Oral suggested but average '+w.toFixed(2)+' is below '+THR+'</span>':
    (w!==null&&!r.type?'Suggestion from average: <b>'+(w>=THR?esc(TY[0]):esc(TY[1]))+'</b>':'');}
function setCrit(v){var r=rec(A[cur].number),k=CR[activeCrit][0];r.crit[k]=(critVal(r,k)===v)?null:v;
  if(critVal(r,k)!==null){for(var t=1;t<=CR.length;t++){var j=(activeCrit+t)%CR.length;if(critVal(r,CR[j][0])===null){activeCrit=j;break}}}
  save();renderReview(true)}
function setType(t){var r=rec(A[cur].number);r.type=(r.type===t)?"":t;save();renderReview(true)}
function firstUnscored(){var r=rec(A[cur].number);for(var j=0;j<CR.length;j++)if(critVal(r,CR[j][0])===null)return j;return 0}
function go(d){cur=(cur+d+A.length)%A.length;activeCrit=firstUnscored();renderReview()}
$("bprev").onclick=function(){go(-1)};$("bnext").onclick=function(){go(1)};
$("bnexttodo").onclick=function(){for(var k=1;k<=A.length;k++){var j=(cur+k)%A.length;if(!isDone(A[j].number)){cur=j;renderReview();return}}$("savest").textContent="all reviewed 🎉"};
document.addEventListener("keydown",function(e){if(!$("pane-review").classList.contains("active"))return;var tg=(e.target.tagName||"").toLowerCase();if(tg==="textarea"||tg==="input"||tg==="select")return;
  if(e.key==="ArrowLeft")go(-1);else if(e.key==="ArrowRight")go(1);else if(/^[0-6]$/.test(e.key))setCrit(+e.key);else if(e.key==="ArrowDown"){activeCrit=(activeCrit+1)%CR.length;renderReview(true);e.preventDefault()}else if(e.key==="ArrowUp"){activeCrit=(activeCrit+CR.length-1)%CR.length;renderReview(true);e.preventDefault()}
  else if(e.key==="o"||e.key==="O")setType(TY[0]);else if(e.key==="p"||e.key==="P")setType(TY[1]);else if(e.key==="r"||e.key==="R")setType(TY[2]);});
function updateHeader(){var n=0,s=0,k=0;A.forEach(function(a){if(isDone(a.number))n++;var r=R[a.number],w=wavg(r);if(w!==null&&!r.coi){s+=w;k++}});
  $("hrev").textContent=n;$("havg").textContent=k?(s/k).toFixed(2):"–";$("rprog").textContent=n+" / "+A.length+" reviewed";}

/* ── summary ── */
function renderSummary(){var bins=[0,0,0,0,0,0],lab=["0–1","1–2","2–3","3–3.5","3.5–5","5–6"],tc={},xt={},above=0,scored=0;
  A.forEach(function(a){var r=R[a.number];if(!r||r.coi)return;var w=wavg(r);
    if(w!==null){scored++;if(w>=THR)above++;bins[w<1?0:w<2?1:w<3?2:w<THR?3:w<5?4:5]++}
    if(r.type){tc[r.type]=(tc[r.type]||0)+1;var k=(a.type_requested||"?")+" → "+r.type;xt[k]=(xt[k]||0)+1}});
  var mx=Math.max.apply(null,bins.concat([1]));
  $("shist").innerHTML=bins.map(function(c,i){return '<div class="hbar"><div class="n">'+c+'</div><div class="b" style="height:'+(c/mx*120)+'px;background:'+(i>=4?"var(--green)":i===3?"var(--yellow)":"var(--acc)")+'"></div><div class="x">'+lab[i]+'</div></div>'}).join("");
  $("sthr").innerHTML='<b style="color:var(--green)">'+above+'</b> of '+scored+' scored abstracts reach the oral threshold (≥ '+THR+')';
  $("stype").innerHTML=TY.map(function(t){return '<div>'+esc(t)+': <b>'+(tc[t]||0)+'</b></div>'}).join("");
  $("sxt").innerHTML=Object.keys(xt).sort().map(function(k){return '<div style="font-size:12px">'+esc(k)+': <b>'+xt[k]+'</b></div>'}).join("")||'<div class="hint">No ratings yet.</div>';
  var ix=A.map(function(a,i){return i}).sort(function(x,y){var a=wavg(R[A[x].number]),b=wavg(R[A[y].number]);return ((b===null?-1:b)-(a===null?-1:a))||(A[x].number<A[y].number?-1:1)});
  var thrDrawn=false;
  $("srank").innerHTML=ix.map(function(i,k){var a=A[i],r=R[a.number]||{},w=wavg(r),line="";
    if(!thrDrawn&&(w===null||w<THR)){thrDrawn=true;line='<tr><td colspan="'+(5+CR.length)+'" style="background:rgba(251,191,36,.12);color:var(--yellow);font-size:10px;text-transform:uppercase;letter-spacing:.08em">— oral threshold '+THR+' —</td></tr>'}
    return line+'<tr class="cr" data-i="'+i+'"><td>'+(k+1)+'</td><td style="font-family:monospace">'+esc(a.number)+'</td><td>'+esc(a.title)+'</td><td>'+esc(a.type_requested)+'</td>'+
      CR.map(function(c){var v=critVal(r,c[0]);return '<td style="font-family:monospace;text-align:center">'+(v===null?"":v)+'</td>'}).join("")+
      '<td style="font-family:monospace;color:'+avgColor(w)+'">'+(r.coi?"COI":fmtAvg(w))+'</td><td>'+esc(r.type||"")+typeWarn(r)+'</td><td style="font-size:11px;color:var(--dim)">'+esc((r.comment||"").slice(0,140))+'</td></tr>'}).join("");
  document.querySelectorAll("#srank tr.cr").forEach(function(tr){tr.onclick=function(){cur=+tr.dataset.i;activeCrit=firstUnscored();showTab("review")}});}

/* ── CSV ── */
var COLS=["number","abstract_id","title","type_requested"].concat(CR.map(function(c){return c[0]})).concat(["weighted_avg","meets_oral_threshold","suggested_type","recommended_to","coi","comment","notes"]);
function csvCell(v){v=v==null?"":String(v);return /[",\n\r]/.test(v)?'"'+v.replace(/"/g,'""')+'"':v}
$("bcsv").onclick=function(){var rows=[COLS.join(",")];A.forEach(function(a){var r=R[a.number]||{},w=wavg(r);
  var row=[a.number,a.abstract_id,a.title,a.type_requested].concat(CR.map(function(c){var v=critVal(r,c[0]);return v===null?"":v})).concat([fmtAvg(w),w===null?"":(w>=THR?"yes":"no"),r.type||"",r.recto||"",r.coi?"yes":"",r.comment||"",r.notes||""]);
  rows.push(row.map(csvCell).join(","))});
  var blob=new Blob(["﻿"+rows.join("\r\n")],{type:"text/csv"}),u=URL.createObjectURL(blob),l=document.createElement("a");l.href=u;l.download="abstract_review_"+new Date().toISOString().slice(0,10)+".csv";l.click();URL.revokeObjectURL(u)};
function parseCSV(t){var rows=[],row=[],f="",q=false;for(var i=0;i<t.length;i++){var c=t[i];if(q){if(c==='"'){if(t[i+1]==='"'){f+='"';i++}else q=false}else f+=c}else if(c==='"')q=true;else if(c===","){row.push(f);f=""}else if(c==="\n"||c==="\r"){if(c==="\r"&&t[i+1]==="\n")i++;row.push(f);rows.push(row);row=[];f=""}else f+=c}if(f||row.length){row.push(f);rows.push(row)}return rows}
$("bimp").onclick=function(){$("fimp").click()};
$("fimp").onchange=function(){var fl=this.files[0];if(!fl)return;var rd=new FileReader();rd.onload=function(){var rows=parseCSV(String(rd.result).replace(/^﻿/,"")),h=rows.shift()||[],ix={};h.forEach(function(c,i){ix[c.trim()]=i});var n=0;
  function g(rw,k){return ix[k]===undefined?undefined:rw[ix[k]]}
  rows.forEach(function(rw){var num=g(rw,"number");if(!num)return;var r=rec(num);
    CR.forEach(function(c){var v=g(rw,c[0]);if(v!==undefined)r.crit[c[0]]=(v===""?null:+v)});
    if(g(rw,"score")!==undefined&&g(rw,"score")!=="")r.score=+g(rw,"score");
    r.type=g(rw,"suggested_type")||"";r.recto=g(rw,"recommended_to")||"";r.coi=(g(rw,"coi")||"").toLowerCase()==="yes";r.comment=g(rw,"comment")||"";r.notes=g(rw,"notes")||"";n++});
  save();renderReview();$("savest").textContent="imported "+n+" rows"};rd.readAsText(fl)};

/* ── guide ── */
$("guide").innerHTML='<div class="lbl">How to use</div><div style="font-size:12.5px;line-height:1.8">'+
 '1. Open each abstract in the <b>Review form</b>. Score the five Key4events criteria from 0 to 6. Number keys fill the highlighted row and then move to the next one (↑ ↓ change rows). O / P / R picks the suggested type, and ← → moves between abstracts.<br>'+
 '2. The weighted average is calculated as in Key4events. An abstract needs an average of at least <b>'+THR+'</b> to be considered for an oral presentation. If you suggest Oral below that, you get a warning.<br>'+
 '3. Ratings save automatically in this browser (localStorage). Use <b>Download CSV</b> regularly as a backup, and <b>Import CSV</b> to restore them.<br>'+
 '4. To send your reviews, use the <b>Key4events</b> tab: paste your cookie, run the read-only check, then save the selected reviews as drafts. Finalising (<i>Permanently save selected reviews</i>) is always done by you on the site.<br>'+
 '5. Open the copilot with <code>python copilot_server.py</code> (or <code>python run.py --serve</code>), always at <code>http://localhost:8080</code>. Ratings are stored per address, so use Download CSV / Import CSV if you ever change it.</div>'+
 '<div class="lbl">Research abstract scoring (0 = min, 6 = max)</div>'+CR.map(function(c,i){return '<div style="margin-bottom:4px"><b style="color:var(--acc);font-family:monospace">'+(i+1)+'</b> <b>'+esc(c[1])+'</b> <span class="cw">'+Math.round(c[2]*100)+'%</span> — <span style="color:var(--dim)">'+esc(c[3])+'</span></div>'}).join("")+
 '<div class="hint">Weighted average = Σ weight × score. The oral threshold is '+THR+'.</div>'+
 '<div class="lbl">About the automatic signals</div><div style="font-size:12px;color:var(--dim)">Tags, design, flags and similarity come from local keyword and text-overlap rules. Nothing is sent to an AI service. They are prompts to check something, not judgements. <b>Novelty</b> = 1 − TF-IDF similarity to the closest past ESCMID session or talk title. <b>Batch similarity</b> compares your assigned abstracts with each other to catch duplicate or salami submissions.</div>';


/* ── Key4events: page → local copilot server → Key4events (cookie never in the browser's storage) ── */
var K4T=(document.querySelector('meta[name="copilot-token"]')||{}).content||"",K4R={},K4C={},K4SEL={},K4BUSY=false,K4OK=false;
function k4api(path,body){var o={method:body?"POST":"GET",headers:{"X-Copilot-Token":K4T}};
  if(body){o.headers["Content-Type"]="application/json";o.body=JSON.stringify(body)}
  return fetch(path,o).then(function(r){return r.json().catch(function(){return {}}).then(function(j){if(!r.ok&&!j.error)j.error="HTTP "+r.status;return j})})
    .catch(function(e){return {error:"copilot server not reachable ("+e.message+")"}})}
function k4row(a){var r=R[a.number]||{},o={number:a.number,abstract_id:a.abstract_id,title:a.title,suggested_type:r.type||"",
  recommended_to:r.recto||"",coi:r.coi?"yes":"",comment:r.comment||""};CR.forEach(function(c){var v=critVal(r,c[0]);o[c[0]]=v===null?"":String(v)});return o}
function k4fp(a){return JSON.stringify(k4row(a))}
function k4ready(a){var x=K4R[a.number];return !!(x&&x.checked&&!x.skip&&!x.error&&!x.mismatch&&x.fp===k4fp(a))}
function k4coiCell(a){var r=R[a.number]||{},c=K4C[a.number]||{};
  if(c.coi==="sent")return '<span style="color:var(--green)">✓ COI declared on Key4events '+esc(c.at||"")+'</span>'+
    (c.site_status?'<br><span class="fl-info">site status: '+esc(c.site_status)+'</span>':'');
  return '<div style="display:flex;gap:6px;align-items:center;flex-wrap:wrap">'+
    '<input class="sb k4coir" data-n="'+esc(a.number)+'" maxlength="500" placeholder="COI reason (required, sent to Key4events)" value="'+esc(r.coi_reason||"")+'" style="min-width:220px;border-radius:5px">'+
    '<button class="btn y k4coib" data-n="'+esc(a.number)+'"'+(K4OK&&!K4BUSY?'':' disabled')+'>Declare COI…</button></div>'+
    (c.busy?'<span class="fl-info">sending…</span>':'')+(c.error?'<span class="fl-bad">✗ '+esc(c.error)+'</span>':'')}
function k4status(a){if((R[a.number]||{}).coi)return k4coiCell(a);var x=K4R[a.number];if(!x)return '<span class="fl-info">not checked</span>';
  if(x.busy)return '<span class="fl-info">'+x.busy+'…</span>';
  if(x.skip)return '<span class="fl-info">skip: '+esc(x.skip)+'</span>';
  var s="";
  if(x.status==="verified")s='<span style="color:var(--green)">✓ draft saved and verified '+esc(x.at||"")+'</span>';
  else if(x.status==="unverified")s='<span class="fl-warn">✓ draft saved; could not read it back, check on the site</span>';
  else if(x.status==="different")s='<span class="fl-bad">⚠ saved, but the site shows different scores: check on the site</span>';
  if(x.error)return s+(s?'<br>':'')+'<span class="fl-bad">✗ '+esc(x.error)+'</span>';
  if(x.checked&&x.fp!==k4fp(a))return s+(s?'<br>':'')+'<span class="fl-warn">changed since the check: check again</span>';
  if(x.mismatch)return '<span class="fl-bad">⚠ site average differs: mapping problem, not saved</span>';
  if(s)return s;
  return x.same?'<span class="fl-info">already on the site (same scores)</span>':
    '<button class="btn g k4one" data-n="'+esc(a.number)+'" title="Save this review as a draft on Key4events">ready to save ▸ Save draft</button>'}
function k4new(a){var x=K4R[a.number];return k4ready(a)&&!x.same&&!x.status}
function renderK4(){if(!K4T){$("k4off").classList.remove("hide");$("k4on").classList.add("hide");return}
  $("k4tb").innerHTML=A.map(function(a,i){var r=R[a.number]||{},x=K4R[a.number]||{},w=wavg(r),ok=k4ready(a);if(!ok)delete K4SEL[a.number];
    var sa=(x.site_avg===null||x.site_avg===undefined)?"":(+x.site_avg).toFixed(2);
    return '<tr><td><input type="checkbox" class="k4cb" data-n="'+esc(a.number)+'"'+(ok?'':' disabled')+(K4SEL[a.number]?' checked':'')+'></td>'+
      '<td style="font-family:monospace">'+esc(a.number)+'</td><td><a href="#" class="k4open" data-i="'+i+'" title="Open in the review form" style="color:var(--text);text-decoration:none;border-bottom:1px dotted var(--dim)">'+esc(a.title.slice(0,90))+'</a></td>'+
      '<td style="font-family:monospace;color:'+avgColor(w)+'">'+fmtAvg(w)+'</td>'+
      '<td style="font-family:monospace'+(x.mismatch?';color:var(--red)':'')+'">'+sa+'</td>'+
      '<td>'+esc(r.coi?"COI":(r.type||x.type||""))+'</td><td>'+esc(r.recto||"")+'</td><td>'+k4status(a)+'</td></tr>'}).join("");
  document.querySelectorAll(".k4coir").forEach(function(inp){inp.oninput=function(){rec(inp.dataset.n).coi_reason=inp.value;save()}});
  document.querySelectorAll(".k4coib").forEach(function(btn){btn.onclick=function(){if(K4BUSY)return;var n=btn.dataset.n,
      reason=((document.querySelector('.k4coir[data-n="'+n+'"]')||{}).value||"").trim();
    if(!reason){K4C[n]={error:"enter the reason first (it is sent to Key4events with the declaration)"};renderK4();return}
    if(!confirm("Declare a CONFLICT OF INTEREST for "+n+" on Key4events?\n\nReason sent to the site: "+reason+
      "\n\nThe site may take this abstract off your review list, and you may not be able to undo it yourself."))return;
    K4BUSY=true;K4C[n]={busy:1};renderK4();
    k4api("/api/k4/coi",{number:n,reason:reason}).then(function(j){K4BUSY=false;
      K4C[n]=j.error?{error:j.error}:Object.assign(j,{at:new Date().toLocaleTimeString([],{hour:"2-digit",minute:"2-digit"})});
      if(j.auth)k4cookieState({cookie:false});renderK4()})}});
  document.querySelectorAll(".k4open").forEach(function(l){l.onclick=function(e){e.preventDefault();cur=+l.dataset.i;activeCrit=firstUnscored();showTab("review")}});
  document.querySelectorAll(".k4one").forEach(function(btn){btn.onclick=function(){if(K4BUSY)return;
    var a=A.filter(function(z){return z.number===btn.dataset.n})[0];if(!a||!k4ready(a))return;
    if(!confirm("Save "+a.number+" as a DRAFT on Key4events?\n\nSame as pressing Save on its grid. Validation stays with you."))return;
    k4run([a],"save","saving",0)}});
  document.querySelectorAll(".k4cb").forEach(function(c){c.onchange=function(){if(c.checked)K4SEL[c.dataset.n]=1;else delete K4SEL[c.dataset.n];k4buttons()}});
  k4buttons()}
function k4buttons(){var n=Object.keys(K4SEL).length;$("k4save").disabled=K4BUSY||!K4OK||!n;$("k4chk").disabled=K4BUSY||!K4OK;
  $("k4save").textContent="Save selected as drafts"+(n?" ("+n+")":"");$("k4set").disabled=K4BUSY;$("k4clr").disabled=K4BUSY}
function k4cookieState(j){K4OK=!!(j&&j.cookie);$("k4st").innerHTML=j&&j.error?'<span class="fl-bad">'+esc(j.error)+'</span>':
  K4OK?'<span style="color:var(--green)">● cookie set'+(j.since?' at '+esc(j.since):'')+' (server memory only)</span>':'<span class="fl-info">no cookie set</span>';k4buttons();renderK4()}
$("k4set").onclick=function(){var c=$("k4c").value.trim();if(!c)return;k4api("/api/k4/cookie",{cookie:c}).then(function(j){$("k4c").value="";k4cookieState(j)})};
$("k4clr").onclick=function(){k4api("/api/k4/cookie",{cookie:""}).then(k4cookieState)};
$("k4all").onchange=function(){var on=$("k4all").checked;A.forEach(function(a){if(on&&k4new(a))K4SEL[a.number]=1;else delete K4SEL[a.number]});renderK4()};
function k4run(list,op,label,gap){K4BUSY=true;k4buttons();var i=0,stop=false;
  function next(){if(stop||i>=list.length){K4BUSY=false;$("k4prog").textContent=stop?"stopped: cookie expired, paste a fresh one":label+" done ("+list.length+")";
      if(op==="save")$("k4prog").textContent+=". Now finalise them on Key4events yourself.";renderK4();return}
    var a=list[i++],fp=k4fp(a),prev=K4R[a.number]||{};K4R[a.number]=Object.assign({},prev,{busy:label});$("k4prog").textContent=label+" "+i+" / "+list.length;renderK4();
    k4api("/api/k4/"+op,{row:k4row(a)}).then(function(j){var x={checked:!j.error||j.site_avg!==undefined,fp:fp};
      if(op==="check")x=Object.assign(x,j);else x=Object.assign({},prev,j,{checked:true,fp:fp,at:j.status?new Date().toLocaleTimeString([],{hour:"2-digit",minute:"2-digit"}):prev.at});
      if(op==="check"&&prev.status&&prev.fp===fp){x.status=prev.status;x.at=prev.at}
      delete x.busy;K4R[a.number]=x;if(j.auth){stop=true;k4cookieState({cookie:false})}
      if(op==="save")delete K4SEL[a.number];setTimeout(next,gap)})}
  next()}
$("k4chk").onclick=function(){k4run(A.filter(function(a){var r=R[a.number];return r&&(nCrit(r)>0||r.coi)}),"check","checking",150)};
$("k4save").onclick=function(){var list=A.filter(function(a){return K4SEL[a.number]&&k4ready(a)});if(!list.length)return;
  if(!confirm("Save "+list.length+" review(s) as DRAFTS on Key4events?\n\n"+list.map(function(a){return a.number}).join(", ")+
    "\n\nThis is the same as pressing Save on each grid. Validation stays with you."))return;
  k4run(list,"save","saving",800)};
if(K4T)k4api("/api/k4/status").then(k4cookieState);
activeCrit=firstUnscored();renderList();updateHeader();if(!Object.keys(R).length){$("savest").textContent="No ratings saved in this browser yet. Use Import CSV to restore a backup."}
</script>
</body>
</html>
"""
