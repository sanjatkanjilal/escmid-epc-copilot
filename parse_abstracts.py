#!/usr/bin/env python3
"""
parse_abstracts.py — parse downloaded ESCMID / Key4events abstract pages
========================================================================
Reads the per-abstract folders produced by fetch_abstracts.py:

    <abstracts_dir>/
        index.csv, index.json
        00250/
            metadata.json      list-page metadata (title, theme, type requested, ...)
            abstract.html      AbstractViewReviewer.aspx page (images re-pointed to ./images)
            abstract.txt       plain-text fallback
            images/            figures

and returns one dict per abstract:

    number, abstract_id, title, category, theme, subcategories[], type_requested,
    type_suggested, submitted, sections[{heading, text}], body (joined sections),
    authors[{last, first, affiliation, department, city, country, presenting, principal}],
    countries[], n_authors, figures[{label, legend, file}], items[{label, value}],
    char_count, folder

Everything stays local; nothing is sent anywhere.

Usage (debug):
    python parse_abstracts.py /path/to/abstracts            # summary table
    python parse_abstracts.py /path/to/abstracts --json out.json
"""

import argparse, json, re, sys
from pathlib import Path

from bs4 import BeautifulSoup

P = "ctl00_Main_WbUsrCntrlAbstract_"      # Key4events control-id prefix


def _clean(s: str) -> str:
    return re.sub(r"\s+", " ", (s or "").replace("\xa0", " ")).strip()


def _by_id(soup, suffix):
    """Find element whose id ends with the given suffix (robust to prefix changes)."""
    el = soup.find(id=P + suffix)
    if el is None:
        el = soup.find(id=re.compile(re.escape(suffix) + r"$"))
    return el


def _selected(select) -> str:
    if select is None:
        return ""
    opt = select.find("option", selected=True)
    if opt is None:
        return ""
    txt = _clean(opt.get_text())
    return "" if txt.lower() in ("please select", "select", "-", "") or opt.get("value", "x") == "" else txt


def _block_text(el) -> str:
    """Text of an HTML block, keeping paragraph / line breaks."""
    for br in el.find_all("br"):
        br.replace_with("\n")
    for blk in el.find_all(["p", "div", "li", "tr"]):
        blk.insert_before("\n")
        blk.insert_after("\n")
    for li in el.find_all("li"):
        li.insert(0, "• ")
    txt = el.get_text()
    txt = txt.replace("\xa0", " ")
    txt = re.sub(r"[ \t]+", " ", txt)
    txt = re.sub(r" *\n *", "\n", txt)
    return re.sub(r"\n{2,}", "\n", txt).strip()


# ── Field extractors ──────────────────────────────────────────────────────────

def _sections(soup) -> list:
    out = []
    for pnl in soup.find_all("div", class_="PnlArea"):
        head = pnl.find(class_="AbstractTitleArea")
        heading = _clean(head.get_text()) if head else ""
        if head:
            head.extract()
        for junk in pnl.find_all(class_="scrollup"):
            junk.extract()
        text = _block_text(pnl)
        if heading or text:
            out.append({"heading": heading or f"Section {len(out)+1}", "text": text})
    return out


def _extra_affiliations(div) -> list:
    """Additional affiliations of one author. The container also holds an 'add
    affiliation' form with a full country <select>, so read values, not raw text."""
    if div is None:
        return []
    import copy
    d = copy.copy(div)
    out = [_clean(i.get("value", "")) for i in d.find_all("input")
           if i.get("type", "text") in ("text", "hidden") and "affil" in " ".join(
               i.get("class", []) + [i.get("id", ""), i.get("name", "")]).lower()]
    for sel in d.find_all("select"):
        sel.decompose()
    for el in d.find_all(["input", "script", "style", "button", "textarea"]):
        el.decompose()
    for el in d.find_all(style=re.compile(r"display\s*:\s*none", re.I)):
        el.decompose()
    for chunk in d.find_all(["div", "span", "li", "p"]):
        if chunk.find(["div", "span", "li", "p"]):
            continue
        t = _clean(chunk.get_text())
        if t and len(t) < 300 and not re.match(r"^-+\s*country\s*-+", t, re.I):
            out.append(t)
    return [x for x in dict.fromkeys(out) if x]


def _authors(soup) -> list:
    grid = _by_id(soup, "CtrCoAuteur_GrdVwCoAuteur")
    if grid is None:
        return []
    authors = []
    for tr in grid.find_all("tr"):
        if tr.find("th"):
            continue

        def val(cls):
            el = tr.find("input", class_=cls)
            return _clean(el.get("value", "")) if el else ""

        def chk(cls):
            span = tr.find(class_=cls)
            box = span.find("input") if span else None
            return bool(box is not None and box.has_attr("checked"))

        country_sel = tr.find("select", class_="DrpDwnLstCoAuthorCountry")
        a = {
            "last":        val("TxtBxCoAuthorLastname"),
            "first":       val("TxtBxCoAuthorFirstname"),
            "affiliation": val("TxtBxCoAuthorAffiliation"),
            "department":  val("TxtBxCoAuthorDepartment"),
            "city":        val("TxtBxCoAuthorCity"),
            "country":     _selected(country_sel),
            "presenting":  chk("ChckBxCoAuthorPresenter"),
            "principal":   chk("ChckBxCoAuthorPrincipal"),
        }
        extra = _extra_affiliations(tr.find(class_="AffiliationsAdded"))
        if extra:
            a["affiliation"] = "; ".join(dict.fromkeys(x for x in [a["affiliation"]] + extra if x))
        if a["last"] or a["first"]:
            authors.append(a)
    return authors


def _figures(soup, folder: Path) -> list:
    figs = []
    tbl = _by_id(soup, "TblRadUpload")
    if tbl is None:
        return figs
    for i, td in enumerate(tbl.find_all("td", class_="AbstractFigUpld")):
        lbl = td.find(class_="abstractfiglbl")
        leg = td.find("input", class_="figureLegende")
        link = td.find("a", href=True)
        img = td.find("img", src=True)
        cand = [x for x in [(link or {}).get("href") if link else None,
                            (img or {}).get("src") if img else None] if x]
        file = next((c for c in cand if c.startswith("images/") and (folder / c).exists()), None)
        if not file and not (leg and leg.get("value")):
            continue
        figs.append({"label": _clean(lbl.get_text()) if lbl else f"Figure {i+1}",
                     "legend": _clean(leg.get("value", "")) if leg else "",
                     "file": file})
    # images downloaded but not linked from the figure table
    linked = {f["file"] for f in figs if f["file"]}
    img_dir = folder / "images"
    if img_dir.is_dir():
        for p in sorted(img_dir.iterdir()):
            rel = f"images/{p.name}"
            if rel not in linked and p.suffix.lower() in (".png", ".jpg", ".jpeg", ".gif", ".bmp", ".webp", ".tif", ".tiff"):
                figs.append({"label": f"Image {len(figs)+1}", "legend": "", "file": rel})
    return figs


def _items(soup) -> list:
    """Extra form questions (previous presentation, funding, COI ...)."""
    out = []
    for tr in soup.find_all("tr", id=re.compile(r"rowAbsItem\d+$")):
        cls = " ".join(tr.get("class", []))
        if "AbsItemLABEL" in cls:
            continue
        lbl = tr.find("span", id=re.compile(r"LblITEM_\d+$"))
        label = _clean(lbl.get_text()) if lbl else ""
        if tr.find("textarea"):
            value = _clean(tr.find("textarea").get_text())
        elif tr.find("select"):
            value = _selected(tr.find("select"))
        elif tr.find("input", type="checkbox"):
            value = "Yes" if tr.find("input", type="checkbox").has_attr("checked") else "No"
        elif tr.find("input", type="text"):
            value = _clean(tr.find("input", type="text").get("value", ""))
        else:
            value = ""
        if label or value:
            out.append({"label": label, "value": value})
    return out


# ── Public API ────────────────────────────────────────────────────────────────

def parse_abstract_folder(folder: Path) -> dict:
    folder = Path(folder)
    meta = {}
    if (folder / "metadata.json").exists():
        meta = json.loads((folder / "metadata.json").read_text(encoding="utf-8"))

    html_path = folder / "abstract.html"
    soup = BeautifulSoup(html_path.read_text(encoding="utf-8", errors="replace"), "html.parser") \
        if html_path.exists() else None

    rec = {
        "number":         meta.get("abstract_number") or folder.name,
        "abstract_id":    meta.get("abstract_id", ""),
        "title":          meta.get("title", ""),
        "category":       meta.get("category", ""),
        "theme":          meta.get("theme", ""),
        "type_requested": meta.get("type_requested", ""),
        "type_suggested": meta.get("type_suggested", ""),
        "submitted":      meta.get("submitted", ""),
        "subcategories":  [],
        "sections":       [],
        "authors":        [],
        "figures":        [],
        "items":          [],
        "char_count":     None,
        "folder":         folder.name,
        "parse_warnings": [],
    }

    if soup is not None:
        t = _by_id(soup, "LblTitleTop")
        if t is not None and _clean(t.get_text()):
            rec["title"] = _clean(t.get_text())
        c = _by_id(soup, "lblCatName")
        if c is not None and _clean(c.get_text()):
            rec["category"] = _clean(c.get_text())
        rec["type_requested"] = _selected(_by_id(soup, "DrpDwnLstTypeAbstract")) or rec["type_requested"]
        rec["theme"] = _selected(_by_id(soup, "DrpDwnLstTheme")) or rec["theme"]
        rec["subcategories"] = [s for s in (_selected(x) for x in
                                soup.find_all("select", class_="AbstractKeywordCss")) if s]
        rec["items"] = _items(soup)          # before _sections mutates the tree
        rec["authors"] = _authors(soup)
        rec["figures"] = _figures(soup, folder)
        nb = _by_id(soup, "LblNbItem")
        if nb is not None and re.sub(r"\D", "", nb.get("value", "")):
            rec["char_count"] = int(re.sub(r"\D", "", nb.get("value", "")))
        rec["sections"] = _sections(soup)

    if not rec["sections"]:
        txt = folder / "abstract.txt"
        if txt.exists():
            rec["sections"] = [{"heading": "Full text (unparsed)",
                                "text": txt.read_text(encoding="utf-8", errors="replace")}]
        rec["parse_warnings"].append("no Background/Methods/Results/Conclusions panels found")

    rec["body"] = "\n\n".join(f"{s['heading']}\n{s['text']}" for s in rec["sections"])
    rec["n_authors"] = len(rec["authors"])
    rec["countries"] = sorted({a["country"] for a in rec["authors"] if a["country"]})
    pres = [a for a in rec["authors"] if a["presenting"]]
    rec["presenter"] = (f"{pres[0]['first']} {pres[0]['last']}".strip() if pres else "")
    return rec


def load_abstracts(root: Path) -> list:
    root = Path(root).expanduser()
    folders = sorted(p for p in root.iterdir()
                     if p.is_dir() and not p.name.startswith(("_", ".")) and
                     ((p / "abstract.html").exists() or (p / "metadata.json").exists()))
    return [parse_abstract_folder(p) for p in folders]


def main():
    ap = argparse.ArgumentParser(description="Parse downloaded ESCMID abstracts (local only)")
    ap.add_argument("abstracts_dir")
    ap.add_argument("--json", help="write parsed records to this file")
    args = ap.parse_args()
    recs = load_abstracts(Path(args.abstracts_dir))
    for r in recs:
        secs = ",".join(s["heading"][:4] for s in r["sections"])
        warn = " ⚠ " + "; ".join(r["parse_warnings"]) if r["parse_warnings"] else ""
        print(f"  {r['number']}  secs=[{secs}] words={len(r['body'].split()):>4} "
              f"authors={r['n_authors']:>2} figs={len(r['figures'])} items={len(r['items'])}{warn}")
    print(f"\n  {len(recs)} abstracts parsed")
    if args.json:
        Path(args.json).write_text(json.dumps(recs, indent=2, ensure_ascii=False))
        print(f"  → {args.json}")


if __name__ == "__main__":
    main()
