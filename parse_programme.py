#!/usr/bin/env python3
"""
ESCMID Programme Text Parser
=============================
Parses programme text files produced by copy-pasting from the ESCMID Global
programme PDFs. Handles all years 2021-2026 with their format variations.

Usage:
    python parse_programme.py                        # uses data/programmes/*.txt
    python parse_programme.py --input data/programmes     # explicit input folder
    python parse_programme.py --output data/output   # explicit output folder
    python parse_programme.py --year 2026            # single year

Output:
    data/output/sessions_paste.json    all sessions with talks/chairs
    data/output/ESCMID_Dashboard.html  (if --dashboard flag)

Format variations handled:
  2021  Numeric/S## session codes, ####-# talk codes (ECCMID Online)
  2022  Standard codes, mix of timed and untimed oral abstracts, ID noise lines
  2023  Standard codes, all talks timed
  2024  Standard codes, all talks timed
  2025  Standard codes, EW/ME/LB talks timed, OS/EF abstract talks untimed
  2026  Standard codes, all talks timed
"""

import argparse, json, re, sys
from collections import defaultdict
from pathlib import Path

# ── Constants ─────────────────────────────────────────────────────────────────

YEAR_FILES = {
    "2021": "2021_online.txt",
    "2022": "2022_lisbon.txt",
    "2023": "2023_copenhagen.txt",
    "2024": "2024_barcelona.txt",
    "2025": "2025_vienna.txt",
    "2026": "2026_munich.txt",
}

# ── Regexes ───────────────────────────────────────────────────────────────────

# Standard session header: EW001 08:30 - 10:30 Hall ICM 13a
_SESS = re.compile(
    r'^((?:OS|SY|EW|ME|LB|EF|KN|PM|CS|IS)\d{2,4})\s+'
    r'(\d{1,2}:\d{2})\s*[-\u2013]\s*(\d{1,2}:\d{2})'
    r'(?:\s+(.+))?$'
)

# 2021 session header: 2648 08:30 - 10:00 1. Viral infections
#                   or  S26 08:30 - 09:30 2. Bacterial infection
_SESS_21 = re.compile(
    r'^(\d{3,4}|[A-Z]\d{2,3})\s+'
    r'(\d{1,2}:\d{2})\s*[-\u2013]\s*(\d{1,2}:\d{2})'
    r'(?:\s+(.+))?$'
)

# Talk with time:   W0061 08:30 Pathogenesis of biofilm-associated
_TALK_T = re.compile(r'^([A-Z]{1,2}\d{4})\s+(\d{1,2}:\d{2})\s+(\S.*)')

# Talk without time: O0038 Early identification of an outbreak (2022/2025)
# Must NOT start with a digit (to avoid year numbers) and must have >= 4 chars of title
_TALK_NT = re.compile(r'^([A-Z]{1,2}\d{4})\s+([A-Za-z\(\"].{3,})')

# 2021 talk: 2648-1 08:30 Title  or  2479 08:30 Title
_TALK_21 = re.compile(r'^(\d{3,5}(?:-\d+)?)\s+(\d{1,2}:\d{2})\s+(\S.*)')

# Chairs
_CHAIR = re.compile(r'^Chairs?\s*(.*)', re.I)

# City line: (Amsterdam, Netherlands) — standalone affiliation
_CITY = re.compile(r'^\([A-Za-z\u00C0-\u024F][A-Za-z\u00C0-\u024F\s\-\u2013\.]+,\s*[A-Z][a-z]')

# Co-organised with
_CO_ORG = re.compile(r'^Co-organised', re.I)

# Speaker indicator: has * or initial pattern or opening paren with capital city
_SPEAKER = re.compile(r'\*|[A-Z]\.\s+[A-Z]|\([A-Z][^)]+,')

# Bio text: long sentences starting with common career/education phrases
# These appear in 2022 programme for some keynote sessions
_BIO_LINE = re.compile(
    r'^(Prof\.?\s+)?[A-Z][a-z]+ [A-Z][a-z].{0,20} (is a |was a |is an |has been |studied medicine|completed his|completed her|graduated from|received his|received her)',
    re.I
)

# Session type keywords
_TYPE_RE = re.compile(
    r'(oral\s+(?:case\s+)?session|symposium|educational(?:\s+session)?'
    r'|workshop|meet.the.expert|keynote|late.breaking|eposter\s+flash'
    r'|pipeline|case\s+session|integrated\s+symposium)',
    re.I
)
_TYPE_MAP = [
    ('oral',       'Oral Session'),
    ('symposium',  'Symposium'),
    ('educational','Educational'),
    ('workshop',   'Educational'),
    ('meet',       'Meet-the-Expert'),
    ('keynote',    'Keynote'),
    ('late',       'Late-Breaking'),
    ('eposter',    'ePoster Flash'),
    ('pipeline',   'Pipeline'),
    ('case',       'Case Session'),
    ('integrated', 'IS / Integrated'),
]

# Noise: page numbers, section IDs, document headers
_NOISE = re.compile(
    r'^(ID\s*[A-Z]*|I\s+D|\d{1,4}\s*$|'
    r'\d+\s+Final Programme|'
    r'Scientific Programme$|'
    r'with Session Details$|'
    r'ESCMID Global \|.*\d{4}\s+\d+$|'
    r'Addendum \d+$|'
    r'Disclaimer$|'
    r'Scientific programme as of.*$|'
    r'Final Programme \|.*$)',
    re.I
)

# ── Helpers ───────────────────────────────────────────────────────────────────

def classify_type(line: str) -> str:
    m = _TYPE_RE.search(line.lower())
    if not m:
        return 'Other'
    raw = m.group(1).lower()
    for k, v in _TYPE_MAP:
        if raw.startswith(k):
            return v
    return 'Other'


def stitch(parts: list) -> str:
    """Join wrapped title fragments, de-hyphenating mid-word breaks."""
    result = ''
    for p in (p.strip() for p in parts if p.strip()):
        if result.endswith('-'):
            result = result[:-1] + p
        elif result:
            result += ' ' + p
        else:
            result = p
    return result.strip()


def clean_text(raw: str) -> list[str]:
    """
    Strip italic/bold markers, fix split talk codes, filter noise.
    Returns list of cleaned non-empty lines.
    """
    out = []
    for line in raw.split('\n'):
        line = line.strip()
        # Remove italic markers (_text_)
        line = re.sub(r'^_|_$', '', line)
        # Fix split code/time: "S0001_ _08:30" -> "S0001 08:30"
        line = re.sub(r'_\s+_', ' ', line)
        line = line.strip()
        if not line:
            continue
        if _NOISE.match(line):
            continue
        out.append(line)
    return out


def merge_city_lines(lines: list[str]) -> list[str]:
    """
    Merge orphan city lines with the preceding name line.
    Pattern: 'Amelia Joseph' + '(Nottingham, United Kingdom)'
          -> 'Amelia Joseph (Nottingham, United Kingdom)'
    Only merge if the preceding line looks like a name (not a talk title,
    session header, or co-org line).
    """
    out = []
    for line in lines:
        if (out
                and _CITY.match(line)
                and not _SESS.match(out[-1])
                and not _SESS_21.match(out[-1])
                and not _TALK_T.match(out[-1])
                and not _TALK_21.match(out[-1])
                and not _CO_ORG.match(out[-1])
                and not out[-1].startswith('Co-organised')
                and not out[-1].startswith('(')     # already a city line
                and not _CHAIR.match(out[-1])):
            out[-1] = out[-1] + ' ' + line
        else:
            out.append(line)
    return out


def finalise_talk(talk: dict):
    """Convert accumulated _tp/_sp lists into clean title/speakers strings."""
    if '_tp' in talk:
        talk['title'] = stitch(talk.pop('_tp'))
    if '_sp' in talk:
        talk['speakers'] = '; '.join(
            s.rstrip(',') for s in talk.pop('_sp') if s.strip()
        )
    talk.setdefault('title', '')
    talk.setdefault('speakers', '')


# ── Core parser ───────────────────────────────────────────────────────────────

def parse_year(lines: list[str], year: str) -> list[dict]:
    """
    State-machine parser for a single year's cleaned line list.
    Returns list of session dicts.
    """
    is_2021 = (year == '2021')
    sessions: list[dict] = []
    cur: dict | None = None

    def save():
        if not cur:
            return
        cur['title']  = stitch(cur.pop('_tp', []))
        cur['chairs'] = '; '.join(cur.pop('_cp', [])).strip('; ')
        for t in cur.get('talks', []):
            if '_tp' in t or '_sp' in t:
                finalise_talk(t)
        sessions.append(dict(cur))

    for line in lines:
        # ── Session header ────────────────────────────────────────────────────
        m = (_SESS_21 if is_2021 else _SESS).match(line)
        if m:
            save()
            cur = {
                'code':      m.group(1),
                'year':      year,
                'time_hall': (f"{m.group(2)} \u2013 {m.group(3)}"
                              + (f"  {m.group(4)}" if m.group(4) else '')),
                'type':      'Other',
                '_tp':       [],
                '_cp':       [],
                'talks':     [],
                '_state':    'type',
            }
            continue

        if cur is None:
            continue

        state = cur['_state']

        # ── Talk header ───────────────────────────────────────────────────────
        # Try timed talk first
        tm = (_TALK_21 if is_2021 else _TALK_T).match(line)
        # Then untimed (2022/2025 oral abstracts)
        if not tm and not is_2021:
            tm2 = _TALK_NT.match(line)
            if tm2:
                # Confirm it's not something else (type line, co-org, etc.)
                if (not _TYPE_RE.search(line.lower())
                        and not _CO_ORG.match(line)
                        and not _CHAIR.match(line)
                        and state in ('title', 'chairs', 'talks',
                                      'talk_title', 'talk_spk')):
                    code_prefix = tm2.group(1)[0]  # letter
                    # Only treat as talk if code letter suggests abstract
                    if code_prefix in 'OEF':  # O=oral abstracts, E=ePoster, F=flash
                        cur['_state'] = 'talk_title'
                        cur['talks'].append({
                            'code':  tm2.group(1),
                            'time':  '',
                            '_tp':   [tm2.group(2)],
                            '_sp':   [],
                        })
                        continue

        if tm and state in ('title', 'chairs', 'talks', 'talk_title', 'talk_spk'):
            cur['_state'] = 'talk_title'
            groups = tm.groups()
            cur['talks'].append({
                'code':  groups[0],
                'time':  groups[1] if len(groups) > 2 else '',
                '_tp':   [groups[2] if len(groups) > 2 else groups[1]],
                '_sp':   [],
            })
            continue

        # ── Co-organised footer ───────────────────────────────────────────────
        if _CO_ORG.match(line):
            # Finalise any open talk
            if cur['talks'] and ('_tp' in cur['talks'][-1] or '_sp' in cur['talks'][-1]):
                finalise_talk(cur['talks'][-1])
            cur['_state'] = 'footer'
            continue

        if state == 'footer':
            continue  # skip co-org text

        # ── Type line ─────────────────────────────────────────────────────────
        if state == 'type':
            if _TYPE_RE.search(line.lower()):
                cur['type'] = classify_type(line)
                cur['_state'] = 'title'
            # else: skip (date lines, page headers that slipped through)
            continue

        # ── Session title ─────────────────────────────────────────────────────
        if state == 'title':
            mc = _CHAIR.match(line)
            if mc:
                cur['_state'] = 'chairs'
                rest = mc.group(1).strip()
                if rest and not _CITY.match(rest):
                    cur['_cp'].append(rest)
            elif not _CITY.match(line):   # city lines here = continuation of co-org
                cur['_tp'].append(line)
            continue

        # ── Chairs ────────────────────────────────────────────────────────────
        if state == 'chairs':
            # City lines already merged — just skip residuals
            if _CITY.match(line):
                # Merge into last chair if it's still there
                if cur['_cp']:
                    cur['_cp'][-1] += ' ' + line
                continue
            cur['_cp'].append(line)
            continue

        # ── Talk title continuation ───────────────────────────────────────────
        if state == 'talk_title':
            talk = cur['talks'][-1]
            if _BIO_LINE.match(line):
                # Bio text — skip entirely, don't absorb into title or speakers
                cur['_state'] = 'bio'
            elif _SPEAKER.search(line):
                cur['_state'] = 'talk_spk'
                talk['_sp'].append(line)
            elif _CITY.match(line):
                # City line after talk title = speaker affiliation
                # The name was the previous title fragment — move to speakers
                if talk['_tp']:
                    # Last title fragment is the speaker name
                    talk['_sp'].append(talk['_tp'].pop() + ' ' + line)
                    cur['_state'] = 'talk_spk'
            else:
                talk['_tp'].append(line)
            continue

        # ── Bio text (skip) ───────────────────────────────────────────────────
        if state == 'bio':
            # Skip bio lines; a new talk code or session will reset the state
            continue

        # ── Talk speakers ─────────────────────────────────────────────────────
        if state == 'talk_spk':
            talk = cur['talks'][-1]
            if _BIO_LINE.match(line):
                cur['_state'] = 'bio'  # bio text after speaker — skip
            elif _CITY.match(line):
                # Merge orphan city into last speaker entry
                if talk['_sp']:
                    talk['_sp'][-1] += ' ' + line
            else:
                talk['_sp'].append(line)
            continue

    save()
    return sessions


# ── 2021 special handling ─────────────────────────────────────────────────────

def parse_2021(lines: list[str]) -> list[dict]:
    """
    2021 (ECCMID Online) uses numeric session codes and ####-# talk codes.
    Category is embedded in the session header as "N. Category name".
    """
    _CAT_IN_HDR = re.compile(r'(\d+)\.\s+(.+)$')

    sessions = parse_year(lines, '2021')

    # Extract category from time_hall field (e.g. "08:30 – 10:00  1. Viral infections")
    for s in sessions:
        m = _CAT_IN_HDR.search(s.get('time_hall', ''))
        if m:
            s['escmid_cat_hint'] = m.group(2).strip()
            # Clean time_hall
            s['time_hall'] = s['time_hall'][:s['time_hall'].find(m.group(0))].strip()

    return sessions


# ── Main extraction ───────────────────────────────────────────────────────────

def extract_from_file(path: Path, year: str) -> list[dict]:
    """Read, clean, and parse one programme text file."""
    raw   = path.read_text(encoding='utf-8', errors='replace')
    lines = clean_text(raw)
    lines = merge_city_lines(lines)

    if year == '2021':
        return parse_2021(lines)
    else:
        return parse_year(lines, year)


def extract_all(input_dir: Path, years: list[str] | None = None) -> list[dict]:
    """Extract sessions from all available text files."""
    all_sessions = []
    target_years = years or list(YEAR_FILES.keys())

    for year in sorted(target_years):
        filename = YEAR_FILES.get(year)
        if not filename:
            print(f"  [SKIP] {year}: unknown year")
            continue
        path = input_dir / filename
        if not path.exists():
            print(f"  [SKIP] {year}: file not found ({path})")
            continue
        print(f"  Parsing {year} …", end=' ', flush=True)
        sessions = extract_from_file(path, year)
        n_talks  = sum(len(s.get('talks', [])) for s in sessions)
        print(f"{len(sessions)} sessions, {n_talks} talks")
        all_sessions.extend(sessions)

    return all_sessions


# ── Quality report ────────────────────────────────────────────────────────────

def quality_report(sessions: list[dict]):
    """Print a brief quality summary."""
    from collections import Counter
    total   = len(sessions)
    no_title= sum(1 for s in sessions if not s.get('title'))
    no_chairs=sum(1 for s in sessions if not s.get('chairs'))
    no_talks= sum(1 for s in sessions
                  if not s.get('talks')
                  and s.get('type') not in ('Keynote', 'Other'))
    by_year = Counter(s['year'] for s in sessions)
    by_type = Counter(s['type'] for s in sessions)
    total_talks = sum(len(s.get('talks',[])) for s in sessions)
    talks_no_title = sum(
        1 for s in sessions
        for t in s.get('talks', [])
        if not t.get('title')
    )

    print(f"\n{'='*55}")
    print(f" Quality Report")
    print(f"{'='*55}")
    print(f" Total sessions  : {total}")
    print(f" Total talks     : {total_talks}")
    print(f" No title        : {no_title}")
    print(f" No chairs       : {no_chairs} ({no_chairs*100//total}%)")
    print(f" No talks (non-KN): {no_talks}")
    print(f" Talks no title  : {talks_no_title} ({talks_no_title*100//max(total_talks,1)}%)")
    print(f"\n Sessions by year:")
    for y in sorted(by_year): print(f"   {y}: {by_year[y]}")
    print(f"\n Sessions by type:")
    for t, n in by_type.most_common():
        print(f"   {t:<22} {n:>4}")


# ── CLI ───────────────────────────────────────────────────────────────────────

def main():
    ap = argparse.ArgumentParser(description="Parse ESCMID programme text files")
    ap.add_argument('--input',     default='data/programmes',  help='Folder with .txt files')
    ap.add_argument('--output',    default='data/output', help='Output folder')
    ap.add_argument('--year',      default=None,          help='Single year to parse')
    ap.add_argument('--dashboard', action='store_true',   help='Also regenerate HTML dashboard')
    ap.add_argument('--json-only', action='store_true',   help='Only write JSON, skip Excel/dashboard')
    args = ap.parse_args()

    input_dir  = Path(args.input)
    output_dir = Path(args.output)
    output_dir.mkdir(parents=True, exist_ok=True)

    years = [args.year] if args.year else None

    print(f"\nESCMID Programme Parser")
    print(f"  Input : {input_dir}")
    print(f"  Output: {output_dir}\n")

    sessions = extract_all(input_dir, years)
    quality_report(sessions)

    # Save JSON
    out_json = output_dir / 'sessions_paste.json'
    out_json.write_text(json.dumps(sessions, indent=2, ensure_ascii=False))
    print(f"\n  JSON  → {out_json}  ({len(sessions)} sessions)")

    if args.json_only:
        return

    # Optionally feed into escmid_analyser pipeline
    if args.dashboard:
        try:
            import sys; sys.path.insert(0, str(Path(__file__).parent))
            import escmid_analyser as ea, importlib; importlib.reload(ea)
            print("\n  Building dashboard …")
            data = ea.build_dashboard_data(sessions)
            html = ea.generate_dashboard_html(json.dumps(data))
            out_html = output_dir / 'ESCMID_Dashboard.html'
            out_html.write_text(html, encoding='utf-8')
            print(f"  HTML  → {out_html}")
        except Exception as e:
            print(f"  Dashboard skipped: {e}")


if __name__ == '__main__':
    main()
