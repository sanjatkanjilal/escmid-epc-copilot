# ESCMID EPC Copilot

An end-to-end pipeline for analysing the ESCMID Global Congress scientific programme and supporting the Education Programme Committee (EPC) in reviewing session proposals for the 2027 Stockholm congress.

---

## Overview

The project has two main components:

1. **Programme Analyser** (`escmid_analyser.py`) — extracts, classifies, and visualises sessions from ESCMID Global programme PDFs (2021–2026)
2. **Proposal Reviewer** (`proposal_reviewer.py`) — parses submitted session proposals, tags them, scores them against the historical programme, and provides an interactive review dashboard
3. **Abstract Reviewer** (`abstract_reviewer.py`) — downloads your assigned abstracts, adds local decision-support signals, and provides a review form matching the Key4events 0–6 scale. Fully offline.

---

## Repository Structure

```
escmid-epc-copilot/
├── escmid_analyser.py          # Main programme analysis pipeline
├── proposal_reviewer.py        # Proposal review pipeline
├── build_review_html.py        # HTML dashboard generator (importable module)
├── parse_proposals_vscode.py   # HTML parser for ESCMID proposal pages
├── fetch_abstracts.py          # Download assigned abstracts from Key4events (your session cookie)
├── abstract_structure.py       # Print a redacted HTML skeleton of an abstract page (debugging)
├── parse_abstracts.py          # Parser for downloaded abstract pages
├── abstract_reviewer.py        # Local-only abstract review pipeline
├── build_abstract_review_html.py  # Abstract review form generator
├── copilot_server.py           # One local server + home page for all dashboards
├── submit_reviews.py           # Send scores from the review-form CSV to Key4events (dry run by default)
├── tests/                      # Offline tests + synthetic (invented) abstract fixtures
├── requirements.txt
├── data/
│   ├── programmes/             # Source PDFs (2021–2026, not committed)
│   ├── proposals/              # Proposal HTML files (view-source saves, not committed)
│   ├── abstracts/              # Downloaded abstracts, one folder per abstract (confidential, not committed)
│   ├── tagging_cache.json      # API response cache (ESCMID categories + 94 tags)
│   └── output/
│       ├── sessions_raw.json       # Extracted + classified sessions
│       ├── ESCMID_Dashboard.html   # Interactive programme analysis dashboard
│       ├── ESCMID_Programmes.xlsx  # Programme data workbook
│       ├── proposals_tagged.json   # Parsed + scored proposals
│       ├── Proposal_Review.html    # Interactive proposal review dashboard
│       ├── Proposal_Review.xlsx    # Proposal workbook with scoring columns
│       ├── Abstract_Review.html    # Abstract review form (confidential)
│       ├── Abstract_Review.xlsx    # Abstract scoring workbook
│       └── abstract_figures/       # Figures copied from data/abstracts
└── README.md
```

---

## Programme Analyser

### What it does

- Extracts sessions from programme PDFs using **pdfplumber** (2022–2026) with word-level bounding box column separation, and pdftotext for the 2021 online format
- Classifies each session into the **12 official ESCMID categories** (1–12) and their subcategories via the Anthropic API (cached)
- Applies a **94-tag clinical/methodological taxonomy** to each session
- Extracts individual **talk titles and speaker names** within each session in the same pdfplumber pass (no separate step needed)
- Generates an **interactive HTML dashboard** and an **Excel workbook**

### 94-Tag Taxonomy

Organised into 12 groups: Methods · Study Design · ClinMicro · Infectious Diseases · Treatments · Syndromes · Special Hosts · AMR Pathogens · Microbiome · Public Health · Professional · Region

### Commands

```bash
# Re-extract from PDFs using existing category + tag cache (recommended)
python escmid_analyser.py --rebuild

# Re-extract and re-apply 94 tags via API (~$3–5, ~90 min, cached after first run)
python escmid_analyser.py --skip-tagging --add-tags

# Full pipeline from scratch (expensive — only needed once)
python escmid_analyser.py --api-extract --add-tags

# Add talks to existing sessions_raw.json without re-running anything
python escmid_analyser.py --talks-only
```

### Dashboard Tabs

| Tab | Contents |
|-----|----------|
| Overview | Stacked bar chart of sessions by ESCMID category per year + session type mix |
| Trends | All-category trend lines + per-category subcategory breakdowns |
| Heatmap | Two side-by-side heatmaps: ESCMID subcategories × year (left), 94 tags × year (right) |
| Network | D3 force-directed graph — 1,028 nodes (one per curated session), edges weighted by shared tags |
| Explore | Searchable/filterable session table with dropdowns for year, category, subcategory, tag. Click any row for full details including talks |
| Gaps | Under-represented ESCMID subcategories and tags — potential gaps for 2027 proposals |
| People | Index of chairs and speakers across all years, searchable by name, filterable by year/role/category |

---

## Proposal Reviewer

### What it does

- Parses ESCMID proposal detail pages (saved as view-source HTML files) using BeautifulSoup
- Extracts: session title, category, subcategory, type, proposing entities, chairs, reserve chairs, champion, topic titles, speakers, and motivation/description
- Applies the same **94-tag taxonomy** to each proposal via API or keyword fallback
- Scores each proposal against the historical programme:
  - **Novelty** (0–1): how different is this from any previous ESCMID session? (tag Jaccard similarity)
  - **Trend** (-1 to +1): is this topic growing or shrinking in the programme (2022→2026)?
- Computes **heuristic AI ratings** (C1–C8) from available data; C9–C11 marked N/A
- Optionally generates **full Claude evaluations** on all 11 EPC criteria via `--ai-review`
- Generates an interactive HTML review dashboard and Excel scoring workbook

### Setup

1. For each assigned proposal, open it in Chrome, View Source (`Cmd+U`), save as `.html` into `data/proposals/`
2. Files with `_list_` or `_keynote_interview_` in the name are index pages — the parser skips them automatically
3. Individual proposals have `_proposal_view_id_` in the filename

### Commands

```bash
# Parse proposals, score, compute heuristic AI ratings, generate outputs (free)
python proposal_reviewer.py --skip-tagging

# Also apply 94 tags via API (~$0.50 for ~200 proposals)
python proposal_reviewer.py

# Full Claude evaluation on all 11 EPC criteria (~$1–2 for ~200 proposals)
python proposal_reviewer.py --skip-tagging --ai-review
```

### Serving the dashboard

The review dashboard uses `localStorage` to save your ratings, so open it over HTTP, not `file://`:

```bash
python copilot_server.py        # → http://localhost:8080/  (home page with all dashboards)
```

### Dashboard Tabs

| Tab | Contents |
|-----|----------|
| Proposals | Full searchable table — click any row to open the Review Form |
| Review Form | Split panel: proposal details (left) + rating form (right). C1–C11 criteria with hover descriptions and AI dot indicators. Overall star rating. Notes. ← → keyboard navigation. Download CSV at any time. |
| Scores | Side-by-side novelty and trend bar charts — click any bar to open that proposal in the Review Form |
| Criteria | Reference descriptions for all 11 EPC scoring criteria |

### EPC Scoring Criteria

| | Criterion |
|--|-----------|
| C1 | Hot / timely / controversial |
| C2 | Not duplicated from recent meetings |
| C3 | Cross-disciplinary / wide appeal |
| C4 | Basic + translational + clinical integration |
| C5 | Appropriate session format |
| C6 | Relevant collaborators involved |
| C7 | Adheres to session format rules |
| C8 | Proper description provided |
| C9 | Gender & geographic balance |
| C10 | Best speakers / not self-serving |
| C11 | Engages young investigators |

### Excel Output

- **Proposals sheet**: one row per proposal with all parsed fields, tags, novelty/trend scores, most similar historical session, and 11 yellow scoring columns (C1–C11 + Overall + Notes)
- **Scoring Guide sheet**: full descriptions of all 11 criteria

---

## Abstract Reviewer

> **Confidentiality.** Abstracts are confidential. `abstract_reviewer.py` makes **no network
> calls** (sockets are blocked at start-up) and never uses the Anthropic API. Abstracts
> (`data/abstracts`) and review outputs (`data/output`) are gitignored, and the copilot server
> only listens on 127.0.0.1.

### 1. Download your assigned abstracts

Abstracts live in `data/abstracts/` (gitignored). The simplest set-up is a symlink to the
Drive folder you already downloaded into:

```bash
ln -s "/path/to/abstract_reviewer_copilot" data/abstracts
```

To download from scratch: in Chrome, log in to Key4events, open the reviewer list
(`AbstractNotation.aspx?e=48`) and save it with **File → Save Page As… (Webpage, Complete)**.
Copy your session cookie (DevTools → Network → reload → first request → Request Headers →
`Cookie`), then:

```bash
export K4_COOKIE='...'
python fetch_abstracts.py --index "/path/to/ESCMID GLOBAL 2027.html"      # → data/abstracts/
```

### 2. Build and open

```bash
python run.py --from-step 4 --serve      # build the abstract review, then open the copilot
# or, for the full pipeline:  python run.py --serve
# or, just open what is already built:  python copilot_server.py
```

`copilot_server.py` serves `data/output/` on `http://localhost:8080/` (this computer only) and
opens your browser at a home page that links the Programme dashboard, Proposal review and
Abstract review. A small navigation bar on each dashboard switches between them.

Outputs in `data/output/`: `Abstract_Review.html`, `Abstract_Review.xlsx`,
`abstracts_parsed.json`, and `abstract_figures/` (figures copied from `data/abstracts`).

> Ratings are stored in the browser **per address**. Always open the copilot at
> `http://localhost:8080` (not `127.0.0.1`, and not a VS Code forwarded port). If you change
> address, use **Download CSV** first and **Import CSV** at the new address.

### What it computes (all local)

| Signal | How |
|--------|-----|
| Tags | Keyword rules mapped onto the 94-tag taxonomy (title hits weigh 3×) |
| Study design | Pattern rules on the Methods section (RCT, cohort, diagnostic accuracy, prediction model, survey …) |
| Novelty | 1 − TF-IDF cosine similarity to the closest past ESCMID session/talk title in `sessions_raw.json`; top-5 closest shown |
| Topic trend | Share of 2024–26 vs 2021–23 sessions carrying the same tags |
| Batch overlap | TF-IDF similarity between your assigned abstracts, with shared authors (duplicate / salami check) |
| Reporting flags | Missing sections, results pending, no sample size, no CIs/p-values, prediction model without external validation, single-centre, conclusions without limitations, COI / prior presentation declared |

These are prompts, not scores. You enter the score.

### Review form

| Tab | Contents |
|-----|----------|
| Abstracts | Sortable / filterable table with tags, design, novelty, flags and your score |
| Review form | Abstract (sections, figures, declarations, authors hidden by default) on the left. On the right, the Key4events scoring grid: Relevance 20%, Methodology 30%, Scientific quality 30%, Novelty 10%, Clarity & presentation 10%, each scored 0–6. Also suggested type (Oral / Poster / Reject), Recommended to, comments (max 2000 characters), private notes and COI. Keys: ← → navigate, 0–6 fill the highlighted criterion, ↑ ↓ change criterion, O/P/R pick the type. |
| Weighted average | Σ weight × score, as shown under "Average" in Key4events. An abstract needs **≥ 3.5** to be considered for an oral presentation. The form colours the average, suggests Oral or Poster, and warns if you pick Oral below 3.5. |
| Summary | Weighted-average distribution, number of abstracts at or above 3.5, requested → suggested type, and a ranking with a threshold line |
| Guide | Criteria, weights, threshold and how the automatic signals are computed |

Ratings are saved in browser localStorage. **Download CSV** regularly as a backup; **Import CSV** restores them.

### 3. Send your reviews to Key4events (optional)

**From the copilot (recommended):** open the Abstract review page through
`python copilot_server.py` and go to the **Key4events** tab.

1. Paste the `Cookie` request header from DevTools (any request to
   escmid.reg.key4events.com) and click **Use cookie**. The server keeps it in memory
   only. It is never written to disk, the browser's storage or logs, it is sent only to
   escmid.reg.key4events.com, and it is forgotten when the server stops or the site
   rejects it.
2. **Check against Key4events** is read-only. For each reviewed abstract it maps the
   grid questions from their labels, and shows the site's average next to yours (⚠ if
   they differ) and any skip reason.
3. Tick the rows that are ready and click **Save selected as drafts**. This is the same
   request as the site's Save button. Each save is re-checked first, and refused if the
   grid can't be mapped or the averages differ. The grid is then read back and shown as
   verified.
4. Finalise on Key4events yourself with **Permanently save selected reviews**. The
   copilot never does that step.
5. **Conflict of interest:** rows you marked COI in the review form get a reason box
   and a **Declare COI…** button. It sends the site's own `SendCOI` request with your
   reason, after a confirm, one abstract at a time and never as part of "save selected".
   It then reads the status back with `CheckAbstractNoteStatus`. COI rows never have
   scores sent.

The API (`/api/k4/*`) only answers this machine (127.0.0.1, Host/Origin checked)
and requires a per-run token that only pages served by the copilot can read.

**From the command line:**

`submit_reviews.py` saves your scores on Key4events using the same request as the
site's own **Save** button. It sends the five criterion scores, the suggested type,
"Recommended to" and your comment, but not private notes or abstract text. The cookie
from `$K4_COOKIE` is only sent to `escmid.reg.key4events.com`.

```bash
export K4_COOKIE='...'                                       # fresh cookie from DevTools
python submit_reviews.py --csv ~/Downloads/abstract_review_2026-11-30.csv            # dry run
python submit_reviews.py --csv ~/Downloads/abstract_review_2026-11-30.csv --only 00659 --submit --confirm
python submit_reviews.py --csv ~/Downloads/abstract_review_2026-11-30.csv --submit --confirm
```

- **Dry run by default.** It prints the request for each abstract and asks Key4events
  (read-only) for the grid question IDs, the suggested-type IDs and the
  server-computed average.
- **Skips:** abstracts that aren't fully scored, have no suggested type, or are marked
  COI.
- **Checks after saving:** reads the grid back and confirms the scores were stored.

### Tests

```bash
python -m unittest tests.test_abstract_reviewer tests.test_submit_reviews -v
```

The tests use invented abstracts in `tests/fixtures/sample_abstracts/`.

---

## Installation

```bash
conda create -n escmid-epc-copilot python=3.12
conda activate escmid-epc-copilot
pip install -r requirements.txt
```

**requirements.txt** includes: `anthropic`, `pdfplumber`, `openpyxl`, `beautifulsoup4`, `python-dotenv`, `tqdm` (the abstract reviewer needs only `beautifulsoup4` and `openpyxl`)

Set your API key in a `.env` file:
```
ANTHROPIC_API_KEY=sk-ant-...
```

---

## Data Notes

- **PDF extraction**: pdfplumber uses word-level bounding boxes to separate the two-column programme layout. Talks are extracted in the same pass — no separate step needed for 2022–2026.
- **2021 format**: The 2021 ECCMID (online) programme uses a different session code format (S##) and falls back to pdftotext extraction.
- **Caching**: All API responses (ESCMID category classification, 94-tag assignments, AI proposal ratings) are cached in `data/tagging_cache.json`. Re-running any step is free if the cache is intact.
- **Category rebuild**: If `sessions_raw.json` gets overwritten with bad data, run `python escmid_analyser.py --rebuild` — this re-extracts sessions with pdfplumber but restores categories and tags from the cache.

---

## Future Plans

- **Speaker bios tab**: On-demand web search lookup for chairs and speakers in the Proposal Reviewer, with AI-summarised professional backgrounds. Planned as a button in the Review Form rather than a pre-fetched batch to control cost.
- **Improved PDF parsing**: Replace the current pdfplumber column-separation approach with a structured text input pipeline — copying clean session blocks directly from the ESCMID programme viewer (which produces well-structured plain text) into a dedicated parser. This would eliminate remaining title truncation and chair-bleed artefacts.
