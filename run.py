#!/usr/bin/env python3
"""
ESCMID EPC Copilot — Pipeline Orchestrator
===========================================
Runs the full pipeline in order, using existing caches wherever possible.

Steps:
  1  parse_programme.py   — parse text files → sessions_paste.json
  2  escmid_analyser.py   — apply categories/tags → sessions_raw.json,
                            ESCMID_Dashboard.html, ESCMID_Programmes.xlsx
  3  proposal_reviewer.py — score & rate proposals → Proposal_Review.html,
                            Proposal_Review.xlsx

Usage:
  python run.py                      # full pipeline, all caches
  python run.py --ai-review          # also run Claude proposal evaluation
  python run.py --from-step 2        # skip parsing, start from step 2
  python run.py --from-step 3        # regenerate proposal outputs only
  python run.py --year 2026          # restrict step 1 to one year
  python run.py --force              # re-run all steps even if outputs exist

Output: data/output/
  sessions_paste.json       raw parsed sessions
  sessions_raw.json         sessions with categories + tags
  ESCMID_Dashboard.html     interactive programme dashboard
  ESCMID_Programmes.xlsx    programme workbook
  Proposal_Review.html      interactive proposal review dashboard
  Proposal_Review.xlsx      proposal scoring workbook
"""

import argparse, subprocess, sys, time
from pathlib import Path

# ── Paths ─────────────────────────────────────────────────────────────────────
ROOT        = Path(__file__).parent
PROGRAMMES  = ROOT / "data" / "programmes"
OUTPUT      = ROOT / "data" / "output"
PROPOSALS   = ROOT / "data" / "proposals"

PARSE_SCRIPT    = ROOT / "parse_programme.py"
ANALYSER_SCRIPT = ROOT / "escmid_analyser.py"
REVIEWER_SCRIPT = ROOT / "proposal_reviewer.py"

SESSIONS_PASTE  = OUTPUT / "sessions_paste.json"
SESSIONS_RAW    = OUTPUT / "sessions_raw.json"
DASHBOARD       = OUTPUT / "ESCMID_Dashboard.html"
REVIEW_HTML     = OUTPUT / "Proposal_Review.html"


# ── Helpers ───────────────────────────────────────────────────────────────────

def banner(msg: str):
    print(f"\n{'='*58}")
    print(f"  {msg}")
    print(f"{'='*58}")


def run(cmd: list, label: str) -> bool:
    """Run a subprocess, streaming output. Returns True on success."""
    print(f"\n  $ {' '.join(str(c) for c in cmd)}\n")
    t0 = time.time()
    result = subprocess.run([sys.executable] + [str(c) for c in cmd])
    elapsed = time.time() - t0
    if result.returncode == 0:
        print(f"\n  ✓ {label} ({elapsed:.0f}s)")
        return True
    else:
        print(f"\n  ✗ {label} failed (exit {result.returncode})")
        return False


def is_fresh(path: Path, max_age_hours: float = 24) -> bool:
    """True if file exists and was modified within max_age_hours."""
    if not path.exists():
        return False
    age = (time.time() - path.stat().st_mtime) / 3600
    return age < max_age_hours


def check_script(path: Path) -> bool:
    if not path.exists():
        print(f"  ✗ Script not found: {path}")
        return False
    return True


# ── Steps ─────────────────────────────────────────────────────────────────────

def step1_parse(args) -> bool:
    """Parse programme text files → sessions_paste.json."""
    banner("Step 1 — Parse Programme Text Files")

    if not PARSE_SCRIPT.exists():
        print("  ✗ parse_programme.py not found")
        return False

    if not args.force and is_fresh(SESSIONS_PASTE):
        age = (time.time() - SESSIONS_PASTE.stat().st_mtime) / 3600
        print(f"  ↩  sessions_paste.json is fresh ({age:.1f}h old) — skipping")
        print(f"     Use --force to re-run")
        return True

    txt_files = list(PROGRAMMES.glob("*.txt"))
    if not txt_files:
        print(f"  ✗ No .txt files found in {PROGRAMMES}")
        print(f"     Copy your programme text files there and retry")
        return False

    print(f"  Found {len(txt_files)} text file(s) in {PROGRAMMES}:")
    for f in sorted(txt_files):
        print(f"    {f.name}")

    cmd = [PARSE_SCRIPT,
           "--input",  str(PROGRAMMES),
           "--output", str(OUTPUT),
           "--json-only"]
    if args.year:
        cmd += ["--year", args.year]

    return run(cmd, "parse_programme.py")


def step2_analyse(args) -> bool:
    """Apply categories + tags → sessions_raw.json + dashboard + Excel."""
    banner("Step 2 — Apply Categories, Tags & Generate Dashboard")

    if not check_script(ANALYSER_SCRIPT):
        return False

    if not SESSIONS_PASTE.exists():
        print(f"  ✗ sessions_paste.json not found — run Step 1 first")
        return False

    if not args.force and is_fresh(SESSIONS_RAW) and is_fresh(DASHBOARD):
        age = (time.time() - SESSIONS_RAW.stat().st_mtime) / 3600
        print(f"  ↩  sessions_raw.json + dashboard are fresh ({age:.1f}h old) — skipping")
        print(f"     Use --force to re-run")
        return True

    cmd = [ANALYSER_SCRIPT,
           "--from-paste",
           "--output-dir", str(OUTPUT)]
    if args.year:
        cmd += ["--years", args.year]

    return run(cmd, "escmid_analyser.py --from-paste")


def step3_review(args) -> bool:
    """Score proposals, compute AI ratings → Proposal_Review.html + .xlsx."""
    banner("Step 3 — Proposal Reviewer")

    if not check_script(REVIEWER_SCRIPT):
        return False

    if not SESSIONS_RAW.exists():
        print(f"  ✗ sessions_raw.json not found — run Steps 1 & 2 first")
        return False

    proposal_files = list(PROPOSALS.glob("*proposal_view_id*.html"))
    if not proposal_files:
        print(f"  ✗ No proposal HTML files found in {PROPOSALS}")
        print(f"     Save view-source pages there and retry")
        return False

    print(f"  Found {len(proposal_files)} proposal file(s)")

    cmd = [REVIEWER_SCRIPT,
           "--proposals",  str(PROPOSALS),
           "--sessions",   str(SESSIONS_RAW),
           "--output-dir", str(OUTPUT)]
    if args.ai_review:
        cmd.append("--ai-review")

    return run(cmd, "proposal_reviewer.py")


# ── Main ──────────────────────────────────────────────────────────────────────

def main():
    ap = argparse.ArgumentParser(
        description="ESCMID EPC Copilot — full pipeline orchestrator",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog=__doc__,
    )
    ap.add_argument("--from-step", type=int, default=1, choices=[1,2,3],
                    metavar="N", help="Start from step N (1=parse, 2=analyse, 3=review)")
    ap.add_argument("--year",      default=None,
                    help="Restrict to a single year (e.g. 2026)")
    ap.add_argument("--ai-review", action="store_true",
                    help="Step 3: also run Claude AI evaluation of proposals (~$1-2)")
    ap.add_argument("--force",     action="store_true",
                    help="Re-run all steps even if outputs are already fresh")
    args = ap.parse_args()

    print("\n  ESCMID EPC Copilot")
    print(f"  Root : {ROOT}")
    print(f"  From : Step {args.from_step}")
    if args.year:
        print(f"  Year : {args.year}")
    if args.ai_review:
        print(f"  Mode : --ai-review enabled")

    OUTPUT.mkdir(parents=True, exist_ok=True)

    t_start = time.time()
    steps_run = []
    success = True

    if args.from_step <= 1:
        ok = step1_parse(args)
        steps_run.append(("Step 1 — Parse", ok))
        if not ok:
            success = False

    if success and args.from_step <= 2:
        ok = step2_analyse(args)
        steps_run.append(("Step 2 — Analyse", ok))
        if not ok:
            success = False

    if success and args.from_step <= 3:
        ok = step3_review(args)
        steps_run.append(("Step 3 — Review", ok))
        if not ok:
            success = False

    # ── Summary ───────────────────────────────────────────────────────────────
    elapsed = time.time() - t_start
    banner("Pipeline Summary")
    for name, ok in steps_run:
        print(f"  {'✓' if ok else '✗'}  {name}")

    if success:
        print(f"\n  Completed in {elapsed:.0f}s")
        print(f"\n  Outputs:")
        for f in [SESSIONS_RAW, DASHBOARD,
                  OUTPUT/"ESCMID_Programmes.xlsx",
                  REVIEW_HTML,
                  OUTPUT/"Proposal_Review.xlsx"]:
            if f.exists():
                size = f.stat().st_size // 1024
                print(f"    ✓  {f.name:<40} {size:>6} KB")
        print(f"\n  To view the dashboards:")
        print(f"    cd data/output && python3 -m http.server 8080")
        print(f"    → http://localhost:8080/ESCMID_Dashboard.html")
        print(f"    → http://localhost:8080/Proposal_Review.html")
    else:
        print(f"\n  Pipeline stopped due to errors above.")
        sys.exit(1)


if __name__ == "__main__":
    main()
