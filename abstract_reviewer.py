#!/usr/bin/env python3
"""
ESCMID Abstract Reviewer (local only)
=====================================
Parses the abstracts downloaded by fetch_abstracts.py, adds local decision-support
signals, and builds an interactive review form plus an Excel workbook.

CONFIDENTIALITY: this script makes NO network calls and never uses the Anthropic
API. Abstract text only ever lives in the abstracts folder (data/abstracts, gitignored) and
in the outputs it writes to data/output (gitignored).

What it computes for each abstract
----------------------------------
- 94-tag taxonomy tags (keyword rules, local)
- Novelty vs the historical programme: TF-IDF similarity of the abstract title +
  text against every past session and talk title in sessions_raw.json, with the
  top 5 closest past talks shown
- Topic trend (2022-23 vs 2024-26 share of sessions carrying the same tags)
- Overlap with the other abstracts in your batch (possible duplicates / salami)
- Reporting checklist: sections present, sample size, effect sizes / CIs / p-values,
  study design, single vs multicentre, validation (for prediction models),
  "results pending" language, COI / prior presentation declarations

None of these signals is a score. In the review form you score the five Key4events
criteria (Relevance 20%, Methodology 30%, Scientific quality 30%, Novelty 10%,
Clarity 10%; each 0-6). The form computes the weighted average and flags the oral
threshold (>= 3.5), then you choose the suggested type and write the comment.

Usage
-----
    python abstract_reviewer.py                    # reads data/abstracts, writes data/output
    python abstract_reviewer.py --abstracts DIR    # another abstracts folder
    python run.py --from-step 4                    # same, via the pipeline

Then open it with the rest of the copilot:
    python copilot_server.py                       → http://localhost:8080/
"""

import argparse, json, math, os, re, sys
from collections import Counter
from pathlib import Path

_SCRIPT_DIR = Path(__file__).parent
sys.path.insert(0, str(_SCRIPT_DIR))

import parse_abstracts as _pa

try:
    import openpyxl  # noqa: F401
    HAS_OPENPYXL = True
except ImportError:
    HAS_OPENPYXL = False

DATA_DIR      = _SCRIPT_DIR / "data"
ABSTRACTS_DIR = DATA_DIR / "abstracts"          # gitignored; may be a symlink to your Drive folder
OUTPUT_DIR    = DATA_DIR / "output"             # gitignored; served by copilot_server.py
SESSIONS_JSON = OUTPUT_DIR / "sessions_raw.json"
FIG_SUBDIR    = "abstract_figures"              # figures are copied here so the server can show them
STORE_KEY     = "escmid_2027_abstract_review"   # browser localStorage key for your ratings

# Key4events notation scale and presentation types (from AbstractNotation.aspx)
SCORE_SCALE = [
    (0, "Rejected"), (1, "Very poor"), (2, "Poor"), (3, "Fair, possibly included"),
    (4, "Good"), (5, "Very good"), (6, "Excellent"),
]
SUGGESTED_TYPES = ["Oral presentation", "Poster", "Reject"]

# Key4events "Research Abstracts Scoring" grid: each criterion 0-6, weighted average.
# (key, label, weight, what to look for)
CRITERIA = [
    ("relevance",          "Relevance",                0.20, "Relevance to the ESCMID audience and to clinical / public-health practice."),
    ("methodology",        "Methodology",              0.30, "Appropriate design, adequate sample size, valid comparator / reference standard, bias addressed."),
    ("scientific_quality", "Scientific quality",       0.30, "Results actually presented, quantitative, with effect sizes / uncertainty; conclusions supported by the data."),
    ("novelty",            "Novelty",                  0.10, "New question or meaningful advance over what is known (see closest past ESCMID talks)."),
    ("clarity",            "Clarity and presentation", 0.10, "Clearly written and structured; figures / tables readable and informative."),
]
ORAL_THRESHOLD = 3.5      # weighted average needed to be considered for an oral presentation
# Options of the Key4events "Recommended to" dropdown. Unknown in advance: values you
# type in the form are remembered and offered for the next abstracts.
RECOMMENDED_TO = []


def weighted_average(scores: dict):
    """Key4events weighted average; None unless all criteria are scored."""
    if any(scores.get(k) is None for k, *_ in CRITERIA):
        return None
    return round(sum(w * float(scores[k]) for k, _, w, _ in CRITERIA), 2)


# ── 94-tag taxonomy (shared with escmid_analyser) ─────────────────────────────
try:
    import escmid_analyser as _ea
    ALL_TAGS, TAG_PALETTE = _ea.ALL_TAGS, _ea.TAG_PALETTE
except Exception:
    try:
        import proposal_reviewer as _pr
        ALL_TAGS, TAG_PALETTE = _pr.ALL_TAGS, _pr.TAG_PALETTE
    except Exception:
        ALL_TAGS, TAG_PALETTE = [], {}
TAG_SET = set(ALL_TAGS)


# ══════════════════════════════════════════════════════════════════════════════
# KEYWORD TAGGER (local; title hits weigh 3x, body hits 1x)
# ══════════════════════════════════════════════════════════════════════════════

TAG_RULES = {
    # Methods
    "methods_Prediction modeling": ["machine learning", "prediction model", "predictive model", "risk score",
        "gradient boosting", "random forest", "xgboost", "logistic regression model", "neural network",
        "deep learning", "auroc", "auc", "calibration", "classifier", "nomogram", "risk prediction"],
    "methods_Large language models": ["large language model", "llm", "chatgpt", "gpt-4", "gpt-5", "generative ai",
        "natural language processing", "nlp", "language model", "chatbot", "gemini", "claude", "llama"],
    "methods_Image recognition": ["image recognition", "computer vision", "convolutional", "cnn", "segmentation",
        "image analysis", "digital microscopy", "image-based", "yolo", "object detection", "whole slide",
        "automated plate reading", "plate imaging", "chest x-ray", "radiograph"],
    "methods_Causal inference": ["causal inference", "target trial", "propensity score", "inverse probability",
        "instrumental variable", "difference-in-differences", "mendelian randomi"],
    "methods_Genomics and sequencing": ["whole genome sequencing", "wgs", "whole-genome", "sequencing", "genomic",
        "metagenomic", "nanopore", "illumina", "cgmlst", "snp", "phylogen", "resistome", "16s"],
    "methods_Systematic review and meta-analysis": ["systematic review", "meta-analysis", "meta analysis",
        "scoping review", "prisma"],
    "methods_Pharmacokinetics and pharmacodynamics": ["pharmacokinetic", "pharmacodynamic", "pk/pd", "pkpd",
        "therapeutic drug monitoring", "tdm", "population pk", "monte carlo", "target attainment"],
    "methods_Epidemiological modelling": ["transmission model", "mathematical model", "compartmental model",
        "agent-based", "simulation model", "discrete event simulation", "forecast"],
    # Study design
    "study_design_RCT": ["randomised", "randomized", "rct", "randomly assigned", "cluster-randomi", "stepped-wedge"],
    "study_design_Cohort": ["cohort", "retrospective", "prospective", "registry", "longitudinal"],
    "study_design_Case series": ["case series", "case report", "we report a case", "we describe a case"],
    "study_design_Modelling": ["simulation", "modelling study", "modeling study", "cost-effectiveness", "markov model"],
    "study_design_Basic science": ["in vitro", "in vivo", "murine", "mouse model", "knockout", "cell line",
        "biofilm", "time-kill", "checkerboard"],
    "study_design_Review": ["narrative review", "literature review", "survey of", "questionnaire", "online survey"],
    # Clinical microbiology
    "clinmicro_Bacteriology": ["bacteri", "gram stain", "gram-negative", "gram-positive", "enterobacter",
        "klebsiella", "escherichia", "e. coli", "staphylococc", "streptococc", "pseudomonas", "acinetobacter"],
    "clinmicro_Mycobacteriology": ["mycobacter", "tuberculosis", " tb ", "ntm", "non-tuberculous", "nontuberculous"],
    "clinmicro_Mycology": ["fungal", "candida", "aspergill", "cryptococc", "mucor", "antifungal", "yeast", "mould"],
    "clinmicro_Virology": ["virus", "viral", "sars-cov", "covid", "influenza", "rsv", "hiv", "hepatitis b",
        "hepatitis c", "cytomegalovirus", "cmv", "ebv", "mpox", "dengue"],
    "clinmicro_Parasitology": ["parasit", "malaria", "plasmodium", "helminth", "stool ova", "leishmania",
        "schistosom", "giardia", "cryptosporid", "trypanosom"],
    "clinmicro_Diagnostics": ["diagnostic", "diagnosis", "assay", "sensitivity", "specificity", "maldi",
        "pcr", "point-of-care", "rapid test", "culture", "identification", "laboratory", "turnaround"],
    "clinmicro_Antimicrobial resistance": ["resistance", "resistant", "amr", "carbapenemase", "esbl",
        "susceptibility testing", "ast", "mic", "mdr", "xdr", "beta-lactamase"],
    "clinmicro_Diagnostic stewardship": ["diagnostic stewardship", "test utilisation", "test utilization",
        "reflex testing", "appropriate testing", "overtesting", "selective reporting", "cascade reporting"],
    "clinmicro_Basic science": ["virulence", "pathogenesis", "host-pathogen", "mechanism of resistance",
        "transcriptom", "proteom", "metabolom"],
    # Infectious diseases
    "infectiousdz_Antimicrobial stewardship": ["stewardship", "antibiotic prescribing", "antimicrobial use",
        "antibiotic use", "de-escalation", "prescribing", "ams "],
    "infectiousdz_Infection prevention and control": ["infection prevention", "infection control", "ipc",
        "hand hygiene", "screening culture", "decolonis", "decoloniz", "isolation precautions", "contact precautions"],
    "infectiousdz_Treatment": ["treatment", "therapy", "antibiotic regimen", "dosing", "duration of therapy"],
    "infectiousdz_Comparative trials": ["non-inferiority", "noninferiority", "versus", "compared with standard",
        "head-to-head"],
    "infectiousdz_Emerging infections": ["emerging", "outbreak", "novel pathogen", "mpox", "avian influenza",
        "h5n1", "zoonotic spillover"],
    "infectiousdz_Epidemiology": ["epidemiolog", "incidence", "prevalence", "surveillance", "burden", "trend"],
    "infectiousdz_Clinical manifestations": ["clinical presentation", "clinical features", "symptoms",
        "clinical manifestation"],
    "infectiousdz_Case series": ["case series", "case report"],
    # Treatments
    "treatments_Antibiotics": ["antibiotic", "carbapenem", "cephalosporin", "vancomycin", "meropenem",
        "piperacillin", "ceftazidime", "cefiderocol", "colistin", "fluoroquinolone", "aminoglycoside"],
    "treatments_Antivirals": ["antiviral", "remdesivir", "nirmatrelvir", "oseltamivir", "antiretroviral", "letermovir"],
    "treatments_Antifungals": ["antifungal", "voriconazole", "isavuconazole", "amphotericin", "echinocandin",
        "fluconazole", "posaconazole"],
    "treatments_Antiparasitics": ["antimalarial", "artemisinin", "antiparasitic", "ivermectin", "praziquantel"],
    "treatments_Vaccines": ["vaccine", "vaccination", "immunisation", "immunization"],
    "treatments_Phage therapy": ["phage", "bacteriophage"],
    "treatments_Immunotherapy": ["immunotherapy", "monoclonal antibod", "immunomodulat"],
    "treatments_Experimental therapy": ["novel agent", "investigational", "experimental therapy", "first-in-human"],
    # Syndromes
    "syndrome_Fever of unknown origin": ["fever of unknown origin", "fuo", "pyrexia of unknown"],
    "syndrome_Febrile neutropaenia": ["febrile neutropenia", "febrile neutropaenia", "neutropenic fever"],
    "syndrome_Upper respiratory tract infection": ["pharyngitis", "sinusitis", "otitis", "upper respiratory"],
    "syndrome_Lower respiratory tract infection": ["pneumonia", "lower respiratory", "respiratory infection",
        "respiratory tract infection", "bronchiolitis", "lrti", "respiratory culture", "sputum"],
    "syndrome_Urinary tract infection": ["urinary tract", "uti", "cystitis", "pyelonephritis", "urine culture",
        "urinalysis", "bacteriuria"],
    "syndrome_Sepsis and bloodstream infection": ["sepsis", "septic", "bacteraemia", "bacteremia", "bloodstream",
        "blood culture", "candidaemia", "candidemia"],
    "syndrome_Endocarditis and cardiovascular infection": ["endocarditis", "cardiac device", "vascular graft"],
    "syndrome_Intraabdominal infection": ["intra-abdominal", "intraabdominal", "peritonitis", "cholangitis", "appendicitis"],
    "syndrome_Hepatitis and liver infection": ["hepatitis", "liver abscess"],
    "syndrome_Gastrointestinal infection": ["gastroenteritis", "diarrhoea", "diarrhea", "clostridioides",
        "c. difficile", "stool", "faecal", "fecal", "enteric"],
    "syndrome_Meningitis and encephalitis": ["meningitis", "encephalitis", "meningococcal", "cerebrospinal", "csf"],
    "syndrome_Brain abscess": ["brain abscess"],
    "syndrome_Skin and soft tissue infection": ["skin and soft tissue", "cellulitis", "wound infection", "ssti",
        "diabetic foot"],
    "syndrome_Bone and joint infection": ["osteomyelitis", "septic arthritis", "prosthetic joint", "bone and joint", "pji"],
    "syndrome_Ocular infection": ["keratitis", "endophthalmitis", "conjunctivitis", "ocular"],
    "syndrome_Sexually transmitted infection": ["sexually transmitted", "gonorrh", "chlamydia", "syphilis", "sti "],
    "syndrome_HIV and AIDS": ["hiv", "aids", "people living with hiv"],
    "syndrome_Surgical site infection": ["surgical site infection", "ssi", "postoperative infection"],
    # Hosts
    "hosts_Immunocompromised": ["immunocompromised", "immunosuppress", "neutropeni"],
    "hosts_Transplant": ["transplant", "hsct", "solid organ"],
    "hosts_Oncology and haematology": ["haematolog", "hematolog", "oncolog", "cancer", "leukaemia", "leukemia", "lymphoma"],
    "hosts_Paediatric": ["paediatric", "pediatric", "children", "child", "adolescent", "infant"],
    "hosts_Neonatal": ["neonat", "newborn", "preterm", "nicu"],
    "hosts_Elderly": ["elderly", "older adult", "nursing home", "long-term care", "aged 65"],
    "hosts_Pregnancy and maternal": ["pregnan", "maternal", "group b strep", "gbs"],
    "hosts_ICU and critically ill": ["intensive care", "icu", "critically ill", "critical care", "mechanical ventilation"],
    # AMR pathogens
    "amr_pathogen_ESKAPE": ["carbapenem-resistant", "carbapenemase", "cpe", "cre", "crkp", "crab", "esbl",
        "klebsiella", "acinetobacter baumannii", "pseudomonas aeruginosa", "enterococcus faecium", "vre", "eskape"],
    "amr_pathogen_MRSA": ["mrsa", "methicillin-resistant", "methicillin resistance", "meticillin"],
    "amr_pathogen_C. difficile": ["clostridioides difficile", "c. difficile", "cdi", "clostridium difficile"],
    "amr_pathogen_Mycobacteria": ["mdr-tb", "rifampicin-resistant", "drug-resistant tuberculosis", "xdr-tb"],
    "amr_pathogen_Gonorrhoea": ["neisseria gonorrhoeae", "gonorrhoea", "gonorrhea"],
    "amr_pathogen_Candida": ["candida auris", "candidozyma auris", "azole-resistant candida"],
    # Microbiome
    "microbiome_Gut": ["gut microbiome", "gut microbiota", "intestinal microbiota", "faecal microbiota", "fmt"],
    "microbiome_Respiratory": ["respiratory microbiome", "lung microbiome", "nasopharyngeal microbiota"],
    "microbiome_Skin": ["skin microbiome"],
    "microbiome_Intervention": ["probiotic", "faecal microbiota transplant", "fecal microbiota transplant", "microbiome therapeutic"],
    # Public health
    "public_health_Surveillance": ["surveillance", "monitoring", "dashboard", "notification", "loinc", "snomed",
        "interoperab", "data standard"],
    "public_health_Pandemic preparedness": ["pandemic", "preparedness"],
    "public_health_Policy": ["policy", "national action plan", "regulation", "reimbursement"],
    "public_health_One Health and zoonoses": ["one health", "zoono", "veterinary", "animal", "tick-borne",
        "tick-associated", "vector-borne"],
    "public_health_Travel medicine": ["travel", "traveller", "traveler", "migrant", "refugee"],
    "public_health_Outbreak response": ["outbreak investigation", "outbreak response", "cluster investigation"],
    "public_health_Bioterrorism and biosecurity": ["bioterror", "biosecurity", "biosafety"],
    # Professional
    "professional_Regulatory": ["ivdr", "regulatory", "ce-mark", "fda clearance", "accreditation", "iso 15189"],
    "professional_Ethics": ["ethic", "privacy", "consent", "transparency"],
    "professional_Bias and equity": ["bias", "equity", "fairness", "disparit", "underrepresented"],
    "professional_Education and training": ["education", "training", "curriculum", "students", "undergraduate",
        "hackathon", "teaching"],
    "professional_Guidelines": ["guideline", "eucast", "clsi", "recommendation", "consensus"],
    "professional_Career development": ["career", "workforce", "mentorship"],
    # Region
    "region_LMICs": ["lmic", "low- and middle-income", "low-income", "middle-income", "resource-limited",
        "low-resource", "sub-saharan"],
    "region_Europe": ["europe", "european", "netherlands", "germany", "france", "italy", "spain", "sweden",
        "denmark", "norway", "finland", "uk ", "united kingdom", "switzerland", "belgium", "austria", "poland", "greece"],
    "region_Africa": ["africa", "nigeria", "kenya", "uganda", "ethiopia", "ghana", "tanzania", "malawi", "south africa"],
    "region_Asia-Pacific": ["china", "india", "japan", "korea", "taiwan", "thailand", "vietnam", "indonesia",
        "australia", "singapore", "pakistan", "bangladesh", "philippines", "malaysia"],
    "region_Americas": ["united states", "usa", "u.s.", "canada", "brazil", "mexico", "argentina", "colombia",
        "chile", "peru", "veterans health"],
}

def _kw(k: str) -> str:
    k = k.strip()
    rx = re.escape(k)
    if len(k) <= 5 or k in ("pneumonia",):
        rx += r"(?![a-z])"          # short tokens / 'pneumonia' (not 'pneumoniae') need a right boundary
    return rx


_RULE_RX = {tag: re.compile(r"(?<![a-z0-9])(?:" + "|".join(_kw(k) for k in kws) + r")", re.I)
            for tag, kws in TAG_RULES.items()}


def keyword_tags(rec: dict, max_tags: int = 6) -> list:
    title = rec.get("title", "")
    body = rec.get("body", "") + " " + " ".join(rec.get("subcategories", [])) + " " + rec.get("theme", "")
    scores = {}
    for tag, rx in _RULE_RX.items():
        if TAG_SET and tag not in TAG_SET:
            continue
        s = 3 * len(rx.findall(title)) + min(len(rx.findall(body)), 6)
        if tag.startswith("region_"):
            # region from author countries / study setting — only count strong evidence
            s = s if s >= 2 else 0
        if s:
            scores[tag] = s
    ranked = sorted(scores.items(), key=lambda kv: -kv[1])
    return [t for t, s in ranked if s >= 2][:max_tags] or [t for t, _ in ranked[:2]]


# ══════════════════════════════════════════════════════════════════════════════
# TF-IDF SIMILARITY (pure python)
# ══════════════════════════════════════════════════════════════════════════════

_STOP = set("""a an and are as at be been by can could did do does for from had has have how in into is it its
may more most no not of on or our than that the their them then there these they this those through to was we were
what when where which while who will with within without would using use used based study studies patients patient
results methods background conclusions conclusion among between after before during total also however both each
including include included compared versus vs n p ci one two three per all other new""".split())


def _tokens(text: str) -> list:
    toks = re.findall(r"[a-z][a-z0-9\-]{2,}", (text or "").lower())
    return [t for t in toks if t not in _STOP]


class TfIdf:
    def __init__(self, docs: list):
        self.N = len(docs)
        df = Counter()
        for d in docs:
            df.update(set(_tokens(d)))
        self.idf = {t: math.log((1 + self.N) / (1 + c)) + 1 for t, c in df.items()}

    def vec(self, text: str) -> dict:
        tf = Counter(_tokens(text))
        v = {t: (1 + math.log(c)) * self.idf.get(t, math.log(1 + self.N) + 1) for t, c in tf.items()}
        norm = math.sqrt(sum(x * x for x in v.values())) or 1.0
        return {t: x / norm for t, x in v.items()}


def cosine(a: dict, b: dict) -> float:
    if len(a) > len(b):
        a, b = b, a
    return sum(x * b.get(t, 0.0) for t, x in a.items())


# ══════════════════════════════════════════════════════════════════════════════
# REPORTING CHECKLIST (local heuristics — prompts for the reviewer, not scores)
# ══════════════════════════════════════════════════════════════════════════════

DESIGNS = [
    ("RCT", r"\brandomi[sz]ed\b|\brct\b|randomly (?:assigned|allocated)|stepped[- ]wedge"),
    ("Systematic review / meta-analysis", r"systematic review|meta-analys"),
    ("Prospective", r"\bprospective(?:ly)?\b"),
    ("Retrospective", r"\bretrospective(?:ly)?\b"),
    ("Case-control", r"case[- ]control"),
    ("Cross-sectional", r"cross[- ]sectional|point[- ]prevalence"),
    ("Survey", r"\bsurvey\b|questionnaire"),
    ("Diagnostic accuracy", r"diagnostic accuracy|sensitivity and specificity|reference standard|index test"),
    ("Prediction model", r"machine[- ]learning|prediction model|predictive model|classifier|auroc|\bauc\b"),
    ("Simulation / modelling", r"simulation|mathematical model|markov|cost[- ]effectiveness"),
    ("Laboratory / in vitro", r"in vitro|isolates were|time[- ]kill|checkerboard|broth microdilution"),
    ("Case report / series", r"case report|case series|we (?:report|describe) (?:a|two|three) cases?"),
    ("Qualitative", r"qualitative|semi-structured interview|focus group|thematic analysis"),
]

_NUM = r"\d[\d,\.]*"
RX = {
    "sample_size": re.compile(r"\b[nN]\s*=\s*" + _NUM + r"|\b" + _NUM + r"\s+(?:patients|participants|isolates|"
                              r"samples|specimens|episodes|admissions|cases|children|adults|subjects|strains|"
                              r"cultures|encounters|records|respondents|hospitals|laboratories|images|plates|questions|vignettes|prompts|queries|scenarios)\b", re.I),
    "ci": re.compile(r"\b(?:95|90|99)\s?%\s?(?:CI|confidence interval)|\bCI\s*[:\[\(]?\s*" + _NUM, re.I),
    "p_value": re.compile(r"\bp\s*[<=>≤]\s*0?\.\d+", re.I),
    "effect": re.compile(r"\b(?:a?OR|a?HR|RR|IRR|AUROC|AUC|AUPRC|PPV|NPV|F1|kappa|accuracy|sensitivity|"
                         r"specificity|odds ratio|hazard ratio|relative risk|risk difference|mean difference)\b", re.I),
    "percent": re.compile(_NUM + r"\s?%"),
    "multicentre": re.compile(r"multi[- ]?cent(?:re|er)|multi[- ]?site|\b(?:\d+|two|three|four|five|six|seven|"
                              r"eight|nine|ten|several)\s+(?:hospitals|centres|centers|sites|countries|laboratories)\b|"
                              r"nationwide|multi[- ]?national|international", re.I),
    "single_centre": re.compile(r"single[- ]?(?:cent(?:re|er)|site|hospital|institution)|\bone (?:hospital|centre|center)\b|"
                                r"a tertiary(?:[- ]care)? (?:hospital|centre|center)", re.I),
    "ext_validation": re.compile(r"external(?:ly)? validat|temporal(?:ly)? validat|prospective(?:ly)? validat|"
                                 r"independent (?:test|validation) (?:set|cohort)|hold[- ]?out|"
                                 r"validation cohort", re.I),
    "internal_validation": re.compile(r"cross[- ]validat|bootstrap|train(?:ing)?[/ -](?:and )?test split|"
                                      r"internal validation|\d+[- ]fold", re.I),
    "pending": re.compile(r"(?:results|data|analysis|analyses) (?:will|are to) be (?:presented|available|analysed|analyzed)|"
                          r"\bwill be presented\b|\bongoing\b|\bin progress\b|\bpreliminary\b|\bto be completed\b|"
                          r"\bwill be (?:reported|shown|discussed)\b", re.I),
    "limitations": re.compile(r"\blimitation|\bhowever,|\bcaution|\bfurther (?:research|studies|work|validation)|"
                              r"\bneeds? (?:to be )?(?:confirm|validat)|\bwarrant|\b(?:are|is|remain) (?:needed|required)\b|"
                              r"\bmay\b|\bsuggest", re.I),
    "comparator": re.compile(r"compared (?:with|to)|versus|\bvs\.?\b|reference standard|gold standard|control group|"
                             r"standard of care|usual care|baseline|validat|concordance|agreement|benchmark|"
                             r"against (?:local |national |international )?(?:guideline|reference)", re.I),
}


def _section(rec, *names):
    for s in rec["sections"]:
        h = s["heading"].lower()
        if any(n in h for n in names):
            return s["text"]
    return ""


def checklist(rec: dict) -> dict:
    body = rec["body"]
    methods = _section(rec, "method")
    results = _section(rec, "result")
    concl = _section(rec, "conclu")
    heads = " ".join(s["heading"].lower() for s in rec["sections"])
    design_src = (methods + " " + rec.get("title", "")) if methods else body
    designs = [name for name, rx in DESIGNS if re.search(rx, design_src, re.I)]
    is_pred = "Prediction model" in designs
    flags = []

    def flag(level, text):
        flags.append({"level": level, "text": text})

    for need in ("background", "method", "result", "conclu"):
        if need not in heads:
            flag("warn", f"No {need.capitalize()} section found")
    if results and RX["pending"].search(results):
        flag("bad", "Results may be incomplete ('will be presented' / ongoing / preliminary)")
    if not RX["sample_size"].search(methods + " " + results):
        flag("warn", "No sample size (n=…) detected")
    n_num = len(RX["percent"].findall(results)) + len(re.findall(r"\b\d+(?:\.\d+)?\b", results))
    if results and n_num < 3:
        flag("warn", "Results contain few numbers")
    if results and not (RX["ci"].search(results) or RX["p_value"].search(results)):
        flag("info", "No confidence intervals or p-values in Results")
    if is_pred and not RX["ext_validation"].search(body):
        flag("warn", "Prediction model without external / temporal validation"
             + (" (internal validation only)" if RX["internal_validation"].search(body) else ""))
    if RX["single_centre"].search(body) and not RX["multicentre"].search(body):
        flag("info", "Single-centre study")
    if not RX["comparator"].search(methods + " " + results):
        flag("info", "No comparator / reference standard mentioned")
    if concl and not RX["limitations"].search(concl + " " + results):
        flag("info", "Conclusions do not acknowledge limitations / need for further work")
    if concl and len(concl.split()) < 15:
        flag("info", "Very short Conclusions")
    for it in rec.get("items", []):
        lab, val = it["label"].lower(), it["value"].lower()
        if ("previously" in lab or "published" in lab or "presented" in lab) and val.startswith("yes"):
            flag("warn", f"Declared previously presented / published: {it['value']}")
        if ("conflict" in lab or "coi" in lab) and val.startswith("yes"):
            flag("info", "Authors declare a conflict of interest")

    return {
        "designs": designs,
        "sample_size_hits": [m.group(0) for m in RX["sample_size"].finditer(methods + " " + results)][:4],
        "has_ci": bool(RX["ci"].search(results)),
        "has_p": bool(RX["p_value"].search(results)),
        "has_effect": bool(RX["effect"].search(results)),
        "multicentre": bool(RX["multicentre"].search(body)),
        "ext_validation": bool(RX["ext_validation"].search(body)),
        "word_count": len(body.split()),
        "n_figures": len(rec.get("figures", [])),
        "flags": flags,
    }


# ══════════════════════════════════════════════════════════════════════════════
# SCORING AGAINST THE HISTORICAL PROGRAMME + WITHIN BATCH
# ══════════════════════════════════════════════════════════════════════════════

def _hist_docs(sessions: list) -> list:
    docs = []
    for s in sessions:
        base = {"code": s.get("code", ""), "year": str(s.get("year", "")), "session": s.get("title", ""),
                "type": s.get("type", s.get("session_type", "")), "tags": s.get("tags", [])}
        if s.get("title"):
            docs.append(dict(base, kind="session", title=s.get("title", "")))
        for t in s.get("talks", []) or []:
            if t.get("title"):
                docs.append(dict(base, kind="talk", title=t["title"], speaker=t.get("speaker", "")))
    return docs


def score(abstracts: list, sessions: list):
    hist = _hist_docs(sessions)
    corpus = [h["title"] for h in hist] + [a["title"] + " " + a["body"] for a in abstracts]
    tf = TfIdf(corpus or [""])
    hvecs = [tf.vec(h["title"]) for h in hist]
    # weight title more than body for the abstract vector
    avecs = [tf.vec((a["title"] + " ") * 3 + a["body"]) for a in abstracts]

    years = sorted({h["year"] for h in hist if h["year"]})
    early = {y for y in years if y <= "2023"}
    late = {y for y in years if y >= "2024"}
    sess_tags = [(str(s.get("year", "")), set(s.get("tags", []))) for s in sessions]

    for a, av in zip(abstracts, avecs):
        sims = sorted(((cosine(av, hv), h) for hv, h in zip(hvecs, hist)), key=lambda x: -x[0])
        top = [(round(sc, 3), h) for sc, h in sims[:5] if sc > 0.05]
        a["similar_past"] = [dict(h, similarity=sc) for sc, h in top]
        a["score_novelty"] = round(1 - (top[0][0] if top else 0.0), 3) if hist else None

        at = set(a["tags"])
        if sess_tags and early and late:
            e = sum(1 for y, t in sess_tags if y in early and at & t) / max(1, sum(1 for y, _ in sess_tags if y in early))
            l = sum(1 for y, t in sess_tags if y in late and at & t) / max(1, sum(1 for y, _ in sess_tags if y in late))
            a["score_trend"] = round(max(-1.0, min(1.0, (l - e) * 2)), 3)
        else:
            a["score_trend"] = None

    # within-batch overlap
    for i, a in enumerate(abstracts):
        sims = []
        for j, b in enumerate(abstracts):
            if i != j:
                sims.append((round(cosine(avecs[i], avecs[j]), 3), b))
        sims.sort(key=lambda x: -x[0])
        a["similar_batch"] = [{"number": b["number"], "title": b["title"], "similarity": sc,
                               "shared_authors": sorted({x["last"] for x in a["authors"]} &
                                                        {x["last"] for x in b["authors"]} - {""})}
                              for sc, b in sims[:3] if sc > 0.15]
        top = a["similar_batch"][0] if a["similar_batch"] else None
        if top and (top["similarity"] >= 0.45 or (top["similarity"] >= 0.30 and top["shared_authors"])):
            a["checks"]["flags"].append({"level": "warn",
                                         "text": f"High overlap with abstract {top['number']} "
                                                 f"({int(top['similarity']*100)}%"
                                                 + (f", shared authors: {', '.join(top['shared_authors'])}" if top['shared_authors'] else "")
                                                 + ")"})
    return abstracts


# ══════════════════════════════════════════════════════════════════════════════
# OUTPUTS
# ══════════════════════════════════════════════════════════════════════════════

def build_excel(abstracts: list, path: Path):
    if not HAS_OPENPYXL:
        print("  openpyxl not installed — skipping Excel")
        return
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter
    from openpyxl.worksheet.datavalidation import DataValidation

    wb = Workbook()
    ws = wb.active
    ws.title = "Abstracts"
    base_cols = [("#", 8), ("Title", 60), ("Theme", 26), ("Requested type", 16), ("Design", 24), ("Tags", 36),
                 ("Words", 7), ("Figs", 5), ("Authors", 7), ("Countries", 20), ("Novelty (auto)", 9), ("Trend", 7),
                 ("Flags", 50), ("Closest past talk", 50)]
    crit_cols = [(f"{lab} ({int(w*100)}%)", 11) for _, lab, w, _ in CRITERIA]
    tail_cols = [("Weighted avg", 10), (f"Oral-eligible (≥{ORAL_THRESHOLD})", 11), ("Suggested type", 16),
                 ("Recommended to", 18), ("Comment", 50), ("Private notes", 40)]
    cols = base_cols + crit_cols + tail_cols
    hdr = PatternFill("solid", fgColor="1F4E79")
    yel = PatternFill("solid", fgColor="FFF2CC")
    for j, (name, w) in enumerate(cols, 1):
        c = ws.cell(row=1, column=j, value=name)
        c.font = Font(bold=True, color="FFFFFF"); c.fill = hdr
        c.alignment = Alignment(wrap_text=True, vertical="center")
        ws.column_dimensions[get_column_letter(j)].width = w
    c0 = len(base_cols) + 1                      # first criterion column
    cl = [get_column_letter(c0 + k) for k in range(len(CRITERIA))]
    avg_col = c0 + len(CRITERIA)
    avg_l = get_column_letter(avg_col)
    for i, a in enumerate(abstracts, 2):
        ck = a["checks"]
        past = a["similar_past"][0] if a["similar_past"] else None
        row = [a["number"], a["title"], a["theme"], a["type_requested"], "; ".join(ck["designs"]),
               "; ".join(t.split("_", 1)[-1] if "_" in t else t for t in a["tags"]),
               ck["word_count"], ck["n_figures"], a["n_authors"], ", ".join(a["countries"]),
               a["score_novelty"], a["score_trend"],
               "\n".join(f["text"] for f in ck["flags"]),
               f"{past['year']} {past['code']}: {past['title']} ({int(past['similarity']*100)}%)" if past else ""]
        row += [None] * len(CRITERIA)
        terms = "+".join(f"{w}*{l}{i}" for (_, _, w, _), l in zip(CRITERIA, cl))
        row += [f'=IF(COUNT({cl[0]}{i}:{cl[-1]}{i})={len(CRITERIA)},ROUND({terms},2),"")',
                f'=IF({avg_l}{i}="","",IF({avg_l}{i}>={ORAL_THRESHOLD},"yes","no"))',
                None, None, None, None]
        for j, v in enumerate(row, 1):
            c = ws.cell(row=i, column=j, value=v)
            c.alignment = Alignment(wrap_text=True, vertical="top")
            if c0 <= j < avg_col or j > avg_col + 1:
                c.fill = yel
    n = len(abstracts) + 1
    dv1 = DataValidation(type="whole", operator="between", formula1="0", formula2="6", allow_blank=True)
    dv2 = DataValidation(type="list", formula1='"' + ",".join(SUGGESTED_TYPES) + '"', allow_blank=True)
    ws.add_data_validation(dv1); ws.add_data_validation(dv2)
    dv1.add(f"{cl[0]}2:{cl[-1]}{n}")
    dv2.add(f"{get_column_letter(avg_col + 2)}2:{get_column_letter(avg_col + 2)}{n}")
    ws.freeze_panes = "C2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(cols))}{n}"

    ws2 = wb.create_sheet("Scoring guide")
    ws2.append(["Research abstracts scoring (0 = min, 6 = max)"])
    ws2.append(["Criterion", "Weight", "What to look for"])
    for _, lab, w, desc in CRITERIA:
        ws2.append([lab, f"{int(w*100)}%", desc])
    ws2.append([])
    ws2.append(["Weighted average", "", "Σ weight × score (as shown as 'Average' in Key4events)"])
    ws2.append(["Oral threshold", ORAL_THRESHOLD, "Weighted average needed to be considered for an oral presentation"])
    ws2.column_dimensions["A"].width = 28; ws2.column_dimensions["B"].width = 10; ws2.column_dimensions["C"].width = 90
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)
    print(f"  Excel     → {path}")


def copy_figures(abstracts: list, abstracts_root: Path, out_dir: Path) -> int:
    """Copy each abstract's figures into <out_dir>/abstract_figures/<number>/ so the
    review page works when served from data/output (stale copies are removed)."""
    import shutil
    dest_root = out_dir / FIG_SUBDIR
    if dest_root.exists():
        shutil.rmtree(dest_root)
    n = 0
    for a in abstracts:
        for f in a.get("figures", []):
            if not f.get("file"):
                continue
            src = abstracts_root / a["folder"] / f["file"]
            if src.is_file():
                dst = dest_root / a["folder"] / f["file"]
                dst.parent.mkdir(parents=True, exist_ok=True)
                shutil.copy2(src, dst)
                n += 1
    return n


def build_dashboard(abstracts: list, out_html: Path, n_hist: int):
    import build_abstract_review_html as _b
    data = {
        "abstracts": abstracts,
        "img_base": FIG_SUBDIR + "/",
        "score_scale": SCORE_SCALE,
        "types": SUGGESTED_TYPES,
        "criteria": CRITERIA,
        "oral_threshold": ORAL_THRESHOLD,
        "recommended_to": RECOMMENDED_TO,
        "tag_palette": TAG_PALETTE,
        "n_hist": n_hist,
        "store_key": STORE_KEY,
    }
    out_html.parent.mkdir(parents=True, exist_ok=True)
    out_html.write_text(_b.generate_html(data), encoding="utf-8")
    print(f"  Dashboard → {out_html}")


def _block_network():
    """Belt and braces: make any socket connection from this process fail."""
    import socket

    def _refuse(*_a, **_k):
        raise RuntimeError("abstract_reviewer.py is offline-only: network access is blocked")
    socket.socket.connect = _refuse
    socket.socket.connect_ex = _refuse
    socket.create_connection = _refuse
    socket.getaddrinfo = _refuse


def main():
    _block_network()
    ap = argparse.ArgumentParser(description="ESCMID abstract reviewer (local only, no API calls)",
                                 formatter_class=argparse.RawDescriptionHelpFormatter, epilog=__doc__)
    ap.add_argument("--abstracts", default=str(ABSTRACTS_DIR),
                    help=f"folder with one subfolder per abstract (default: {ABSTRACTS_DIR})")
    ap.add_argument("--sessions", default=str(SESSIONS_JSON), help="sessions_raw.json from escmid_analyser (optional)")
    ap.add_argument("--output-dir", default=str(OUTPUT_DIR), help=f"default: {OUTPUT_DIR}")
    args = ap.parse_args()

    root = Path(args.abstracts).expanduser()
    out = Path(args.output_dir).expanduser()
    if not root.is_dir():
        sys.exit(f"  ✗ abstracts folder not found: {root}\n"
                 f"    Link your downloaded abstracts there, e.g.:\n"
                 f'    ln -s "/path/to/abstract_reviewer_copilot" "{ABSTRACTS_DIR}"')
    print("=" * 58 + "\n ESCMID Abstract Reviewer (local only)\n" + "=" * 58)

    print(f"\n[1/4] Parsing abstracts in {root} …")
    abstracts = _pa.load_abstracts(root)
    if not abstracts:
        sys.exit(f"  ✗ no abstract folders found in {root}")
    warn = [a["number"] for a in abstracts if a["parse_warnings"]]
    print(f"  {len(abstracts)} abstracts parsed" + (f"; fallback text used for: {', '.join(warn)}" if warn else ""))

    print(f"\n[2/4] Loading historical programme …")
    sp = Path(args.sessions).expanduser()
    sessions = json.loads(sp.read_text()) if sp.exists() else []
    print(f"  {len(sessions)} historical sessions" + ("" if sessions else f" ({sp} not found — novelty/trend skipped)"))

    print(f"\n[3/4] Tagging, checklist, similarity …")
    for a in abstracts:
        a["tags"] = keyword_tags(a)
        a["checks"] = checklist(a)
    score(abstracts, sessions)
    nflag = sum(1 for a in abstracts for f in a["checks"]["flags"] if f["level"] in ("warn", "bad"))
    print(f"  {nflag} warnings raised across {len(abstracts)} abstracts")

    print(f"\n[4/4] Writing outputs to {out} …")
    out.mkdir(parents=True, exist_ok=True)
    (out / "abstracts_parsed.json").write_text(json.dumps(abstracts, indent=2, ensure_ascii=False))
    print(f"  JSON      → {out / 'abstracts_parsed.json'}")
    build_excel(abstracts, out / "Abstract_Review.xlsx")
    nfig = copy_figures(abstracts, root, out)
    print(f"  Figures   → {out / FIG_SUBDIR} ({nfig} files)")
    build_dashboard(abstracts, out / "Abstract_Review.html", len(sessions))

    print("\nDone. Open it with the copilot server:")
    print("  python copilot_server.py      → http://localhost:8080/")


if __name__ == "__main__":
    main()
