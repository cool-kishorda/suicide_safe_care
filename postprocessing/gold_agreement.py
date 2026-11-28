"""
Inter-rater reliability of the gold-standard reference for the 20 gold articles:
  - set 1: gold_data/gold_examples_annotator1.json - the reference standard, produced by consensus
           of the two original domain experts (their individual annotations are not available).
           This ORIGINAL file is what the RAGAS evaluation uses, unchanged.
  - set 2: gold_data/gold_examples_annotator2.json - Annotator 2, an independent expert who
           annotated the same 20 articles without seeing set 1.
Exactly two annotation sets are compared, so two-rater statistics (Cohen's kappa, Gwet's AC1) apply.

Reported reliability figures compare set 2 with set 1 REVISED: set 1 plus the corrections that
annotator 1 confirmed as their own recording errors (gold_adjudication_log.csv rows with
resolution == 'clarification', decided_by == 'annotator 1'), written to
gold_examples_annotator1_revised.json. Figures for the original set 1 are kept in the summary and
detail files (stage column) for transparency.

Each of the 12 KPI fields is compared with a method suited to its type:
  - studies_tool                 : categorical (yes/no) -> % agreement and Cohen's kappa
  - tool_type                    : mapped to a category (screening / assessment / prediction /
                                   combinations / not applicable / other) by keyword, then % agreement
                                   and Cohen's kappa. The mapping is written to the detail CSV so it
                                   can be checked by hand.
  - tool_name                    : tool abbreviations (text in parentheses) compared as sets
                                   (Jaccard), plus semantic similarity
  - location                     : countries extracted with extract_countries.py, compared as sets
  - population_size              : integer N; exact match and within 5%
  - duration_value               : converted to months; within 10% (or 1 month)
  - all free-text fields         : cosine similarity of sentence embeddings (all-MiniLM-L6-v2, run
                                   locally). Because a raw cosine score has no natural scale, each
                                   field also gets a chance baseline: set-1 answer for article i
                                   vs. set-2 answers for every other article j != i.

Outputs (Revision 1 supporting material):
  gold_agreement_detail.csv  - one row per article x field
  gold_agreement_summary.csv - one row per field
"""
from paths import REV, SCREENING_XLSX, SUPP  # noqa: F401  (private folder or data/outputs)
import copy
import json
import os
import re

import numpy as np
import pandas as pd
from sklearn.metrics import cohen_kappa_score

from extract_countries import extract_countries

SET1 = "gold_data/gold_examples_annotator1.json"
SET2 = "gold_data/gold_examples_annotator2.json"
ADJ_LOG = "gold_data/gold_adjudication_log.csv"
SET1_REVISED = "gold_data/gold_examples_annotator1_revised.json"
OUT_DIR = f"{SUPP}"
OUT_DETAIL = os.path.join(OUT_DIR, "gold_agreement_detail.csv")
OUT_SUMMARY = os.path.join(OUT_DIR, "gold_agreement_summary.csv")
OUT_IRR = os.path.join(OUT_DIR, "gold_interrater_reliability.csv")
EMBED_MODEL = "sentence-transformers/all-MiniLM-L6-v2"

FIELDS = ["studies_tool", "tool_name", "tool_type", "clinical_setting", "demographics_summary",
          "location", "duration_value", "duration_text", "population_size", "population_text",
          "medical_conditions", "outcome_summary"]
TEXT_FIELDS = ["tool_name", "tool_type", "clinical_setting", "demographics_summary", "location",
               "duration_text", "population_text", "medical_conditions", "outcome_summary"]


def is_na(v: str) -> bool:
    v = str(v).strip().lower()
    return v.startswith(("n/a", "not applicable", "none", "not reported", "not explicitly reported",
                         "not stated", "unknown")) or v in ("", "nan")


# ---------------------------------------------------------------- categorical
def tool_type_category(v: str) -> str:
    v = str(v).strip()
    if is_na(v):
        return "not applicable"
    pats = (("screening", r"screen"), ("assessment", r"assess"), ("prediction", r"predict"))
    # If the answer opens with a label ("screening (...)", "screening and prediction (...)"), the
    # label decides and the qualifier in parentheses is ignored. Otherwise (e.g. "Scoping review
    # synthesizing screening tools ... and assessment tools") the whole answer is scanned.
    head = v.split("(")[0].lower()
    first = re.split(r"[\s,]+", head.strip())[0] if head.strip() else ""
    text = head if any(re.match(p, first) for _, p in pats) else v.lower()
    found = [k for k, p in pats if re.search(p, text)]
    return " + ".join(found) if found else "other"


def kappa(a, b):
    if len(set(a) | set(b)) < 2:
        return float("nan")
    return cohen_kappa_score(a, b)


# ---------------------------------------------------------------- numeric
def parse_int(v):
    m = re.search(r"\d[\d,]*", str(v))
    return int(m.group(0).replace(",", "")) if m else None


UNIT_MONTHS = {"day": 1 / 30.44, "week": 7 / 30.44, "month": 1.0, "year": 12.0}


def parse_months(v):
    """(months, assumed_unit) from text like '15 months', '~27 Years 4 Months', '45 days'.
    A bare number ('69') is read as months (the annotators' convention) and flagged. Note: the
    pipeline's own duration_value is a bare number of DAYS; heldout_evaluation.py labels it
    '<n> days' before comparing. Anything else unparseable -> (None, False)."""
    s = str(v).lower().strip()
    if is_na(s):
        return None, False
    total, hit = 0.0, False
    for num, unit in re.findall(r"(\d+(?:\.\d+)?)\s*(day|week|month|year)s?", s):
        total += float(num) * UNIT_MONTHS[unit]
        hit = True
    if hit:
        return round(total, 2), False
    if re.fullmatch(r"~?\s*\d+(\.\d+)?", s):
        return float(s.lstrip("~ ")), True
    return None, False


# ---------------------------------------------------------------- tool names
def abbreviations(v: str) -> set:
    """Tool abbreviations given in parentheses, e.g. 'Columbia-... Scale (C-SSRS screener)' -> {'CSSRS'}.
    Only the first word of each parenthesised item is considered, and it must look like an
    abbreviation (at least two capitals, mostly upper-case), so subscale or country names such as
    'Vigilance' or 'Nepal' are not picked up."""
    out = set()
    for inner in re.findall(r"\(([^)]*)\)", str(v)):
        for item in re.split(r"[;,]| and ", inner):
            words = item.strip().split()
            if not words:
                continue
            tok = words[0]
            letters = [c for c in tok if c.isalpha()]
            caps = sum(c.isupper() for c in letters)
            if caps >= 2 and caps / len(letters) >= 0.6 and len(tok) <= 15:
                out.add(re.sub(r"[^A-Z0-9]", "", tok.upper()))
    return {a for a in out if a}


def jaccard(a: set, b: set):
    if not a and not b:
        return float("nan")
    return len(a & b) / len(a | b)


def gwet_ac1(a, b):
    """Gwet's AC1 for two raters; stable when one category dominates (where kappa collapses)."""
    cats = sorted(set(a) | set(b))
    if len(cats) < 2:
        return float("nan")
    n = len(a)
    po = sum(x == y for x, y in zip(a, b)) / n
    pi = [(a.count(c) + b.count(c)) / (2 * n) for c in cats]
    pe = sum(p * (1 - p) for p in pi) / (len(cats) - 1)
    return (po - pe) / (1 - pe)


def bootstrap_ci(a, b, stat, n_boot=5000, seed=42):
    """95% percentile bootstrap CI over articles."""
    rng = np.random.default_rng(seed)
    a, b = np.array(a, dtype=object), np.array(b, dtype=object)
    vals = []
    for _ in range(n_boot):
        idx = rng.integers(0, len(a), len(a))
        v = stat(list(a[idx]), list(b[idx]))
        if not np.isnan(v):
            vals.append(v)
    return (round(float(np.percentile(vals, 2.5)), 3), round(float(np.percentile(vals, 97.5)), 3))


def apply_clarifications(s1):
    """Set 1 with the annotator's own confirmed corrections applied (resolution == 'clarification'
    and decided_by == 'annotator 1' in the adjudication log). Consensus decisions are NOT applied:
    those are adjudication, not inter-annotator agreement."""
    s1c = copy.deepcopy(s1)
    applied = []
    if os.path.exists(ADJ_LOG):
        log = pd.read_csv(ADJ_LOG, dtype=str)
        for _, r in log.iterrows():
            if r["resolution"] == "clarification" and r["decided_by"] == "annotator 1":
                assert str(s1c[r["doc_id"]][r["field"]]) == r["annotator1_original"], r.to_dict()
                s1c[r["doc_id"]][r["field"]] = r["adjudicated_value"]
                applied.append(f"{r['doc_id']}.{r['field']}")
    return s1c, applied


# ---------------------------------------------------------------- analysis
def analyse(s1, s2, model, labels=("annotator1", "annotator2")):
    """Compare two annotation sets {article_id: {field: answer}}. Reused for the held-out set
    (heldout_agreement.py, labels A/B) and for pipeline-vs-reference scoring."""
    ids = sorted(s1)
    assert ids == sorted(s2), "the two sets cover different articles"

    rows = []
    summary = []

    # free-text similarity with chance baseline
    sims, baselines = {}, {}
    for f in TEXT_FIELDS:
        a = model.encode([str(s1[g][f]) for g in ids], normalize_embeddings=True)
        b = model.encode([str(s2[g][f]) for g in ids], normalize_embeddings=True)
        m = a @ b.T
        sims[f] = np.diag(m)
        baselines[f] = m[~np.eye(len(ids), dtype=bool)]

    # studies_tool
    st1 = [str(s1[g]["studies_tool"]).strip().lower() for g in ids]
    st2 = [str(s2[g]["studies_tool"]).strip().lower() for g in ids]
    # tool_type
    tt1 = [tool_type_category(s1[g]["tool_type"]) for g in ids]
    tt2 = [tool_type_category(s2[g]["tool_type"]) for g in ids]

    for i, g in enumerate(ids):
        for f in FIELDS:
            v1, v2 = s1[g][f], s2[g][f]
            r = {"doc_id": g, "field": f, labels[0]: v1, labels[1]: v2,
                 "method": "", "score": None, "agree": None, "detail": ""}
            if f == "studies_tool":
                r.update(method="exact (yes/no)", agree=st1[i] == st2[i], score=float(st1[i] == st2[i]))
            elif f == "tool_type":
                r.update(method="category", agree=tt1[i] == tt2[i], score=float(tt1[i] == tt2[i]),
                         detail=f"{tt1[i]} | {tt2[i]}")
            elif f == "tool_name":
                if is_na(v1) and is_na(v2):
                    r.update(method="both N/A", agree=True, score=1.0)
                elif is_na(v1) != is_na(v2):
                    r.update(method="one N/A", agree=False, score=0.0,
                             detail="one annotator named a tool, the other N/A")
                else:
                    a1, a2 = abbreviations(v1), abbreviations(v2)
                    j = jaccard(a1, a2)
                    if np.isnan(j):
                        # no abbreviations on either side: semantic similarity above the chance p95
                        p95 = np.percentile(baselines[f], 95)
                        r.update(method="semantic > chance p95 (no abbreviations)",
                                 score=float(sims[f][i]), agree=bool(sims[f][i] > p95),
                                 detail=f"similarity {sims[f][i]:.3f} vs chance p95 {p95:.3f}")
                    else:
                        r.update(method="abbreviation Jaccard", score=j, agree=j >= 0.5,
                                 detail=f"{sorted(a1)} | {sorted(a2)}")
            elif f == "location":
                c1, c2 = extract_countries(str(v1)), extract_countries(str(v2))
                j = jaccard(c1, c2)
                r.update(method="country-set Jaccard", score=j,
                         agree=None if np.isnan(j) else c1 == c2,
                         detail=f"{sorted(c1)} | {sorted(c2)}")
            elif f == "population_size":
                n1, n2 = parse_int(v1), parse_int(v2)
                if n1 is None or n2 is None:
                    r.update(method="integer N", detail=f"unparsed: {n1} | {n2}")
                else:
                    rel = abs(n1 - n2) / max(n1, n2) if max(n1, n2) else 0.0
                    r.update(method="integer N (within 5%)", score=1 - rel, agree=rel <= 0.05,
                             detail=f"{n1} | {n2}" + (" (exact)" if n1 == n2 else ""))
            elif f == "duration_value":
                (m1, bare1), (m2, bare2) = parse_months(v1), parse_months(v2)
                note = " (bare number read as months)" if bare1 or bare2 else ""
                if is_na(v1) and is_na(v2):
                    r.update(method="both N/A", agree=True, score=1.0)
                elif is_na(v1) != is_na(v2):
                    r.update(method="one N/A", agree=False, score=0.0,
                             detail="one annotator gave a duration, the other N/A")
                elif m1 is None or m2 is None:
                    r.update(method="months", detail=f"unparsed: {v1!r} | {v2!r}")
                else:
                    diff = abs(m1 - m2)
                    ok = diff <= max(1.0, 0.10 * max(m1, m2))
                    r.update(method="months (within 10% or 1 month)", agree=ok,
                             score=1 - diff / max(m1, m2) if max(m1, m2) else 1.0,
                             detail=f"{m1} | {m2} months{note}")
            if f in TEXT_FIELDS:
                r["semantic_similarity"] = round(float(sims[f][i]), 3)
                if f not in ("tool_name", "tool_type", "location"):
                    r["method"] = "semantic similarity"
                    r["score"] = r["semantic_similarity"]
            rows.append(r)

    detail = pd.DataFrame(rows)

    for f in FIELDS:
        d = detail[detail.field == f]
        rec = {"field": f, "method": d["method"].mode().iat[0] if len(d) else ""}
        judged = d["agree"].dropna()
        rec["n_compared"] = len(judged)
        rec["n_agree"] = int(judged.sum()) if len(judged) else None
        rec["pct_agree"] = round(100 * judged.mean(), 1) if len(judged) else None
        rec["n_not_comparable"] = int(d["agree"].isna().sum())
        if f in ("studies_tool", "tool_type"):
            x, y = (st1, st2) if f == "studies_tool" else (tt1, tt2)
            rec["cohen_kappa"] = round(kappa(x, y), 3)
            rec["kappa_95ci"] = bootstrap_ci(x, y, kappa)
            rec["gwet_ac1"] = round(gwet_ac1(x, y), 3)
            rec["ac1_95ci"] = bootstrap_ci(x, y, gwet_ac1)
        if f in ("tool_name", "location"):
            rec["mean_jaccard"] = round(float(d["score"].astype(float).mean()), 3)
        if f in TEXT_FIELDS:
            rec["semantic_mean"] = round(float(np.mean(sims[f])), 3)
            rec["semantic_median"] = round(float(np.median(sims[f])), 3)
            rec["semantic_min"] = round(float(np.min(sims[f])), 3)
            rec["chance_baseline_mean"] = round(float(np.mean(baselines[f])), 3)
            rec["chance_baseline_p95"] = round(float(np.percentile(baselines[f], 95)), 3)
            rec["n_above_baseline_p95"] = int((sims[f] > np.percentile(baselines[f], 95)).sum())
        summary.append(rec)

    return detail, pd.DataFrame(summary)


# ---------------------------------------------------------------- main
def main():
    s1 = json.load(open(SET1, encoding="utf-8"))
    s2 = json.load(open(SET2, encoding="utf-8"))
    s1c, applied = apply_clarifications(s1)

    from sentence_transformers import SentenceTransformer
    model = SentenceTransformer(EMBED_MODEL)

    details, summaries = [], []
    stages = [("original", s1)]
    if applied:
        stages.append(("after annotator-1 clarifications", s1c))
    for stage, s in stages:
        d, sm = analyse(s, s2, model)
        d.insert(0, "stage", stage)
        sm.insert(0, "stage", stage)
        details.append(d)
        summaries.append(sm)
    detail = pd.concat(details, ignore_index=True)
    summary = pd.concat(summaries, ignore_index=True)

    os.makedirs(OUT_DIR, exist_ok=True)
    detail.to_csv(OUT_DETAIL, index=False, encoding="utf-8")
    summary.to_csv(OUT_SUMMARY, index=False, encoding="utf-8")

    # The revised set 1 used for the reported reliability figures, written out explicitly so it can
    # be inspected. RAGAS evaluation keeps using the ORIGINAL set 1 (SET1) - see evaluator.py.
    with open(SET1_REVISED, "w", encoding="utf-8") as fh:
        json.dump(s1c, fh, ensure_ascii=False, indent=2)
    report = summary[summary.stage == stages[-1][0]]
    irr = report[["field", "method", "n_agree", "n_compared", "pct_agree", "cohen_kappa",
                  "kappa_95ci", "gwet_ac1", "ac1_95ci", "mean_jaccard", "semantic_mean",
                  "chance_baseline_mean", "n_above_baseline_p95"]]
    irr.to_csv(OUT_IRR, index=False, encoding="utf-8")
    print(f"Wrote {SET1_REVISED}\nWrote {OUT_IRR} (stage: {stages[-1][0]})")

    pd.set_option("display.width", 250)
    pd.set_option("display.max_columns", 30)
    cols = ["stage", "field", "n_agree", "n_compared", "pct_agree", "cohen_kappa", "kappa_95ci",
            "gwet_ac1", "ac1_95ci", "mean_jaccard", "semantic_mean", "chance_baseline_mean",
            "n_above_baseline_p95"]
    print("Clarifications applied:", applied or "none")
    print(summary[cols].to_string(index=False))
    print(f"\nWrote {OUT_DETAIL}\nWrote {OUT_SUMMARY}")


if __name__ == "__main__":
    main()
