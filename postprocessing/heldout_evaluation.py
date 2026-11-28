"""Held-out validation of the extraction pipeline (roadmap C13-C16).

Reference: gold_data/heldout/heldout_reference_adjudicated.json (30 articles, adjudicated
from Held-out Annotators A and B).

Pipeline outputs compared with it:
  - rerun    : this revision's run of the pipeline on the 30 PDFs (heldout_results/*_RAW.csv)
  - original : the same articles' outputs from the original 770-article corpus run
               (test_results/Done/Batch-*/), i.e. the data behind the published analysis

Each output is scored twice:
  - filtered : after the instrument-registry scope filter (the published method). Tools
               not in the registry are dropped; an article left with no instrument becomes
               studies_tool = no, tool_name/tool_type = N/A.
  - raw      : the pipeline's extraction as is

Field agreement uses exactly the methods of the inter-rater analysis (gold_agreement.analyse),
so pipeline-vs-reference figures are directly comparable with annotator-vs-annotator ones.

C13  field accuracy (4 variants) + studies_tool confusion matrix + sensitivity analysis
     without the 8 articles both annotators flagged as borderline
C14  run-to-run stability: original vs rerun
C15  tool-level extraction: instruments the pipeline extracted vs the reference
     ("mentioned in passing" = extracted, in-scope, but not a tool the article uses)
C16  development (20 gold) vs held-out (30) summary table

Outputs: docs/BMC_Submission/Revision 1/Supporting_Material/heldout_eval_*.csv and
docs/BMC_Submission/Revision 1/HeldOut_Validation_Summary.md
"""
from paths import REV, SCREENING_XLSX, SUPP  # noqa: F401  (private folder or data/outputs)
import difflib
import glob
import json
import os
import re
import sys

import numpy as np
import pandas as pd

sys.path.insert(0, "postprocessing")
from build_instrument_registry import key as registry_key  # noqa: E402
from build_raw_to_canonical_map import load_targets, match_raw_to_targets  # noqa: E402
from gold_agreement import EMBED_MODEL, FIELDS, abbreviations, analyse, is_na  # noqa: E402

REF = "gold_data/heldout/heldout_reference_adjudicated.json"
SAMPLE = "gold_data/heldout/heldout_sample.csv"
RERUN_DIR = "heldout_results"
CORPUS_GLOB = "test_results/Done/Batch-*/*.csv"
RAW_MAP = f"{SUPP}/raw_to_canonical.json"
CHANGES = "data/registry/registry_changes_v1.csv"
# Corrected Annotator 1 reference (Gold07/Gold08 studies_tool fixed); RAGAS was rerun against it.
GOLD_REF = "gold_data/gold_examples_annotator1_revised.json"
GOLD_RESULTS = "gold_results_rev1"
OUT = f"{SUPP}"
OUT_MD = f"{REV}/HeldOut_Validation_Summary.md"
BORDERLINE = ["HO01", "HO12", "HO15", "HO16", "HO19", "HO24", "HO27", "HO30"]
METRICS = ["faithfulness", "answer_relevancy", "context_recall"]
ATOMIC = ["studies_tool", "duration_value"]  # excluded for the "descriptive" faithfulness, as in the manuscript
NA = "N/A"


# ------------------------------------------------------------------ registry mapping
class ToolMapper:
    """Raw extracted tool name -> registry instrument name (None if out of scope/unmatched)."""

    def __init__(self):
        self.raw_map = json.load(open(RAW_MAP, encoding="utf-8"))
        self.targets = load_targets()
        chg = pd.read_csv(CHANGES)
        self.outcome = {registry_key(r.pipeline_tool_name): r for r in chg.itertuples()}
        self.cache = {}
        # For finding registry instruments inside free text (reference answers): each
        # instrument's abbreviation(s) and its full name without the parenthesis.
        reg = pd.read_csv("data/registry/instrument_registry_v1.csv").canonical_tool_name
        self.reg_abbr, self.reg_names = {}, {}
        for n in reg:
            for a in abbreviations(n):
                if len(a) >= 3:
                    self.reg_abbr.setdefault(a, n)
            full = re.sub(r"\s*\(.*?\)\s*", " ", n).strip().lower()
            if len(full) >= 12:
                self.reg_names[full] = n

    def instruments_in_text(self, text):
        """Registry instruments named anywhere in a free-text answer."""
        if is_na(text):
            return set()
        found = set()
        t = str(text)
        for a in abbreviations(t):
            if a in self.reg_abbr:
                found.add(self.reg_abbr[a])
        # bare abbreviations outside parentheses, e.g. "CES-D; SBQ-R"
        for tok in re.findall(r"[A-Z][A-Za-z0-9\-]{1,12}", t):
            a = re.sub(r"[^A-Z0-9]", "", tok.upper())
            if sum(c.isupper() for c in tok) >= 2 and a in self.reg_abbr:
                found.add(self.reg_abbr[a])
        tl = re.sub(r"[–—]", "-", t.lower())
        for full, n in self.reg_names.items():
            if full in tl:
                found.add(n)
        for seg in re.split(r";|—| - ", t):
            if seg.strip() and len(seg) < 150:
                r = self.registry(seg.strip())
                if r:
                    found.add(r)
        return found

    def canonical(self, raw):
        raw = str(raw).strip()
        if raw in self.raw_map:
            return self.raw_map[raw]
        if raw not in self.cache:
            m, _ = match_raw_to_targets([raw], self.targets)
            self.cache[raw] = m.get(raw)
        return self.cache[raw]

    def registry(self, raw):
        c = self.canonical(raw)
        if c is None:
            return None
        o = self.outcome.get(registry_key(c))
        if o is None or o.outcome == "removed":
            return None
        return o.registry_tool_name


# ------------------------------------------------------------------ loading outputs
def tools_from_rows(rows):
    """[(field, answer)] in output order -> list of per-tool dicts (a new tool starts at
    each studies_tool row)."""
    tools, cur = [], None
    for f, a in rows:
        if f == "studies_tool" or cur is None:
            cur = {}
            tools.append(cur)
        cur[f] = "" if pd.isna(a) else str(a).strip()
    return tools


def load_rerun(doc):
    d = pd.read_csv(os.path.join(RERUN_DIR, f"{doc.lower()}_RAW.csv"))
    return tools_from_rows(zip(d.user_input, d.GenAI_answer))


def load_gold_run(doc):
    d = pd.read_csv(os.path.join(GOLD_RESULTS, f"{doc.lower()}_RAW.csv"))
    return tools_from_rows(zip(d.user_input, d.GenAI_answer))


_CORPUS = None


def load_corpus(stem):
    global _CORPUS
    if _CORPUS is None:
        _CORPUS = {}
        for f in glob.glob(CORPUS_GLOB):
            d = pd.read_csv(f)
            _CORPUS.setdefault(d.doc_id.iloc[0], []).append((f, d))
    tools = []
    for f, d in sorted(_CORPUS[stem], key=lambda x: x[0]):
        rec = {q: ("" if pd.isna(a) else str(a).strip()) for q, a in zip(d.question, d.answer)}
        if "no_tool_results" in f:
            rec["studies_tool"] = "no"
        tools.append(rec)
    return tools


def collapse(tools):
    """Per-tool records -> one article-level answer per field."""
    out = {}
    named = [t for t in tools if not is_na(t.get("tool_name", "")) and t.get("tool_name", "").lower() not in ("unspecified_tool",)]
    out["studies_tool"] = "yes" if any(t.get("studies_tool", "").lower() == "yes" for t in tools) else "no"
    names = list(dict.fromkeys(t["tool_name"] for t in named))
    out["tool_name"] = "; ".join(names) if names else NA
    types = list(dict.fromkeys(t["tool_type"] for t in named if t.get("tool_type") and not is_na(t["tool_type"])))
    out["tool_type"] = "; ".join(types) if types else NA
    for f in FIELDS:
        if f in out:
            continue
        vals = [t.get(f) for t in tools if t.get(f) and not is_na(t.get(f))]
        out[f] = vals[0] if vals else NA
    # The pipeline reports duration_value as a bare number of DAYS (answer_normalizer.
    # _extract_duration_days); the comparison code reads bare numbers as months, so label the unit.
    if re.fullmatch(r"\d+(\.\d+)?", out["duration_value"]):
        out["duration_value"] = f"{out['duration_value']} days"
    return out


def apply_filter(tools, mapper):
    kept = []
    for t in tools:
        name = t.get("tool_name", "")
        if t.get("studies_tool", "").lower() == "yes" and name and mapper.registry(name):
            kept.append(t)
    if kept:
        return kept
    base = dict(tools[0]) if tools else {}
    base.update(studies_tool="no", tool_name=NA, tool_type=NA)
    return [base]


def reference_filtered(ref, mapper):
    """Apply the registry to a reference set (used for the gold set, whose reference predates
    the narrow scope): reference tools not in the registry are dropped."""
    out = {}
    for doc, r in ref.items():
        r = dict(r)
        inscope = mapper.instruments_in_text(r["tool_name"])
        if r["studies_tool"].lower() == "yes" and not inscope:
            r.update(studies_tool="no", tool_name=NA, tool_type=NA)
        out[doc] = r
    return out


# ------------------------------------------------------------------ scoring
def summarise(detail, summary, variant):
    s = summary.copy()
    s.insert(0, "variant", variant)
    return s


def confusion(ref, pipe, docs):
    tp = sum(ref[d]["studies_tool"] == "yes" and pipe[d]["studies_tool"] == "yes" for d in docs)
    fn = sum(ref[d]["studies_tool"] == "yes" and pipe[d]["studies_tool"] == "no" for d in docs)
    fp = sum(ref[d]["studies_tool"] == "no" and pipe[d]["studies_tool"] == "yes" for d in docs)
    tn = sum(ref[d]["studies_tool"] == "no" and pipe[d]["studies_tool"] == "no" for d in docs)
    sens = tp / (tp + fn) if tp + fn else np.nan
    spec = tn / (tn + fp) if tn + fp else np.nan
    return {"n": len(docs), "tp": tp, "fn": fn, "fp": fp, "tn": tn,
            "accuracy": round((tp + tn) / len(docs), 3), "sensitivity": round(sens, 3),
            "specificity": round(spec, 3)}


def ref_instruments(text, mapper):
    """Registry instruments named in a reference tool_name answer, plus its abbreviations."""
    if is_na(text):
        return set(), set()
    return mapper.instruments_in_text(text), abbreviations(text)


def tool_matches_reference(raw, reg_name, ref_reg, ref_abbr, ref_text):
    if reg_name and reg_name in ref_reg:
        return True
    if abbreviations(raw) & ref_abbr:
        return True
    if reg_name and abbreviations(reg_name) & ref_abbr:
        return True
    r = difflib.SequenceMatcher(None, raw.lower(), str(ref_text).lower()).find_longest_match(
        0, len(raw), 0, len(str(ref_text)))
    return r.size >= max(12, int(0.6 * len(raw)))


def conditional_summary(detail_path=f"{OUT}/heldout_eval_field_detail.csv",
                        out_path=f"{OUT}/heldout_eval_field_accuracy_conditional.csv"):
    """Field agreement restricted to articles where BOTH the reference and the pipeline say
    studies_tool = yes. The pipeline stops after studies_tool = no (orchestrator short-circuit)
    and extracts no descriptive fields, so unconditional scores mix extraction quality with
    scope decisions; this view isolates extraction quality."""
    d = pd.read_csv(detail_path, keep_default_na=False, na_values=[""])
    rows = []
    for variant, g in d.groupby("variant", sort=False):
        st = g[g.field == "studies_tool"].set_index("doc_id")
        both = st[(st.reference.str.lower() == "yes") & (st.pipeline.str.lower() == "yes")].index
        gg = g[g.doc_id.isin(both)]
        for f in FIELDS:
            if f == "studies_tool":
                continue
            x = gg[gg.field == f]
            agree = x.agree.dropna().map(lambda v: str(v) == "True")
            sem = pd.to_numeric(x.get("semantic_similarity"), errors="coerce").dropna()
            rows.append({"variant": variant, "field": f, "articles_both_yes": len(both),
                         "n_agree": int(agree.sum()) if len(agree) else None,
                         "n_compared": len(agree) if len(agree) else None,
                         "pct_agree": round(100 * agree.mean(), 1) if len(agree) else None,
                         "semantic_mean": round(sem.mean(), 3) if len(sem) else None})
    out = pd.DataFrame(rows)
    out.to_csv(out_path, index=False, encoding="utf-8")
    return out


def main():
    os.environ.setdefault("HF_HUB_OFFLINE", "1")
    from sentence_transformers import SentenceTransformer
    model = SentenceTransformer(EMBED_MODEL)
    mapper = ToolMapper()

    ref = json.load(open(REF, encoding="utf-8"))
    sample = pd.read_csv(SAMPLE).set_index("heldout_id")
    docs = sorted(ref)
    stems = {d: os.path.splitext(os.path.basename(sample.loc[d, "source_pdf"]))[0] for d in docs}

    tools = {"rerun": {d: load_rerun(d) for d in docs},
             "original": {d: load_corpus(stems[d]) for d in docs}}
    sets = {}
    for run in ("rerun", "original"):
        sets[f"{run} | filtered"] = {d: collapse(apply_filter(tools[run][d], mapper)) for d in docs}
        sets[f"{run} | raw"] = {d: collapse(tools[run][d]) for d in docs}

    # ---------------- C13 field accuracy
    summaries, details, conf = [], [], []
    for variant, pipe in sets.items():
        det, summ = analyse(ref, pipe, model, labels=("reference", "pipeline"))
        det.insert(0, "variant", variant)
        details.append(det)
        summaries.append(summarise(det, summ, variant))
        c = confusion(ref, pipe, docs)
        c.update(variant=variant, subset="all 30")
        conf.append(c)
        keep = [d for d in docs if d not in BORDERLINE]
        c = confusion(ref, pipe, keep)
        c.update(variant=variant, subset="excluding 8 borderline")
        conf.append(c)
    acc = pd.concat(summaries, ignore_index=True)
    acc.to_csv(f"{OUT}/heldout_eval_field_accuracy.csv", index=False, encoding="utf-8")
    pd.concat(details, ignore_index=True).to_csv(f"{OUT}/heldout_eval_field_detail.csv", index=False, encoding="utf-8")
    conditional_summary()
    conf = pd.DataFrame(conf)[["variant", "subset", "n", "tp", "fn", "fp", "tn", "accuracy", "sensitivity", "specificity"]]
    conf.to_csv(f"{OUT}/heldout_eval_studies_tool_confusion.csv", index=False, encoding="utf-8")

    # ---------------- C14 stability (original vs rerun)
    stab = []
    for kind in ("raw", "filtered"):
        det, summ = analyse(sets[f"original | {kind}"], sets[f"rerun | {kind}"], model,
                            labels=("original_run", "rerun"))
        summ.insert(0, "variant", f"original vs rerun | {kind}")
        stab.append(summ)
    stab = pd.concat(stab, ignore_index=True)
    stab.to_csv(f"{OUT}/heldout_eval_stability.csv", index=False, encoding="utf-8")

    # ---------------- C15 tool-level extraction vs reference
    rows = []
    for run in ("original", "rerun"):
        for d in docs:
            ref_reg, ref_abbr = ref_instruments(ref[d]["tool_name"], mapper)
            ref_uses = ref[d]["studies_tool"] == "yes"
            for t in tools[run][d]:
                raw = t.get("tool_name", "")
                if t.get("studies_tool", "").lower() != "yes" or is_na(raw) or raw.lower() == "unspecified_tool":
                    continue
                reg = mapper.registry(raw)
                match = ref_uses and tool_matches_reference(raw, reg, ref_reg, ref_abbr, ref[d]["tool_name"])
                rows.append({"run": run, "doc_id": d, "extracted_tool": raw, "registry_instrument": reg,
                             "in_scope": reg is not None, "reference_studies_tool": ref[d]["studies_tool"],
                             "reference_tool_name": ref[d]["tool_name"], "matches_reference": match})
    tl = pd.DataFrame(rows)
    tl.to_csv(f"{OUT}/heldout_eval_tool_extraction.csv", index=False, encoding="utf-8")
    tool_summary = []
    for run in ("original", "rerun"):
        x = tl[tl.run == run]
        ins = x[x.in_scope]
        tool_summary.append({
            "run": run,
            "extracted_tool_records": len(x),
            "in_scope_records": len(ins),
            "in_scope_matching_reference": int(ins.matches_reference.sum()),
            "in_scope_not_in_reference": int((~ins.matches_reference).sum()),
            "pct_in_scope_not_in_reference": round(100 * (~ins.matches_reference).mean(), 1) if len(ins) else None,
            "in_scope_records_in_reference_no_articles": int((ins.reference_studies_tool == "no").sum()),
        })
    # recall: reference registry instruments found by the pipeline (after filter)
    for ts in tool_summary:
        run = ts["run"]
        found = total = 0
        for d in docs:
            ref_reg, _ = ref_instruments(ref[d]["tool_name"], mapper)
            if ref[d]["studies_tool"] != "yes":
                continue
            got = {mapper.registry(t.get("tool_name", "")) for t in tools[run][d]} - {None}
            total += len(ref_reg)
            found += len(ref_reg & got)
        ts["reference_registry_instruments"] = total
        ts["found_by_pipeline"] = found
    tool_summary = pd.DataFrame(tool_summary)
    tool_summary.to_csv(f"{OUT}/heldout_eval_tool_summary.csv", index=False, encoding="utf-8")

    # ---------------- C16 development vs held-out
    gold_ref = json.load(open(GOLD_REF, encoding="utf-8"))
    gdocs = sorted(gold_ref)
    gold_tools = {d: load_gold_run(d) for d in gdocs}
    gold_raw = {d: collapse(gold_tools[d]) for d in gdocs}
    gold_filt = {d: collapse(apply_filter(gold_tools[d], mapper)) for d in gdocs}
    gold_ref_f = reference_filtered(gold_ref, mapper)
    _, g_raw = analyse(gold_ref, gold_raw, model, labels=("reference", "pipeline"))
    _, g_filt = analyse(gold_ref_f, gold_filt, model, labels=("reference", "pipeline"))

    def ragas(folder, pattern):
        d = pd.concat([pd.read_csv(f) for f in glob.glob(os.path.join(folder, pattern))])
        desc = d[~d.user_input.isin(ATOMIC)]
        return {"documents": d.doc_id.nunique(), "measurements": int(d[METRICS].notna().sum().sum()),
                "faithfulness": round(d.faithfulness.mean(), 3),
                "faithfulness_descriptive": round(desc.faithfulness.mean(), 3),
                "answer_relevancy": round(d.answer_relevancy.mean(), 3),
                "context_recall": round(d.context_recall.mean(), 3)}

    rg, rh = ragas(GOLD_RESULTS, "*_RAW.csv"), ragas(RERUN_DIR, "*_RAW.csv")
    comp = [{"measure": k, "development (20 gold)": rg[k], "held-out (30)": rh[k]} for k in rg]
    h_filt = acc[acc.variant == "rerun | filtered"].set_index("field")
    for f in ["studies_tool", "tool_name", "tool_type", "location", "duration_value", "population_size"]:
        comp.append({"measure": f"agreement: {f} (filtered)",
                     "development (20 gold)": f"{int(g_filt.set_index('field').loc[f, 'n_agree'])}/{int(g_filt.set_index('field').loc[f, 'n_compared'])}",
                     "held-out (30)": f"{int(h_filt.loc[f, 'n_agree'])}/{int(h_filt.loc[f, 'n_compared'])}"})
    for f in ["clinical_setting", "demographics_summary", "duration_text", "population_text",
              "medical_conditions", "outcome_summary"]:
        comp.append({"measure": f"semantic similarity: {f} (mean; above chance p95)",
                     "development (20 gold)": f"{g_filt.set_index('field').loc[f, 'semantic_mean']:.2f}; {int(g_filt.set_index('field').loc[f, 'n_above_baseline_p95'])}/20",
                     "held-out (30)": f"{h_filt.loc[f, 'semantic_mean']:.2f}; {int(h_filt.loc[f, 'n_above_baseline_p95'])}/30"})
    comp = pd.DataFrame(comp)
    comp.to_csv(f"{OUT}/heldout_eval_dev_vs_heldout.csv", index=False, encoding="utf-8")
    g_raw.insert(0, "variant", "gold | raw (original reference)")
    g_filt.insert(0, "variant", "gold | filtered (registry applied to both sides)")
    pd.concat([g_raw, g_filt]).to_csv(f"{OUT}/heldout_eval_gold_field_accuracy.csv", index=False, encoding="utf-8")

    # ---------------- print
    pd.set_option("display.width", 250, "display.max_columns", 30, "display.max_colwidth", 60)
    cols = ["variant", "field", "n_agree", "n_compared", "pct_agree", "cohen_kappa", "gwet_ac1",
            "semantic_mean", "chance_baseline_p95", "n_above_baseline_p95"]
    print(acc[cols].to_string(index=False))
    print(conf.to_string(index=False))
    print(stab[cols].to_string(index=False))
    print(tool_summary.to_string(index=False))
    print(comp.to_string(index=False))


if __name__ == "__main__":
    main()
