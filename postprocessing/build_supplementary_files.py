"""
Builds all five Additional files (XLSX, plus one CSV per data sheet) for the
BMC manuscript:
  - Additional file 1: the frozen instrument registry (153 suicide screening/assessment
    instruments in v1) with frequency, scope and the domain expert's justification/reference,
    plus a sheet recording what happened to every tool the pipeline extracted (retained,
    renamed, merged or removed, with the reason).
  - Additional file 2: the full composite-score LOINC-candidate ranking across all registry
    instruments, with the underlying per-criterion values and percentile ranks that feed the
    composite score -- not just the top-15 excerpt shown in Table 5 of the main text.
    Submitting the full ranking (not just the excerpt) lets a reader verify the ranking
    directly rather than trusting the main-text table alone.
"""
from paths import REV, SCREENING_XLSX, SUPP  # noqa: F401  (private folder or data/outputs)
import json

import pandas as pd

REGISTRY_CSV = "data/registry/instrument_registry_v1.csv"
REGISTRY_META = "data/registry/instrument_registry_v1.meta.json"
REGISTRY_CHANGES_CSV = "data/registry/registry_changes_v1.csv"
PRE_CLASSIFICATION_CSV = "data/registry/pre_classification_changes.csv"
RANKING_CSV = f"{SUPP}/loinc_candidate_ranking.csv"

OUT_DIR = f"{REV}"
OUT_FILE1 = f"{OUT_DIR}/Additional_file_1_Instrument_Registry.xlsx"
OUT_FILE2 = f"{OUT_DIR}/Additional_file_2_LOINC_Candidate_Ranking.xlsx"
# Editor comment 4: every Additional file is also supplied as CSV (one CSV per data sheet).
OUT_CSV_DIR = f"{OUT_DIR}/Additional_files_CSV"


RUN_COL = "Pipeline run | instrument filter"
FILTER_LABELS = {
    "gold | filtered (registry applied to both sides)": "development | after filter (applied to pipeline and reference)",
    "gold | raw (original reference)": "development | before filter",
}


def relabel(df):
    """Reader-facing labels for the 'variant' column: '<run> | filtered/raw' -> '<run> | after/before filter'."""
    def one(v):
        if v in FILTER_LABELS:
            return FILTER_LABELS[v]
        run, _, f = v.partition(" | ")
        return f"{run} | " + {"filtered": "after filter", "raw": "before filter"}[f]
    df["variant"] = df["variant"].map(one)
    return df


def write_csv(df: pd.DataFrame, name: str) -> None:
    import os
    os.makedirs(OUT_CSV_DIR, exist_ok=True)
    df.to_csv(f"{OUT_CSV_DIR}/{name}", index=False, encoding="utf-8-sig")


def build_additional_file_1():
    meta = json.loads(open(REGISTRY_META, encoding="utf-8").read())
    df = pd.read_csv(REGISTRY_CSV).sort_values("rank")
    n = len(df)
    df = df.rename(columns={
        "rank": "Rank (by Frequency)",
        "canonical_tool_name": "Canonical Tool Name",
        "scope": "Scope",
        "frequency": "Frequency",
        "justification_reference": "Justification / Reference",
    })

    changes = pd.read_csv(REGISTRY_CHANGES_CSV)
    changes = changes[changes.outcome != "retained"].copy()
    changes["removal_basis"] = changes["removal_basis"].fillna("").str.replace(
        r"; category PROPOSED, confirm at sign-off \(A4\)", "", regex=True)
    changes = changes.sort_values(["outcome", "removal_category", "pipeline_tool_name"])
    changes = changes[["pipeline_tool_name", "pipeline_frequency", "outcome",
                       "registry_tool_name", "removal_category", "reference_or_note"]]
    changes = changes.rename(columns={
        "pipeline_tool_name": "Tool Name (as extracted)",
        "pipeline_frequency": "Frequency",
        "outcome": "Outcome",
        "registry_tool_name": "Registry Name (renamed / merged into)",
        "removal_category": "Reason for Removal",
        "reference_or_note": "Reference / Note",
    })

    # Changes between the originally submitted tool list (210 tools) and instrument classification.
    pre = pd.read_csv(PRE_CLASSIFICATION_CSV).rename(columns={
        "original_submission_tool_name": "Tool Name (original submission)",
        "records": "Records", "outcome": "Outcome", "reason": "Reason"})
    pre_n_orig = (meta["pipeline_tools"]
                  + (pre.Outcome == "removed before instrument classification").sum()
                  + pre.Outcome.str.startswith("merged").sum() - (pre.Outcome == "added").sum())
    assert pre_n_orig == 210, pre_n_orig
    amend = "; amended " + meta["amendments"][-1]["date"] if meta.get("amendments") else ""

    readme = pd.DataFrame({
        "Sheet / Column": [
            "Instruments", "  Rank (by Frequency)", "  Canonical Tool Name", "  Scope",
            "  Frequency", "  Justification / Reference",
            "Removed, Merged, Renamed",
            "Before Classification",
        ],
        "Description": [
            f"The {n} suicide screening and/or assessment instruments identified in the "
            f"769-article corpus and retained for analysis (registry {meta['version']}, "
            f"{meta['date']}{amend}).",
            f"Rank among the {n} instruments, ordered by frequency (descending).",
            "The human-verified canonical name for the instrument, after two-stage resolution "
            "of raw tool-name mentions (see Methods, Tool-name resolution methodology).",
            "\"suicide-specific\" or \"comprehensive mental health tool (suicide-related "
            "item/subscale)\", as classified by the domain expert.",
            "Number of article-instrument records for this instrument across the corpus.",
            "Primary source supporting the instrument's classification as a suicide "
            "screening/assessment instrument.",
            f"Every other tool name the pipeline extracted and resolved "
            f"({len(changes)} in total), with its outcome: renamed (spelling "
            f"corrected), merged (counted under another instrument), or removed as not a "
            f"suicide screening/assessment instrument, with the reason.",
            f"How the {pre_n_orig} suicide-related tools of the original submission became the "
            f"{meta['pipeline_tools']} tools that the domain expert classified: "
            f"{(pre.Outcome == 'removed before instrument classification').sum()} removed in a review by the "
            f"authors ({pre.loc[pre.Outcome == 'removed before instrument classification', 'Records'].sum()} records; "
            f"each removal confirmed by the domain expert), "
            f"{pre.Outcome.str.startswith('merged').sum()} merged into an existing entry, "
            f"{pre.Outcome.str.startswith('one record reassigned').sum()} record reassigned to another "
            f"instrument, and {(pre.Outcome == 'added').sum()} added that had been coded as unclear.",
        ],
    })

    with pd.ExcelWriter(OUT_FILE1, engine="openpyxl") as writer:
        readme.to_excel(writer, sheet_name="README", index=False)
        df.to_excel(writer, sheet_name="Instruments", index=False)
        changes.to_excel(writer, sheet_name="Removed, Merged, Renamed", index=False)
        pre.to_excel(writer, sheet_name="Before Classification", index=False)
    write_csv(df, "Additional_file_1_Instruments.csv")
    write_csv(changes, "Additional_file_1_Removed_Merged_Renamed.csv")
    write_csv(pre, "Additional_file_1_Before_Classification.csv")
    print(f"Wrote {OUT_FILE1} ({n} instruments; {len(changes)} renamed/merged/removed)")


def build_additional_file_2():
    df = pd.read_csv(RANKING_CSV)

    column_order = [
        "rank", "canonical_tool_name", "scope", "frequency", "geographic_breadth",
        "setting_breadth", "condition_breadth", "population_total", "population_median",
        "studies_with_population_data", "composite_score", "already_in_loinc",
        "open_access", "candidate_tier", "loinc_verification_note", "loinc_checked",
        "pct_frequency", "pct_geographic", "pct_setting", "pct_population",
        "pct_condition", "pct_scope", "countries", "settings",
    ]
    df = df[column_order]

    rename_map = {
        "rank": "Rank", "canonical_tool_name": "Canonical Tool Name", "scope": "Scope",
        "frequency": "Frequency", "geographic_breadth": "Geographic Breadth (# countries)",
        "setting_breadth": "Setting Breadth (# categories)",
        "condition_breadth": "Condition Breadth (# conditions)",
        "population_total": "Population Coverage (total participants)",
        "population_median": "Population Coverage (median per study)",
        "studies_with_population_data": "# Studies with Population Data",
        "composite_score": "Composite Score",
        "already_in_loinc": "Already in LOINC? (verified, top-ranked tools only)",
        "open_access": "Open Access Status (verified, top-ranked tools only)",
        "candidate_tier": "LOINC Candidate Tier (verified / unresolved)",
        "loinc_verification_note": "LOINC/Open-Access Verification Note",
        "loinc_checked": "LOINC Version / Date Checked",
        "pct_frequency": "Percentile Rank: Frequency",
        "pct_geographic": "Percentile Rank: Geographic Breadth",
        "pct_setting": "Percentile Rank: Setting Breadth",
        "pct_population": "Percentile Rank: Population Coverage",
        "pct_condition": "Percentile Rank: Condition Breadth",
        "pct_scope": "Percentile Rank: Suicide-Specificity",
        "countries": "Countries (semicolon-separated)",
        "settings": "Care Settings (semicolon-separated)",
    }
    df = df.rename(columns=rename_map)
    n = len(df)

    readme = pd.DataFrame({
        "Section": [
            "Overview", "", "Composite score", "", "LOINC/open-access verification", "",
            "Candidate tier",
        ],
        "Notes": [
            f"Full statistical ranking of all {n} suicide screening/assessment instruments "
            "retained from the 769-article corpus (see manuscript Methods, Statistical ranking of LOINC "
            "candidates), not just the top-15 excerpt shown in the main text (Table 7).",
            "",
            "Composite Score = the unweighted mean of six percentile-rank columns "
            "(Frequency, Geographic Breadth, Setting Breadth, Population Coverage, "
            f"Condition Breadth, Suicide-Specificity), each computed across all {n} instruments. "
            "Equal weighting was pre-specified and not tuned to favor any tool. Tied raw values "
            "share the average percentile rank; instruments with identical composite scores share "
            "a rank and are listed alphabetically.",
            "",
            "\"Already in LOINC?\" and \"Open Access Status\" were verified by hand "
            "against loinc.org and each instrument's publisher/copyright holder for the "
            "top-ranked tools only (see manuscript Methods and Future Work); most rows "
            "are blank, meaning not independently checked for this analysis -- a blank "
            "cell is neither a confirmation nor an exclusion.",
            "",
            "\"verified\" = confirmed absent from LOINC and confirmed freely available. "
            "\"unresolved\" = confirmed absent from LOINC and no commercial publisher identified, "
            "but open availability could not be confirmed either way; not proposed as a candidate. "
            "Blank = not checked.",
        ],
    })

    with pd.ExcelWriter(OUT_FILE2, engine="openpyxl") as writer:
        readme.to_excel(writer, sheet_name="README", index=False)
        df.to_excel(writer, sheet_name="Full Ranking", index=False)
    write_csv(df, "Additional_file_2_LOINC_Candidate_Ranking.csv")
    print(f"Wrote {OUT_FILE2} ({len(df)} instruments)")


# ===================================================================== Additional files 3-5
SUPP = f"{SUPP}"
OUT_FILE3 = f"{OUT_DIR}/Additional_file_3_Inter-rater_Reliability.xlsx"
OUT_FILE4 = f"{OUT_DIR}/Additional_file_4_Held-out_Validation.xlsx"
OUT_FILE5 = f"{OUT_DIR}/Additional_file_5_Ranking_Sensitivity.xlsx"
GOLD_RUN = "gold_results_rev1"
HELDOUT_RUN = "heldout_results"
FIELD_ORDER = ["studies_tool", "tool_name", "tool_type", "clinical_setting", "demographics_summary",
               "location", "duration_value", "duration_text", "population_size", "population_text",
               "medical_conditions", "outcome_summary"]
SUMMARY_COLS = {"field": "Field", "method": "Comparison method", "n_agree": "Articles agreeing",
                "n_compared": "Articles compared", "pct_agree": "% agreement",
                "cohen_kappa": "Cohen's kappa", "kappa_95ci": "Kappa 95% CI (bootstrap)",
                "gwet_ac1": "Gwet's AC1", "ac1_95ci": "AC1 95% CI (bootstrap)",
                "mean_jaccard": "Mean Jaccard", "semantic_mean": "Mean semantic similarity",
                "chance_baseline_mean": "Chance baseline (mean)",
                "n_above_baseline_p95": "Articles above chance p95"}


def _clean(df: pd.DataFrame) -> pd.DataFrame:
    """Strip characters Excel cannot store (control characters in extracted article text)."""
    from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
    out = df.copy()
    for c in out.columns:
        if out[c].dtype == object:
            out[c] = out[c].map(lambda v: ILLEGAL_CHARACTERS_RE.sub("", v) if isinstance(v, str) else v)
    return out


def write_workbook(path: str, prefix: str, readme_rows, sheets: dict) -> None:
    """README + data sheets to XLSX, and one CSV per data sheet (editor comment 4)."""
    readme = pd.DataFrame(readme_rows, columns=["Sheet / Item", "Description"])
    with pd.ExcelWriter(path, engine="openpyxl") as xw:
        readme.to_excel(xw, sheet_name="README", index=False)
        for name, df in sheets.items():
            _clean(df).to_excel(xw, sheet_name=name[:31], index=False)
    for name, df in sheets.items():
        write_csv(_clean(df), f"{prefix}_{name.replace(' ', '_').replace('-', '_')}.csv")
    print(f"Wrote {path} ({', '.join(f'{k}: {len(v)}' for k, v in sheets.items())})")


def _ragas_rows(folder: str, set_label: str) -> pd.DataFrame:
    import glob
    frames = [pd.read_csv(f) for f in sorted(glob.glob(f"{folder}/*_RAW.csv"))]
    d = pd.concat(frames, ignore_index=True)
    d.insert(0, "Set", set_label)
    return d.rename(columns={"doc_id": "Article", "user_input": "Field", "GenAI_answer": "Pipeline answer",
                             "faithfulness": "Faithfulness", "answer_relevancy": "Answer relevancy",
                             "context_recall": "Context recall"})


def build_additional_file_3():
    gold_sum = pd.read_csv(f"{SUPP}/gold_agreement_summary.csv")
    gold_sum = gold_sum[gold_sum.stage == gold_sum.stage.iloc[-1]].drop(columns="stage")
    gold_det = pd.read_csv(f"{SUPP}/gold_agreement_detail.csv")
    gold_det = gold_det[gold_det.stage == gold_det.stage.iloc[-1]].drop(columns="stage")
    ho_sum = pd.read_csv(f"{SUPP}/heldout_agreement_summary.csv")
    ho_det = pd.read_csv(f"{SUPP}/heldout_agreement_detail.csv")
    corr = pd.read_csv("gold_data/gold_adjudication_log.csv")

    def summ(df):
        cols = [c for c in SUMMARY_COLS if c in df.columns]
        return df[cols].rename(columns=SUMMARY_COLS)

    def det(df, a, b, la, lb):
        cols = {"doc_id": "Article", "field": "Field", a: la, b: lb, "method": "Comparison method",
                "score": "Score", "agree": "Agree", "detail": "Detail",
                "semantic_similarity": "Semantic similarity"}
        return df[list(cols)].rename(columns=cols)

    readme = [
        ("Purpose", "Inter-rater reliability of the two reference sets used to evaluate the extraction "
                    "pipeline (manuscript: Results, Development-set performance and Held-out validation)."),
        ("Development set", "Annotator 1 (the consensus of two domain experts; individual annotations not "
                            "retained) vs Annotator 2 (KSm), 20 articles. Annotator 1's two confirmed recording "
                            "errors (sheet Dev Corrections) are applied."),
        ("Held-out set", "Held-out Annotators A (GD) and B (HA), 30 articles, annotated independently."),
        ("Methods", "studies_tool and tool_type: exact agreement, Cohen's kappa and Gwet's AC1 with 95% "
                    "bootstrap CIs (5,000 resamples over articles). tool_name: abbreviation Jaccard >= 0.5 "
                    "(semantic similarity above the chance 95th percentile when neither answer gives an "
                    "abbreviation). location: identical country sets. population_size: within 5%. "
                    "duration_value: within 10% or 1 month. Free-text fields: cosine similarity of "
                    "all-MiniLM-L6-v2 sentence embeddings; chance baseline = each article's answer paired "
                    "with every other article's answer."),
        ("Dev Summary / Held-out Summary", "One row per field."),
        ("Dev Detail / Held-out Detail", "One row per article and field, with both answers."),
        ("Dev Corrections", "The two Annotator 1 entries corrected after Annotator 1 confirmed them as "
                            "recording errors."),
    ]
    write_workbook(OUT_FILE3, "Additional_file_3", readme, {
        "Dev Summary": summ(gold_sum),
        "Held-out Summary": summ(ho_sum),
        "Dev Detail": det(gold_det, "annotator1", "annotator2", "Annotator 1", "Annotator 2"),
        "Held-out Detail": det(ho_det, "annotator_A", "annotator_B", "Annotator A", "Annotator B"),
        "Dev Corrections": corr.rename(columns={"doc_id": "Article", "field": "Field",
                                                "annotator1_original": "Annotator 1 (original)",
                                                "annotator2_original": "Annotator 2",
                                                "adjudicated_value": "Corrected value",
                                                "resolution": "Resolution", "decided_by": "Decided by",
                                                "date": "Date", "note": "Note"}),
    })


def build_additional_file_4():
    sample = pd.read_csv("gold_data/heldout/heldout_sample.csv")
    sample = sample.rename(columns={"heldout_id": "Article", "title": "Title", "tool_stratum": "Tools extracted (stratum)",
                                    "review": "Review article", "stratum": "Stratum"})
    corpus = pd.read_csv("data/corpus/corpus_articles.csv", keep_default_na=False)
    corpus["stem"] = corpus.pdf_file.str.replace(r"^.*/", "", regex=True).str.replace(r"\.pdf$", "", regex=True)
    pmc = dict(zip(corpus.stem, corpus.pmcid))
    doi = dict(zip(corpus.stem, corpus.doi))
    stems = pd.read_csv("gold_data/heldout/heldout_sample.csv").source_pdf.str.replace(r"^.*/", "", regex=True).str.replace(r"\.pdf$", "", regex=True)
    sample["PMCID"] = [pmc.get(s, "") for s in stems]
    sample["DOI (if no PMCID)"] = [("" if pmc.get(s) else doi.get(s, "")) for s in stems]
    sample = sample[["Article", "Title", "PMCID", "DOI (if no PMCID)", "Tools extracted (stratum)", "Review article", "Stratum"]]
    ref = json.load(open("gold_data/heldout/heldout_reference_adjudicated.json", encoding="utf-8"))
    ref_long = pd.DataFrame([(d, f, ref[d][f]) for d in sorted(ref) for f in FIELD_ORDER],
                            columns=["Article", "Field", "Adjudicated reference"])
    log = pd.read_csv("gold_data/heldout/heldout_adjudication_log.csv").rename(columns={
        "doc_id": "Article", "field": "Field", "tier": "Tier", "annotator_A": "Annotator A",
        "annotator_B": "Annotator B", "basis": "Basis", "recommendation_source": "Recommendation source",
        "resolution": "Resolution", "final_value": "Final value", "decided_by": "Decided by",
        "date": "Date", "adjudicator_note": "Adjudicator note"})
    log["Recommendation source"] = log["Recommendation source"].replace(
        "AI-prepared (evidence quoted from article)", "evidence quoted from article")
    acc = relabel(pd.read_csv(f"{SUPP}/heldout_eval_field_accuracy.csv"))
    acc = acc[[c for c in ["variant"] + list(SUMMARY_COLS) if c in acc.columns]].rename(
        columns={"variant": RUN_COL, **SUMMARY_COLS})
    cond = relabel(pd.read_csv(f"{SUPP}/heldout_eval_field_accuracy_conditional.csv")).rename(columns={
        "variant": RUN_COL, "field": "Field",
        "articles_both_yes": "Articles where both identify an instrument", "n_agree": "Articles agreeing",
        "n_compared": "Articles compared", "pct_agree": "% agreement", "semantic_mean": "Mean semantic similarity"})
    dev = relabel(pd.read_csv(f"{SUPP}/heldout_eval_gold_field_accuracy.csv"))
    dev = dev[[c for c in ["variant"] + list(SUMMARY_COLS) if c in dev.columns]].rename(
        columns={"variant": "Development set | instrument filter", **SUMMARY_COLS})
    conf = relabel(pd.read_csv(f"{SUPP}/heldout_eval_studies_tool_confusion.csv")).rename(columns={
        "variant": RUN_COL, "subset": "Articles", "n": "n", "tp": "True positive",
        "fn": "False negative", "fp": "False positive", "tn": "True negative", "accuracy": "Accuracy",
        "sensitivity": "Sensitivity", "specificity": "Specificity"})
    stab = relabel(pd.read_csv(f"{SUPP}/heldout_eval_stability.csv"))
    stab = stab[[c for c in ["variant"] + list(SUMMARY_COLS) if c in stab.columns]].rename(
        columns={"variant": "Comparison | instrument filter", **SUMMARY_COLS})
    tools = pd.read_csv(f"{SUPP}/heldout_eval_tool_extraction.csv").rename(columns={
        "run": "Pipeline run", "doc_id": "Article", "extracted_tool": "Extracted tool",
        "registry_instrument": "Registry instrument (if in scope)", "in_scope": "In scope",
        "reference_studies_tool": "Reference: studies an instrument",
        "reference_tool_name": "Reference: tool name", "matches_reference": "Matches reference"})
    ragas = pd.concat([_ragas_rows(GOLD_RUN, "Development"), _ragas_rows(HELDOUT_RUN, "Held-out")],
                      ignore_index=True)
    devho = pd.read_csv(f"{SUPP}/heldout_eval_dev_vs_heldout.csv").rename(columns={"measure": "Measure"})
    readme = [
        ("Purpose", "Independent held-out validation of the extraction pipeline (manuscript: Methods, "
                    "Evaluation: held-out validation set; Results, Held-out validation)."),
        ("Sample", f"{len(sample)} articles drawn at random (stratified; seed 20261126) from 749 of the 769 "
                   "corpus articles: the 20 development articles that are part of the corpus were excluded."),
        ("Reference", "Annotated independently by Held-out Annotators A (GD) and B (HA); disagreements "
                      "adjudicated by KSa, who reviewed page-quoted evidence from each article and made every "
                      "decision (sheet Adjudication Log)."),
        (RUN_COL, "Before the '|', which pipeline run is compared with the reference: 'rerun' = the "
                  "pipeline rerun on the 30 PDFs for this evaluation; 'original' = the same articles' "
                  "outputs from the original corpus run. After the '|': 'after filter' = only tools in the "
                  "instrument registry count (the method used for all results in the manuscript); "
                  "'before filter' = the extraction as produced, before the instrument filter. On the "
                  "development set, 'after filter' applies the filter to both the pipeline and the reference."),
        ("Field Agreement", "Agreement of the pipeline with the adjudicated reference, by field (same methods "
                            "as Additional file 3)."),
        ("Field Agreement Both Yes", "Restricted to articles that both the reference and the pipeline identify "
                                     "as studying an instrument (the pipeline extracts no descriptive fields "
                                     "otherwise)."),
        ("Dev Field Agreement", "The same comparison on the development set (corrected Annotator 1 "
                                "reference), raw and with the instrument filter applied to both sides."),
        ("Studies-tool Confusion", "Whether an article studies an instrument: confusion matrix, with and "
                                   "without the 8 articles both annotators flagged as borderline."),
        ("Run-to-run Stability", "Agreement between the original corpus outputs and the rerun."),
        ("Instrument Extraction", "Every tool the pipeline extracted from the 30 articles, whether it is in "
                                  "scope, and whether it matches an instrument named in the reference."),
        ("RAGAS Scores", "Per-row RAGAS scores for the development set (rerun against the corrected "
                         "reference) and the held-out set."),
        ("Dev vs Held-out", "Summary comparison of the two sets."),
    ]
    write_workbook(OUT_FILE4, "Additional_file_4", readme, {
        "Sample": sample, "Reference": ref_long, "Adjudication Log": log,
        "Field Agreement": acc, "Field Agreement Both Yes": cond, "Dev Field Agreement": dev,
        "Studies-tool Confusion": conf, "Run-to-run Stability": stab,
        "Instrument Extraction": tools, "RAGAS Scores": ragas, "Dev vs Held-out": devho,
    })


def build_additional_file_5():
    import io
    raw = open(f"{SUPP}/ranking_sensitivity_scenarios.csv", encoding="utf-8").read()
    block = []
    for line in raw.splitlines():
        if not line.strip(" ,\r﻿"):
            break
        block.append(line)
    scen = pd.read_csv(io.StringIO("\n".join(block)))
    ranks = pd.read_csv(f"{SUPP}/ranking_sensitivity_scenario_ranks.csv")
    rand = pd.read_csv(f"{SUPP}/ranking_sensitivity_random.csv").drop(columns="focus", errors="ignore")
    pm = pd.read_csv(f"{SUPP}/ranking_passing_mention_sensitivity.csv")
    # The manuscript calls the equal-weight ranking the "main" ranking; this file calls it "base".
    scen = scen.replace({"Published ranking": "Base ranking"}, regex=True)
    readme = [
        ("Purpose", "Tests how far the composite LOINC-candidate ranking (Additional file 2) depends on the "
                    "choice of criteria, on equal weighting, and on instruments mentioned only in passing "
                    "(manuscript: Methods and Results, Statistical ranking of LOINC candidates)."),
        ("Base", "Six criteria, each percentile-ranked across the 153 instruments and averaged with equal "
                 "weights; recomputed and checked against Additional file 2."),
        ("Scenario Summary", "Leave-one-criterion-out and four alternative weightings (rationale given per "
                             "row), plus 10,000 random weightings (Dirichlet(1,...,1), seed 20261127): rank "
                             "correlation with the base ranking, top-15 retention, top verified candidate."),
        ("Scenario Ranks", "Each instrument's rank under every fixed scenario."),
        ("Random Weights", "Each instrument's rank distribution across the 10,000 random weightings "
                           "(median, 5th-95th percentile, % of draws in the top 5/10/15)."),
        ("Passing Mentions", "1,000 rankings after randomly removing records at the rate at which the "
                             "pipeline extracted instruments mentioned only in passing on the held-out set "
                             "(original run and rerun rates)."),
        ("Review Articles", "Each instrument's rank when geographic breadth is counted from primary studies "
                            "only, and when review-article records are left out of every criterion (review "
                            "articles identified from the title). Summary in Review Articles Summary."),
    ]
    rev = pd.read_csv(f"{SUPP}/ranking_review_sensitivity.csv").rename(columns={"rank_published": "rank_base"})
    rev_sum = pd.read_csv(f"{SUPP}/ranking_review_sensitivity_summary.csv").rename(columns={
        "spearman_vs_published": "spearman_vs_base", "published_top15_retained": "base_top15_retained_in_top15"})
    write_workbook(OUT_FILE5, "Additional_file_5", readme, {
        "Scenario Summary": scen, "Scenario Ranks": ranks, "Random Weights": rand, "Passing Mentions": pm,
        "Review Articles": rev, "Review Articles Summary": rev_sum,
    })


if __name__ == "__main__":
    build_additional_file_1()
    build_additional_file_2()
    build_additional_file_3()
    build_additional_file_4()
    build_additional_file_5()
