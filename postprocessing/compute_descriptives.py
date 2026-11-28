"""Descriptive results for the BMC manuscript (roadmap B7), computed from pipeline outputs.

Writes docs/BMC_Submission/Revision 1/Supporting_Material/descriptive_results.csv, one row
per reported number:
  - level "corpus": what the pipeline extracted from all 769 articles (unchanged by the
    scope filter; reproduces the Original Submission's Table 2 and country figures);
  - level "analysis set": the records that pass the instrument registry filter (the
    151 suicide screening/assessment instruments), next to the Original Submission value
    for the 194-tool scope where one exists.

The manuscript build (roadmap E0) reads its numbers from this file, so text and tables
cannot drift from the data.
"""
from paths import REV, SCREENING_XLSX, SUPP  # noqa: F401  (private folder or data/outputs)
import glob
import json
import sys
from collections import Counter

import pandas as pd

sys.path.insert(0, "postprocessing")
from extract_countries import extract_countries  # noqa: E402

SUPP = f"{SUPP}"
JOINED = f"{SUPP}/tool_kpi_joined.csv"
JOINED_ALL = f"{SUPP}/tool_kpi_joined_all_tools.csv"
RAW_MAP = f"{SUPP}/raw_to_canonical.json"
RANKING = f"{SUPP}/loinc_candidate_ranking.csv"
OUT = f"{SUPP}/descriptive_results.csv"
BLANK = ("", "nan", "unspecified_tool", "none")


def load_outputs() -> pd.DataFrame:
    files = glob.glob("test_results/Done/Batch-1/*.csv") + glob.glob("test_results/Done/Batch-2/*.csv")
    rows = []
    for f in files:
        d = pd.read_csv(f)
        ans = dict(zip(d["question"], d["answer"]))
        rows.append({
            "file": f,
            "doc_id": d["doc_id"].iloc[0],
            "no_tool_file": "no_tool_results" in f,
            "tool_name": str(ans.get("tool_name", "")).strip(),
            "location": str(ans.get("location", "")).strip(),
        })
    return pd.DataFrame(rows)


def per_article_counts(doc_ids: pd.Series, tools: pd.Series) -> pd.Series:
    return pd.DataFrame({"doc": doc_ids, "tool": tools}).groupby("doc").tool.nunique()


def country_stats(locations) -> tuple:
    values = [v for v in locations if v and v.lower() != "nan"]
    mentions = Counter()
    resolvable = 0
    for v in values:
        found = extract_countries(v)
        if found:
            resolvable += 1
            mentions.update(found)
    return len(values), resolvable, mentions


def main():
    out = []

    def add(level, metric, value, original=None, note=""):
        out.append({"level": level, "metric": metric, "value": value,
                    "original_submission": original, "note": note})

    # ---------------- corpus level (pipeline extraction, all articles)
    o = load_outputs()
    n_articles = o.doc_id.nunique()
    tool_files = o[~o.no_tool_file]
    named = tool_files[~tool_files.tool_name.str.lower().isin(BLANK)]
    per_doc = per_article_counts(named.doc_id, named.tool_name)
    add("corpus", "articles", n_articles, 769)
    add("corpus", "output_files", len(o), 1012)
    add("corpus", "no_tool_files", int(o.no_tool_file.sum()), 264)
    add("corpus", "tool_attempt_files", len(tool_files), 748)
    add("corpus", "tool_attempt_files_empty_or_unspecified", len(tool_files) - len(named), 48)
    add("corpus", "tool_attempt_files_named", len(named), 700)
    add("corpus", "articles_any_named_tool", len(per_doc), 459)
    add("corpus", "articles_zero_tools", n_articles - len(per_doc), 310)
    add("corpus", "articles_one_tool", int((per_doc == 1).sum()), 358)
    add("corpus", "articles_two_plus_tools", int((per_doc >= 2).sum()), 101)
    add("corpus", "max_tools_one_article", int(per_doc.max()), 15)
    n_loc, n_res, mentions = country_stats(o.location)
    add("corpus", "location_values", n_loc, 635,
        "Original text called these 635 'resolvable'; they are the non-empty values")
    add("corpus", "location_values_resolvable", n_res, None,
        "Values that resolve to at least one country; fix the wording in the manuscript")
    add("corpus", "distinct_countries", len(mentions), 76)
    add("corpus", "top5_countries_by_mentions",
        "; ".join(f"{c} ({k})" for c, k in mentions.most_common(5)),
        "United States (247); Australia (79); United Kingdom (78); China (73); "
        "Korea, Republic of (60)")

    # ---------------- tool-name resolution
    raw_map = json.load(open(RAW_MAP, encoding="utf-8"))
    mapped = named.tool_name.map(raw_map).dropna()
    add("resolution", "raw_tool_name_mentions", len(named), 700)
    add("resolution", "canonical_identities", mapped.nunique(), 261)
    all_tools = pd.read_csv(JOINED_ALL)
    add("resolution", "suicide_related_tools_original_scope", all_tools.canonical_tool_name.nunique(), 194)
    add("resolution", "records_original_scope", len(all_tools), 610)

    # ---------------- analysis set (registry filter)
    j = pd.read_csv(JOINED)
    tools = j.groupby(["canonical_tool_name", "scope"]).size().reset_index(name="frequency")
    scope_tools = tools.scope.value_counts()
    scope_records = j.scope.value_counts()
    spec, comp = "suicide-specific", "comprehensive mental health tool (suicide-related item/subscale)"
    add("analysis set", "instruments", len(tools), 194, "original = 194 suicide-related tools")
    add("analysis set", "instruments_suicide_specific", int(scope_tools.get(spec, 0)), 119)
    add("analysis set", "instruments_comprehensive", int(scope_tools.get(comp, 0)), 75)
    add("analysis set", "records", len(j), 610)
    add("analysis set", "records_suicide_specific", int(scope_records.get(spec, 0)), None)
    add("analysis set", "records_comprehensive", int(scope_records.get(comp, 0)), None)
    add("analysis set", "records_removed_by_scope_filter", len(all_tools) - len(j), None)
    add("analysis set", "tools_removed_or_merged_by_scope_filter",
        all_tools.canonical_tool_name.nunique() - len(tools), None)

    per_doc_i = j.groupby("doc_id").canonical_tool_name.nunique()
    per_doc_all = all_tools.groupby("doc_id").canonical_tool_name.nunique()
    add("analysis set", "articles_any_instrument", len(per_doc_i), 414)
    add("analysis set", "articles_any_instrument_pct_of_corpus",
        round(100 * len(per_doc_i) / n_articles, 1), round(100 * 414 / 769, 1))
    add("analysis set", "articles_zero_instruments", n_articles - len(per_doc_i), None)
    add("analysis set", "articles_lost_all_tools_to_scope_filter",
        len(set(per_doc_all.index) - set(per_doc_i.index)), None)
    add("analysis set", "articles_one_instrument", int((per_doc_i == 1).sum()), int((per_doc_all == 1).sum()))
    add("analysis set", "articles_two_plus_instruments", int((per_doc_i >= 2).sum()), int((per_doc_all >= 2).sum()))
    add("analysis set", "max_instruments_one_article", int(per_doc_i.max()), int(per_doc_all.max()))

    once = int((tools.frequency == 1).sum())
    twice = int((tools.frequency == 2).sum())
    add("analysis set", "instruments_appearing_once", once, int((all_tools.groupby("canonical_tool_name").size() == 1).sum()))
    add("analysis set", "instruments_appearing_once_or_twice", once + twice,
        int((all_tools.groupby("canonical_tool_name").size() <= 2).sum()))
    top3 = tools.sort_values("frequency", ascending=False).head(3)
    top3_all = all_tools.groupby("canonical_tool_name").size().sort_values(ascending=False).head(3)
    add("analysis set", "top3_instruments", "; ".join(f"{r.canonical_tool_name} ({r.frequency})" for r in top3.itertuples()),
        "; ".join(f"{n} ({k})" for n, k in top3_all.items()))
    add("analysis set", "top3_records", int(top3.frequency.sum()), int(top3_all.sum()))
    add("analysis set", "top3_share_pct", round(100 * top3.frequency.sum() / len(j), 1),
        round(100 * top3_all.sum() / len(all_tools), 1))

    _, _, m_i = country_stats(j.location.astype(str))
    add("analysis set", "distinct_countries_in_instrument_records", len(m_i), None)

    # ---------------- ranking
    r = pd.read_csv(RANKING)
    for tier in ("verified", "unresolved"):
        sel = r[r.candidate_tier == tier]
        add("ranking", f"{tier}_candidates",
            "; ".join(f"{x.canonical_tool_name} (rank {x.rank})" for x in sel.itertuples()), None)
    add("ranking", "top15_unverified",
        "; ".join(r.head(15)[r.head(15).already_in_loinc.isna()].canonical_tool_name), None)

    df = pd.DataFrame(out)
    df.to_csv(OUT, index=False, encoding="utf-8")
    # Corpus-level values must reproduce the Original Submission exactly.
    corpus = df[(df.level == "corpus") & df.original_submission.notna()]
    bad = corpus[corpus.value.astype(str) != corpus.original_submission.astype(str)]
    pd.set_option("display.width", 250, "display.max_colwidth", 120)
    print(df.to_string(index=False))
    print()
    print("Corpus-level mismatches vs Original Submission:", "none" if bad.empty else bad.metric.tolist())


if __name__ == "__main__":
    main()
