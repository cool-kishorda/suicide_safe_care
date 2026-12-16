"""Sensitivity of the LOINC-candidate ranking to review articles (Revision 1, 2026-12-07).

A review article can attribute to an instrument the countries of every study it covers, so
reviews can inflate an instrument's geographic breadth (for example, one meta-analysis lists
eleven countries for the SBQ-R). This script re-ranks the 153 instruments two ways and
compares each with the published ranking:

  1. primary_study_countries: geographic breadth counted from primary studies only (review
     records still count towards every other criterion);
  2. exclude_review_records: review-article records left out of every criterion.

Review articles are identified from the article title, with the same rule used to stratify
the held-out sample (draw_heldout_sample.py): review, meta-analysis, scoping, overview,
umbrella, state of the art.

Output: Supporting_Material/ranking_review_sensitivity.csv (one row per instrument) and
        Supporting_Material/ranking_review_sensitivity_summary.csv (one row per scenario).
"""
from paths import SUPP
import re

import pandas as pd
from scipy.stats import spearmanr

import rank_loinc_candidates as R
from extract_countries import extract_countries

JOINED = f"{SUPP}/tool_kpi_joined.csv"
RANKING = f"{SUPP}/loinc_candidate_ranking.csv"
OUT = f"{SUPP}/ranking_review_sensitivity.csv"
OUT_SUMMARY = f"{SUPP}/ranking_review_sensitivity_summary.csv"
REVIEW_RE = re.compile(r"\b(?:review|meta-analys|scoping|overview|umbrella|state of the art|state-of-the-art)", re.I)
CRIT = ["frequency", "geographic_breadth", "setting_breadth", "population_total", "condition_breadth", "scope_weight"]


def score(df: pd.DataFrame, geo_primary_only: bool) -> pd.DataFrame:
    rows = []
    for canon, g in df.groupby("canonical_tool_name"):
        geo_rows = g[~g.review] if geo_primary_only else g
        countries = set()
        for loc in geo_rows.location.dropna():
            countries |= extract_countries(str(loc))
        settings, conditions = set(), set()
        for cs in g.clinical_setting.dropna():
            settings |= R.extract_settings(str(cs))
        for mc in g.medical_conditions.dropna():
            conditions |= R.split_conditions(str(mc))
        pop = pd.to_numeric(g.population_size, errors="coerce").dropna()
        rows.append({"canonical_tool_name": canon, "frequency": len(g), "geographic_breadth": len(countries),
                     "setting_breadth": len(settings), "population_total": int(pop.sum()) if len(pop) else 0,
                     "condition_breadth": len(conditions),
                     "scope_weight": 1.0 if g.scope.iloc[0] == "suicide-specific" else 0.5})
    s = pd.DataFrame(rows)
    s["composite_score"] = sum(s[c].rank(pct=True, method="average") for c in CRIT) / len(CRIT)
    s["rank"] = s.composite_score.round(12).rank(ascending=False, method="min").astype(int)
    return s.set_index("canonical_tool_name")


def main():
    j = pd.read_csv(JOINED)
    j["review"] = j.doc_id.astype(str).str.contains(REVIEW_RE)
    base = pd.read_csv(RANKING).set_index("canonical_tool_name")
    check = score(j, geo_primary_only=False)
    assert (check.loc[base.index, "rank"] == base["rank"]).all(), "base ranking not reproduced"

    geo = score(j, geo_primary_only=True)
    excl = score(j[~j.review], geo_primary_only=False)

    out = pd.DataFrame({
        "rank_published": base["rank"],
        "candidate_tier": base["candidate_tier"],
        "already_in_loinc": base["already_in_loinc"],
        "records": base["frequency"],
        "review_records": j.groupby("canonical_tool_name").review.sum().reindex(base.index).fillna(0).astype(int),
        "countries_all_records": base["geographic_breadth"],
        "countries_primary_studies_only": geo.loc[base.index, "geographic_breadth"],
        "rank_primary_study_countries": geo.loc[base.index, "rank"],
        "rank_excluding_review_records": excl["rank"].reindex(base.index).astype("Int64"),
    }).sort_values("rank_published")
    out.index.name = "canonical_tool_name"
    out.to_csv(OUT, encoding="utf-8")

    top15 = set(base[base["rank"] <= 15].index)
    summary = []
    for name, s, label in (("primary_study_countries", geo, "Geographic breadth from primary studies only"),
                           ("exclude_review_records", excl, "Review-article records left out of every criterion")):
        common = base.index.intersection(s.index)
        summary.append({
            "scenario": name, "description": label,
            "instruments": len(s),
            "review_records": int(j.review.sum()), "review_articles": int(j[j.review].doc_id.nunique()),
            "records": len(j), "articles": int(j.doc_id.nunique()),
            "spearman_vs_published": round(spearmanr(base.loc[common, "composite_score"],
                                                      s.loc[common, "composite_score"]).correlation, 3),
            "published_top15_retained": len(top15 & set(s[s["rank"] <= 15].index)),
        })
    pd.DataFrame(summary).to_csv(OUT_SUMMARY, index=False, encoding="utf-8")
    print(pd.DataFrame(summary).to_string(index=False))
    print(out.head(20).to_string())


if __name__ == "__main__":
    main()
