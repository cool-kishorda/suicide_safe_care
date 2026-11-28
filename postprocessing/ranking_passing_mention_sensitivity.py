"""Ranking robustness to "mentioned in passing" records (roadmap C15 -> B8 extension).

The held-out validation (heldout_evaluation.py, C15) found that a share of the pipeline's
in-scope tool records come from articles that, per the adjudicated reference, do not study
a suicide screening/assessment instrument (e.g. a treatment trial or review reporting an
instrument only as an outcome measure). Which corpus records these are is unknown, so this
script removes each record independently with that probability, recomputes the composite
ranking exactly as rank_loinc_candidates.py does, and reports how stable the results are.

Output: Supporting_Material/ranking_passing_mention_sensitivity.csv (+ printed summary)
"""
from paths import REV, SCREENING_XLSX, SUPP  # noqa: F401  (private folder or data/outputs)
import sys

import numpy as np
import pandas as pd
from scipy.stats import spearmanr

sys.path.insert(0, "postprocessing")
from extract_countries import extract_countries  # noqa: E402
from rank_loinc_candidates import extract_settings, percentile_rank, split_conditions  # noqa: E402

JOINED = f"{SUPP}/tool_kpi_joined.csv"
RANKING = f"{SUPP}/loinc_candidate_ranking.csv"
TOOLS = f"{SUPP}/heldout_eval_tool_summary.csv"
OUT = f"{SUPP}/ranking_passing_mention_sensitivity.csv"
N_DRAWS, SEED = 1000, 20261127
VERIFIED = ["Suicidal Behaviors Questionnaire-Revised (SBQ-R)", "Beck Suicide Intent Scale (SIS)",
            "Suicidal Ideation Attributes Scale (SIDAS)", "Hamilton Depression Rating Scale (HDRS)"]


def per_record_features(df):
    """Per-record sets, so a draw only has to aggregate."""
    rec = pd.DataFrame({
        "tool": df.canonical_tool_name,
        "scope": df.scope,
        "countries": df.location.map(lambda v: extract_countries(str(v)) if isinstance(v, str) else set()),
        "settings": df.clinical_setting.map(lambda v: extract_settings(str(v)) if isinstance(v, str) else set()),
        "conditions": df.medical_conditions.map(split_conditions),
        "pop": pd.to_numeric(df.population_size, errors="coerce"),
    })
    return rec


def rank(rec):
    g = rec.groupby("tool")
    st = pd.DataFrame({
        "scope": g.scope.first(),
        "frequency": g.size(),
        "geographic_breadth": g.countries.agg(lambda s: len(set().union(*s))),
        "setting_breadth": g.settings.agg(lambda s: len(set().union(*s))),
        "condition_breadth": g.conditions.agg(lambda s: len(set().union(*s))),
        "population_total": g["pop"].sum(min_count=1).fillna(0),
    })
    st["scope_weight"] = st.scope.map(lambda s: 1.0 if s == "suicide-specific" else 0.5)
    cols = ["frequency", "geographic_breadth", "setting_breadth", "population_total",
            "condition_breadth", "scope_weight"]
    st["composite"] = np.mean([percentile_rank(st[c]) for c in cols], axis=0)
    st["rank"] = st.composite.rank(ascending=False, method="first").astype(int)
    return st.sort_values("rank")


def main():
    df = pd.read_csv(JOINED)
    rec = per_record_features(df)
    base = rank(rec)
    pub = pd.read_csv(RANKING).set_index("canonical_tool_name")
    # Composite scores must match the published ranking exactly; tied tools may be ordered
    # differently, so the published ranks are used as the base.
    assert np.allclose(base.composite, pub.composite_score.reindex(base.index)), "base composite not reproduced"
    base["rank"] = pub["rank"].reindex(base.index)
    base = base.sort_values("rank")

    tl = pd.read_csv(TOOLS).set_index("run")
    rates = {"original run (feeds the ranking)": tl.loc["original", "pct_in_scope_not_in_reference"] / 100,
             "rerun": tl.loc["rerun", "pct_in_scope_not_in_reference"] / 100}
    rng = np.random.default_rng(SEED)
    top15 = list(base.index[:15])
    out = []
    for label, p in rates.items():
        ranks = {t: [] for t in set(top15) | set(VERIFIED)}
        rhos, kept15, sbqr_top = [], [], 0
        for _ in range(N_DRAWS):
            keep = rng.random(len(rec)) >= p
            r = rank(rec[keep])
            common = base.index.intersection(r.index)
            rhos.append(spearmanr(base.loc[common, "rank"], r.loc[common, "rank"]).correlation)
            kept15.append(len(set(top15) & set(r.index[:15])))
            for t in ranks:
                ranks[t].append(r.loc[t, "rank"] if t in r.index else np.nan)
            ver = [t for t in VERIFIED if t in r.index]
            if ver and min(ver, key=lambda t: r.loc[t, "rank"]) == VERIFIED[0]:
                sbqr_top += 1
        for t in sorted(ranks, key=lambda t: base.loc[t, "rank"]):
            v = np.array(ranks[t], dtype=float)
            out.append({"scenario": label, "removal_probability": round(p, 3), "tool": t,
                        "base_rank": int(base.loc[t, "rank"]),
                        "median_rank": float(np.nanmedian(v)),
                        "rank_p5": float(np.nanpercentile(v, 5)), "rank_p95": float(np.nanpercentile(v, 95)),
                        "pct_in_top15": round(100 * np.nanmean(v <= 15), 1),
                        "spearman_median": round(float(np.median(rhos)), 3),
                        "spearman_p5": round(float(np.percentile(rhos, 5)), 3),
                        "top15_retained_median": int(np.median(kept15)),
                        "top15_retained_p5": int(np.percentile(kept15, 5)),
                        "pct_sbqr_top_verified": round(100 * sbqr_top / N_DRAWS, 1)})
    res = pd.DataFrame(out)
    res.to_csv(OUT, index=False, encoding="utf-8")
    pd.set_option("display.width", 220)
    for label in rates:
        r = res[res.scenario == label]
        print(f"== {label}: p={r.removal_probability.iloc[0]}  Spearman median {r.spearman_median.iloc[0]} "
              f"(p5 {r.spearman_p5.iloc[0]}); top-15 retained median {r.top15_retained_median.iloc[0]} "
              f"(p5 {r.top15_retained_p5.iloc[0]}); SBQ-R top verified {r.pct_sbqr_top_verified.iloc[0]}%")
        print(r[["tool", "base_rank", "median_rank", "rank_p5", "rank_p95", "pct_in_top15"]].to_string(index=False))


if __name__ == "__main__":
    main()
