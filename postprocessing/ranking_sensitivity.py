"""Sensitivity of the composite LOINC-candidate ranking to its criteria and weights (roadmap B8;
answers Reviewer 1 M4 and Reviewer 2 comment 4).

The base ranking (rank_loinc_candidates.py) averages six percentile-ranked criteria with
equal weights. This script asks how much the ranking depends on that choice:
  1. Leave-one-criterion-out: drop each criterion in turn, average the other five.
  2. Alternative weightings, each with a stated rationale (ALTERNATIVES below).
  3. Random weights: 10,000 Dirichlet(1,...,1) draws over the six criteria (seed 20261127),
     i.e. weightings spread uniformly over every possible way of splitting importance.

For every scenario it reports Spearman and Kendall rank correlation with the base ranking,
and per tool the rank, with random-weight summaries (median, 5th-95th percentile rank,
share of draws in the top 5 / 10 / 15).

Outputs:
  Supporting_Material/ranking_sensitivity_scenarios.csv
  Supporting_Material/ranking_sensitivity_random.csv
  Revision 1/Ranking_Sensitivity_Summary.md
  Revision 1/Additional_file_5_Ranking_Sensitivity.xlsx (+ CSVs in Additional_files_CSV/)
"""
from paths import REV, SCREENING_XLSX, SUPP  # noqa: F401  (private folder or data/outputs)
import os

import numpy as np
import pandas as pd
from scipy.stats import kendalltau, rankdata, spearmanr

REV = f"{REV}"
RANKING = f"{REV}/Supporting_Material/loinc_candidate_ranking.csv"
OUT_SCEN = f"{REV}/Supporting_Material/ranking_sensitivity_scenarios.csv"
OUT_RAND = f"{REV}/Supporting_Material/ranking_sensitivity_random.csv"
OUT_MD = f"{REV}/Ranking_Sensitivity_Summary.md"
OUT_XLSX = f"{REV}/Additional_file_5_Ranking_Sensitivity.xlsx"
OUT_CSV_DIR = f"{REV}/Additional_files_CSV"

SEED = 20261127
N_DRAWS = 10_000

CRITERIA = ["frequency", "geographic", "setting", "population", "condition", "scope"]
RAW = {
    "frequency": "frequency", "geographic": "geographic_breadth", "setting": "setting_breadth",
    "population": "population_total", "condition": "condition_breadth", "scope": "scope_weight",
}
LABEL = {
    "frequency": "Frequency", "geographic": "Geographic breadth", "setting": "Setting breadth",
    "population": "Population coverage", "condition": "Condition breadth",
    "scope": "Suicide-specificity",
}

# Alternative weightings (frequency, geographic, setting, population, condition, scope) and why.
ALTERNATIVES = {
    "adoption_weighted": ((2, 1, 1, 1, 1, 1),
        "Frequency counted twice: treats how often a tool is used in the literature as the "
        "most direct signal of adoption."),
    "breadth_only": ((0, 1, 1, 0, 1, 0),
        "Geographic, setting and condition breadth only: favours tools used across many "
        "contexts, which matters most for a universal code system."),
    "evidence_volume": ((1, 0, 0, 1, 0, 0),
        "Frequency and population coverage only: favours tools with the most studies and "
        "participants behind them."),
    "frequency_only": ((1, 0, 0, 0, 0, 0),
        "Frequency only: the simplest possible ranking, as a reference point."),
}

FOCUS_CANDIDATES = [
    "Suicidal Behaviors Questionnaire-Revised (SBQ-R)", "Beck Suicide Intent Scale (SIS)",
    "Suicidal Ideation Attributes Scale (SIDAS)", "Hamilton Depression Rating Scale (HDRS)",
    "Suicide Crisis Inventory-2", "SAD PERSONS Scale (SPS)",
    "Depressive Symptom Inventory-Suicidality Subscale (DSI-SS)",
    "Self-rating Idea of Suicide Scale (SIOSS)", "Ask Suicide-Screening Questions (ASQ)",
]


def percentiles(df: pd.DataFrame) -> np.ndarray:
    """Percentile-rank each criterion exactly as rank_loinc_candidates.py does."""
    df = df.copy()
    df["scope_weight"] = df["scope"].map(lambda s: 1.0 if s == "suicide-specific" else 0.5)
    return np.column_stack([df[RAW[c]].rank(pct=True, method="average").to_numpy()
                            for c in CRITERIA])


def ranks_from_scores(scores: np.ndarray) -> np.ndarray:
    """Positions, rank 1 = highest score. Ties keep base order (rows are sorted by base
    rank); scores are rounded first so floating-point noise cannot break a tie."""
    return rankdata(-np.round(scores, 12), method="ordinal", axis=0).astype(int)


def tie_ranks(scores: np.ndarray) -> np.ndarray:
    """Average ranks (ties share a rank) - used for the rank correlations, so heavily tied
    scenarios such as frequency-only are not credited with the base order's tie-breaks."""
    return rankdata(-np.round(scores, 12), method="average", axis=0)


def main():
    # The ranking file lists tied composites alphabetically under a shared rank; keep that order.
    df = pd.read_csv(RANKING).sort_values("rank", kind="stable").reset_index(drop=True)
    P = percentiles(df)

    # 1. Base must reproduce the published ranking.
    base_score = P.mean(axis=1)
    assert np.allclose(base_score, df["composite_score"].to_numpy(), atol=1e-9), "composite mismatch"
    base_rank = ranks_from_scores(base_score)
    assert (base_rank == np.arange(1, len(df) + 1)).all(), "rank mismatch"
    assert (rankdata(-np.round(base_score, 12), method="min").astype(int) == df["rank"].to_numpy()).all()

    base_tie = tie_ranks(base_score)
    names = df["canonical_tool_name"].tolist()
    n = len(df)

    # 2. Deterministic scenarios.
    scenarios = {"base_equal_weights": ((1,) * 6, "Published ranking: six criteria, equal weights.")}
    for i, c in enumerate(CRITERIA):
        w = tuple(0 if j == i else 1 for j in range(6))
        scenarios[f"leave_out_{c}"] = (w, f"{LABEL[c]} dropped; mean of the other five criteria.")
    scenarios.update(ALTERNATIVES)

    scen_rows, scen_ranks = [], {}
    for name, (w, why) in scenarios.items():
        w = np.array(w, float)
        sc = P @ (w / w.sum())
        r = ranks_from_scores(sc)
        rt = tie_ranks(sc)
        scen_ranks[name] = r
        top15_kept = len(set(np.where(r <= 15)[0]) & set(np.where(base_rank <= 15)[0]))
        scen_rows.append({
            "scenario": name,
            "weights (" + ", ".join(CRITERIA) + ")": "/".join(str(int(x)) for x in w),
            "rationale": why,
            "spearman_vs_base": round(spearmanr(base_tie, rt).correlation, 4),
            "kendall_vs_base": round(kendalltau(base_tie, rt).correlation, 4),
            "base_top15_retained_in_top15": top15_kept,
            "top_verified_candidate": _top_verified(df, r),
        })
    scen_summary = pd.DataFrame(scen_rows)
    scen_table = pd.DataFrame({"rank_base": base_rank, "canonical_tool_name": names,
                               "candidate_tier": df["candidate_tier"],
                               **{f"rank_{k}": v for k, v in scen_ranks.items() if k != "base_equal_weights"}})

    # 3. Random weights.
    rng = np.random.default_rng(SEED)
    W = rng.dirichlet(np.ones(6), size=N_DRAWS)          # N_DRAWS x 6
    R = ranks_from_scores(P @ W.T)                         # n x N_DRAWS
    # Spearman = Pearson on ranks (no ties in ordinal ranks).
    b = base_rank - base_rank.mean()
    Rc = R - R.mean(axis=0)
    sp = (b @ Rc) / (np.sqrt((b ** 2).sum()) * np.sqrt((Rc ** 2).sum(axis=0)))
    kt = np.array([kendalltau(base_tie, R[:, k]).correlation for k in range(N_DRAWS)])

    verified = df.index[df["candidate_tier"] == "verified"].to_numpy()
    sbqr = names.index("Suicidal Behaviors Questionnaire-Revised (SBQ-R)")
    best_verified = verified[np.argmin(R[verified, :], axis=0)]
    pct_sbqr_top_verified = 100 * (best_verified == sbqr).mean()
    pct_verified_all_top15 = 100 * (R[verified, :] <= 15).all(axis=0).mean()
    top15_base = base_rank <= 15
    top15_retention = (R[top15_base, :] <= 15).sum(axis=0)

    rand = pd.DataFrame({
        "canonical_tool_name": names,
        "candidate_tier": df["candidate_tier"],
        "rank_base": base_rank,
        "rank_median": np.median(R, axis=1).astype(int),
        "rank_p05": np.percentile(R, 5, axis=1).astype(int),
        "rank_p95": np.percentile(R, 95, axis=1).astype(int),
        "pct_draws_top5": (100 * (R <= 5).mean(axis=1)).round(1),
        "pct_draws_top10": (100 * (R <= 10).mean(axis=1)).round(1),
        "pct_draws_top15": (100 * (R <= 15).mean(axis=1)).round(1),
    })
    rand["focus"] = (rand.rank_base <= 15) | rand.canonical_tool_name.isin(FOCUS_CANDIDATES)

    # Write outputs.
    os.makedirs(OUT_CSV_DIR, exist_ok=True)
    rand_row = {
        "scenario": f"random_dirichlet_{N_DRAWS}",
        "weights (" + ", ".join(CRITERIA) + ")": f"Dirichlet(1,...,1), seed {SEED}",
        "rationale": "Weights drawn uniformly over all ways of splitting importance across the six criteria.",
        "spearman_vs_base": f"median {np.median(sp):.3f} (5th-95th pct {np.percentile(sp, 5):.3f}-{np.percentile(sp, 95):.3f}; min {sp.min():.3f})",
        "kendall_vs_base": f"median {np.median(kt):.3f} (5th-95th pct {np.percentile(kt, 5):.3f}-{np.percentile(kt, 95):.3f}; min {kt.min():.3f})",
        "base_top15_retained_in_top15": f"median {int(np.median(top15_retention))} (5th pct {int(np.percentile(top15_retention, 5))}; min {top15_retention.min()})",
        "top_verified_candidate": f"SBQ-R in {pct_sbqr_top_verified:.1f}% of draws",
    }
    scen_summary_all = pd.concat([scen_summary, pd.DataFrame([rand_row])], ignore_index=True)

    with open(OUT_SCEN, "w", encoding="utf-8", newline="") as f:
        scen_summary_all.to_csv(f, index=False)
        f.write("\n")
        scen_table.to_csv(f, index=False)
    rand.to_csv(OUT_RAND, index=False, encoding="utf-8")

    # Per-scenario ranks also as a plain CSV (Additional file 5 is assembled from these
    # tables by build_supplementary_files.py, the single writer of all Additional files).
    scen_table.to_csv(OUT_SCEN.replace("_scenarios.csv", "_scenario_ranks.csv"), index=False, encoding="utf-8")

    _write_summary(scen_summary, rand, sp, kt, top15_retention, pct_sbqr_top_verified,
                   pct_verified_all_top15, R, verified, names)

    pd.set_option("display.width", 250, "display.max_colwidth", 60)
    print(scen_summary.drop(columns="rationale").to_string(index=False))
    print(f"\nRandom: Spearman median {np.median(sp):.3f} [{np.percentile(sp,5):.3f}, {np.percentile(sp,95):.3f}], "
          f"min {sp.min():.3f}; Kendall median {np.median(kt):.3f} [{np.percentile(kt,5):.3f}, {np.percentile(kt,95):.3f}]")
    print(f"Top-15 retention: median {np.median(top15_retention):.0f}, 5th pct {np.percentile(top15_retention,5):.0f}, min {top15_retention.min()}")
    print(f"SBQ-R highest verified: {pct_sbqr_top_verified:.1f}%; all verified in top 15: {pct_verified_all_top15:.1f}%")
    print(rand[rand.focus].drop(columns="focus").to_string(index=False))


def _top_verified(df, r):
    v = df.index[df["candidate_tier"] == "verified"]
    best = v[np.argmin(r[v])]
    return f"{df.loc[best, 'canonical_tool_name']} (rank {r[best]})"


def _write_summary(scen, rand, sp, kt, ret, pct_sbqr, pct_all15, R, verified, names):
    loo = scen[scen.scenario.str.startswith("leave_out")]
    alt = scen[scen.scenario.isin(ALTERNATIVES)]
    vrows = rand[rand.candidate_tier == "verified"]
    lines = [
        "# Ranking sensitivity analysis (B8)",
        "",
        "Generated by `postprocessing/ranking_sensitivity.py`. Tables: `Supporting_Material/"
        "ranking_sensitivity_scenarios.csv`, `ranking_sensitivity_random.csv`; draft "
        "Additional file 5.",
        "",
        "## Method",
        "The published ranking averages six criteria (frequency, geographic breadth, setting "
        "breadth, population coverage, condition breadth, suicide-specificity), each "
        "percentile-ranked across the 153 instruments, with equal weights. We re-ranked the "
        "instruments (a) dropping each criterion in turn, (b) under four alternative weightings "
        "with stated rationales, and (c) under 10,000 random weightings drawn uniformly over all "
        "possible splits of importance (Dirichlet(1,...,1), seed 20261127), and compared each "
        "ranking with the published one.",
        "",
        "## Key results",
        f"- Leave-one-criterion-out: Spearman {loo.spearman_vs_base.min():.3f}–{loo.spearman_vs_base.max():.3f}; "
        f"Kendall {loo.kendall_vs_base.min():.3f}–{loo.kendall_vs_base.max():.3f}; "
        f"{loo.base_top15_retained_in_top15.min()}–{loo.base_top15_retained_in_top15.max()} of the top 15 stay in the top 15.",
    ]
    for r in alt.itertuples():
        lines.append(f"- {r.scenario.replace('_', ' ')}: Spearman {r.spearman_vs_base:.3f}, Kendall "
                     f"{r.kendall_vs_base:.3f}; {r.base_top15_retained_in_top15}/15 retained; "
                     f"top verified candidate {r.top_verified_candidate}.")
    lines += [
        f"- Random weights: Spearman median {np.median(sp):.3f} (5th–95th percentile "
        f"{np.percentile(sp, 5):.3f}–{np.percentile(sp, 95):.3f}); Kendall median {np.median(kt):.3f}; "
        f"median {np.median(ret):.0f} of the top 15 stay in the top 15 (5th percentile {np.percentile(ret, 5):.0f}).",
        f"- SBQ-R is the highest-ranked verified candidate in {pct_sbqr:.1f}% of random draws; all four "
        f"verified candidates stay in the top 15 in {pct_all15:.1f}% of draws.",
        "",
        "| Verified candidate | Base rank | Median rank (5th–95th pct) | % draws in top 10 | % draws in top 15 |",
        "|---|---|---|---|---|",
    ]
    for r in vrows.itertuples():
        lines.append(f"| {r.canonical_tool_name} | {r.rank_base} | {r.rank_median} ({r.rank_p05}–{r.rank_p95}) | "
                     f"{r.pct_draws_top10} | {r.pct_draws_top15} |")
    lines += [
        "",
        "## Draft justification of criteria and equal weighting (for B9)",
        "Each criterion captures a distinct, LOINC-relevant property of an instrument: how often "
        "it is used (frequency), how widely it travels across countries, care settings and "
        "clinical conditions (the three breadth measures), how many people it has been applied "
        "to (population coverage), and whether it is purpose-built for suicide risk "
        "(suicide-specificity). Converting each to a percentile rank puts criteria measured on "
        "very different scales on a common footing, and equal weighting avoids presupposing "
        "which property should dominate, since no empirical basis exists for preferring one "
        f"set of weights. The sensitivity analysis shows the overall ranking does not hinge on this "
        f"choice (Spearman ≥ {loo.spearman_vs_base.min():.2f} when any single criterion is "
        f"dropped, and ≥ {np.percentile(sp, 5):.2f} in 95% of 10,000 random weightings). The "
        "head of the list is the most stable part: the SBQ-R remains the highest-ranked "
        f"verified candidate in {pct_sbqr:.0f}% of random weightings, whereas candidates near "
        "the rank-15 cut-off (SIDAS, HDRS) move in and out of the top 15 and should be "
        "presented as such.",
        "",
    ]
    open(OUT_MD, "w", encoding="utf-8").write("\n".join(lines))


if __name__ == "__main__":
    main()
