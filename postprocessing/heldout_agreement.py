"""Inter-rater reliability on the held-out validation set (roadmap C4).

Held-out Annotators A and B independently annotated the same 30 articles (HO01-HO30),
drawn by draw_heldout_sample.py. Exactly two annotation sets are compared, so the
two-rater statistics of gold_agreement.py apply unchanged: per-field method, Cohen's kappa
and Gwet's AC1 with bootstrap CIs, and semantic similarity against a chance baseline.

Outputs (Revision 1 supporting material):
  heldout_agreement_detail.csv       - one row per article x field
  heldout_agreement_summary.csv      - one row per field
  heldout_interrater_reliability.csv - the reported figures
"""
from paths import REV, SCREENING_XLSX, SUPP  # noqa: F401  (private folder or data/outputs)
import json
import os

import pandas as pd

from gold_agreement import EMBED_MODEL, analyse

SET_A = "gold_data/heldout/heldout_annotatorA.json"
SET_B = "gold_data/heldout/heldout_annotatorB.json"
OUT_DIR = f"{SUPP}"
OUT_DETAIL = os.path.join(OUT_DIR, "heldout_agreement_detail.csv")
OUT_SUMMARY = os.path.join(OUT_DIR, "heldout_agreement_summary.csv")
OUT_IRR = os.path.join(OUT_DIR, "heldout_interrater_reliability.csv")


def main():
    a = json.load(open(SET_A, encoding="utf-8"))
    b = json.load(open(SET_B, encoding="utf-8"))
    from sentence_transformers import SentenceTransformer
    model = SentenceTransformer(EMBED_MODEL)
    detail, summary = analyse(a, b, model, labels=("annotator_A", "annotator_B"))
    detail.to_csv(OUT_DETAIL, index=False, encoding="utf-8")
    summary.to_csv(OUT_SUMMARY, index=False, encoding="utf-8")
    irr = summary[["field", "method", "n_agree", "n_compared", "pct_agree", "cohen_kappa",
                   "kappa_95ci", "gwet_ac1", "ac1_95ci", "mean_jaccard", "semantic_mean",
                   "chance_baseline_mean", "n_above_baseline_p95"]]
    irr.to_csv(OUT_IRR, index=False, encoding="utf-8")
    pd.set_option("display.width", 250)
    pd.set_option("display.max_columns", 30)
    print(irr.to_string(index=False))
    print(f"\nWrote {OUT_DETAIL}\nWrote {OUT_SUMMARY}\nWrote {OUT_IRR}")


if __name__ == "__main__":
    main()
