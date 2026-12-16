"""Rerun the full analysis behind the manuscript, in order, from the repository's data.

Usage (from the repository root):
    python postprocessing/run_all.py            # every step
    python postprocessing/run_all.py --from rank_loinc_candidates

Inputs: test_results/Done (pipeline outputs for the 769-article corpus), gold_results_rev1
and heldout_results (evaluation runs), gold_data/ (annotations), data/registry (the frozen
instrument registry) and data/inputs (the expert-reviewed tool taxonomy). No API key is
needed: these steps only analyse existing pipeline outputs. Results go to data/outputs/
(or to the authors' private working folder when it exists; see paths.py).

Author-only steps that are not part of the rerun: building the instrument registry and the
expert sign-off workbook (they read the expert's working files), the held-out annotation
packets and adjudication workbook, the change log against the original submission, and the
manuscript and response letter.
"""
import argparse
import os
import subprocess
import sys
import time

STEPS = [
    ("build_raw_to_canonical_map", "Map raw tool-name strings to canonical tools"),
    ("build_tool_kpi_join", "Join tools to their KPI outputs; apply the instrument registry filter"),
    ("rank_loinc_candidates", "Composite LOINC-candidate ranking"),
    ("compute_descriptives", "Descriptive results (corpus and analysis set)"),
    ("ranking_sensitivity", "Ranking sensitivity to criteria and weights"),
    ("ranking_review_sensitivity", "Ranking sensitivity to review articles"),
    ("gold_agreement", "Inter-rater reliability, development set"),
    ("heldout_agreement", "Inter-rater reliability, held-out set"),
    ("heldout_evaluation", "Pipeline vs reference: field accuracy, stability, instrument extraction"),
    ("ranking_passing_mention_sensitivity", "Ranking robustness to instruments mentioned in passing"),
    ("build_supplementary_files", "Additional files 1-5 (XLSX + CSV)"),
    ("build_figure1_bmc", "Figure 1"),
]


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--from", dest="start", default=None, help="start at this step")
    a = ap.parse_args()
    names = [n for n, _ in STEPS]
    start = names.index(a.start) if a.start else 0
    env = dict(os.environ, HF_HUB_OFFLINE=os.environ.get("HF_HUB_OFFLINE", "0"), PYTHONIOENCODING="utf-8")
    for name, desc in STEPS[start:]:
        t0 = time.time()
        print(f"==> {name}: {desc}", flush=True)
        r = subprocess.run([sys.executable, f"postprocessing/{name}.py"], env=env,
                           stdout=subprocess.DEVNULL, stderr=subprocess.PIPE, text=True)
        if r.returncode:
            print(r.stderr[-3000:])
            sys.exit(f"Step {name} failed (exit {r.returncode}).")
        print(f"    done in {time.time() - t0:.0f}s", flush=True)
    print("All steps completed.")


if __name__ == "__main__":
    main()
