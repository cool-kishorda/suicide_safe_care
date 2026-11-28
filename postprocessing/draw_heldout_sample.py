"""
Draws the held-out evaluation sample: 30 corpus articles that were NOT used for prompt/query
development (i.e. not among the 20 gold-standard articles), for independent validation of the
extraction pipeline.

Sampling frame: corpus PDFs (test_data/Done/Batch-1|2) that have saved pipeline outputs
(test_results/Done/Batch-1|2), minus the gold articles. Gold articles are identified by
byte-identical PDF content (16 of 20) or by title (Gold01, Gold02); Gold03 and Gold04 are not in
the corpus at all.

Stratified random sample, proportional allocation (largest remainder) over:
  - tool stratum, from the pipeline's saved outputs: no tool / one tool / two or more tools
    (a "tool" = an output file with a specific tool_name, not empty/unspecified)
  - review flag, from the title (review, meta-analysis, scoping, overview, ...)
Stratifying on pipeline output only shapes the mix of the sample; annotators never see it.

Outputs (gold_data/heldout/):
  heldout_sample.csv         - HO01..HO30 with source PDF, strata
  heldout_sampling_frame.csv - every eligible article with its strata (for reproducibility)
"""
import glob
import hashlib
import os
import re

import numpy as np
import pandas as pd

SEED = 20261126
N = 30
OUT_DIR = "gold_data/heldout"
GOLD_BY_TITLE = {
    "Gold01": "Assessment of Selective and Universal Screening for Suicide Risk in a Pediatric Emergency Department",
    "Gold02": "Use of the Columbia-Suicide Severity Rating Scale Screener in a General Hospital Setting",
}
REVIEW_RE = re.compile(r"\b(review|meta-analys|scoping|overview|umbrella|state of the art|state-of-the-art)", re.I)


def md5(path):
    return hashlib.md5(open(path, "rb").read()).hexdigest()


def main():
    pdfs = {os.path.splitext(os.path.basename(p))[0]: p
            for p in sorted(glob.glob("test_data/Done/Batch-*/*.pdf"))}

    # pipeline outputs per article
    outputs = {}
    for f in sorted(glob.glob("test_results/Done/Batch-*/*.csv")):
        d = pd.read_csv(f)
        doc_id = d["doc_id"].iat[0]
        answers = dict(zip(d["question"], d["answer"]))
        tool = str(answers.get("tool_name", "")).strip()
        specific = ("no_tool_results" not in f) and tool.lower() not in ("", "nan", "unspecified_tool")
        outputs.setdefault(doc_id, 0)
        outputs[doc_id] += int(specific)

    # gold articles in the corpus
    gold_hashes = {md5(p): os.path.basename(p) for p in glob.glob("gold_data/Gold*.pdf")}
    gold_stems = {stem: gold_hashes[md5(p)] for stem, p in pdfs.items() if md5(p) in gold_hashes}
    for gid, title in GOLD_BY_TITLE.items():
        assert title in pdfs, title
        gold_stems[title] = gid + ".pdf"

    rows = []
    for stem, path in pdfs.items():
        if stem not in outputs:
            excl = "no pipeline outputs"
        elif stem in gold_stems:
            excl = f"gold article ({gold_stems[stem]})"
        else:
            excl = ""
        n_tools = outputs.get(stem)
        tool_stratum = (None if n_tools is None else
                        "no tool" if n_tools == 0 else "one tool" if n_tools == 1 else "two or more tools")
        rows.append({"source_pdf": path.replace("\\", "/"), "title": stem, "n_tools_pipeline": n_tools,
                     "tool_stratum": tool_stratum, "review": bool(REVIEW_RE.search(stem)),
                     "excluded": excl})
    frame = pd.DataFrame(rows)
    eligible = frame[frame.excluded == ""].copy()
    eligible["stratum"] = eligible.tool_stratum + " | " + np.where(eligible.review, "review", "non-review")

    # proportional allocation, largest remainder
    counts = eligible.stratum.value_counts().sort_index()
    quota = counts / counts.sum() * N
    alloc = np.floor(quota).astype(int)
    for s in (quota - alloc).sort_values(ascending=False).index[: N - alloc.sum()]:
        alloc[s] += 1

    rng = np.random.default_rng(SEED)
    picked = []
    for s, k in alloc.items():
        pool = eligible[eligible.stratum == s].sort_values("title")
        idx = rng.choice(len(pool), size=k, replace=False)
        picked.append(pool.iloc[sorted(idx)])
    sample = pd.concat(picked).sample(frac=1, random_state=SEED).reset_index(drop=True)
    sample.insert(0, "heldout_id", [f"HO{i:02d}" for i in range(1, len(sample) + 1)])

    os.makedirs(OUT_DIR, exist_ok=True)
    frame.to_csv(f"{OUT_DIR}/heldout_sampling_frame.csv", index=False, encoding="utf-8")
    sample[["heldout_id", "title", "source_pdf", "tool_stratum", "review", "stratum"]].to_csv(
        f"{OUT_DIR}/heldout_sample.csv", index=False, encoding="utf-8")

    print(f"Frame: {len(frame)} PDFs; excluded: "
          f"{frame.excluded.str.startswith('gold').sum()} gold, "
          f"{(frame.excluded == 'no pipeline outputs').sum()} without outputs; eligible {len(eligible)}")
    print(pd.DataFrame({"eligible": counts, "share_%": (counts / counts.sum() * 100).round(1),
                        "sampled": alloc}).to_string())


if __name__ == "__main__":
    main()
