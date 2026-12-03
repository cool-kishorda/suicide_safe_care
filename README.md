# Gen AI cataloguing of suicide screening and assessment instruments for LOINC prioritization

Code and data for *Enabling Suicide-Safer Care: Guiding LOINC Standardization Through Gen
AI-Driven Statistical Analysis of Screening Literature* (BMC Medical Informatics and Decision
Making, under review).

A retrieval-augmented generation (RAG) pipeline extracts 12 structured fields from each of
769 open-access PubMed Central articles. Extracted tool names are resolved to canonical
instruments and filtered through an expert-classified registry of 151 suicide screening and
assessment instruments. The instruments are then ranked as candidates for LOINC
standardization.

This README covers how to:
1. **Rerun the analysis** behind every number in the manuscript from the outputs in this repository. This needs no API key and takes about 15 minutes.
2. **Rerun the extraction pipeline** itself on the article PDFs. This needs an OpenAI API key and the PDFs, which you download from PubMed Central.

---

## 1. Setup

Requires Python 3.13 (tested with 3.13.14) on Windows, macOS or Linux.

```bash
python -m venv .venv
# Windows: .venv\Scripts\activate    macOS/Linux: source .venv/bin/activate
pip install -r requirements.txt
```

The free-text agreement measures use the `sentence-transformers/all-MiniLM-L6-v2` model,
which is downloaded from Hugging Face on first use. To run fully offline, download it once,
then set `HF_HUB_OFFLINE=1`.

To run the extraction pipeline (section 3), copy `.env.example` to `.env` and set
`OPENAI_API_KEY`; set `OPENAI_BASE_URL` too if you use a compatible endpoint.

## 2. Reproduce the analysis (no API key needed)

```bash
python postprocessing/run_all.py
```

This runs, in order:

| Step | Script | What it does |
|---|---|---|
| 1 | `build_raw_to_canonical_map.py` | Maps the raw tool-name strings to the expert-reviewed taxonomy (`data/inputs/Screening Tool Analysis.xlsx`) |
| 2 | `build_tool_kpi_join.py` | Joins each tool to its extracted fields and applies the instrument registry filter (`data/registry/`) |
| 3 | `rank_loinc_candidates.py` | Composite ranking, with the LOINC and licensing checks for top-ranked instruments |
| 4 | `compute_descriptives.py` | Corpus and analysis-set counts |
| 5 | `ranking_sensitivity.py` | Leave-one-out, alternative and random weightings |
| 6 | `gold_agreement.py` | Inter-rater reliability, development set |
| 7 | `heldout_agreement.py` | Inter-rater reliability, held-out set |
| 8 | `heldout_evaluation.py` | Pipeline vs reference: field accuracy, stability, instrument extraction |
| 9 | `ranking_passing_mention_sensitivity.py` | Robustness of the ranking to instruments mentioned only in passing |
| 10 | `build_supplementary_files.py` | Additional files 1-5 (XLSX and CSV) |
| 11 | `build_figure1_bmc.py` | Figure 1 |

Results are written to `data/outputs/`. The published copies there were produced by the same
scripts, so you can compare your run against them.

### Where each reported result comes from

| Manuscript item | File in `data/outputs/` |
|---|---|
| Table 2 and all corpus and analysis-set counts | `Supporting_Material/descriptive_results.csv` |
| Instrument registry, removals and merges | `data/registry/instrument_registry_v1.csv`, `registry_changes_v1.csv`; Additional file 1 |
| Tables 6-8, LOINC candidates | `Supporting_Material/loinc_candidate_ranking.csv`; Additional file 2 |
| Ranking sensitivity | `Supporting_Material/ranking_sensitivity_*.csv`, `ranking_passing_mention_sensitivity.csv`; Additional file 5 |
| Inter-rater reliability | `Supporting_Material/gold_agreement_*.csv`, `heldout_agreement_*.csv`; Additional file 3 |
| Tables 3-5, field accuracy, stability | `Supporting_Material/heldout_eval_*.csv`; Additional file 4 |
| RAGAS scores | `gold_results_rev1/` (development set), `heldout_results/` (held-out set) |
| Cost and runtime | `heldout_results/usage_*.json`, `gold_results_rev1/usage_*.json` |

## 3. Rerun the extraction pipeline

The article PDFs are open access but are not redistributed here. `data/corpus/corpus_articles.csv`
lists every corpus PDF with its PubMed Central identifier (PMCID; 694 of the 769 analysed
articles), or otherwise its DOI (65) or title (10), and marks the two duplicate PDFs that were
not analysed. To download the PMC articles to the paths the pipeline expects:

```bash
python postprocessing/download_corpus_pdfs.py
```

Articles that the PMC Open Access service doesn't offer as a PDF are listed at the end and
can be downloaded by hand.

Then run the pipeline:

```bash
python main.py                                  # corpus: test_data/ -> test_results/
python main.py --evaluate                       # development set with RAGAS (gold_data/ PDFs,
                                                #   reference gold_data/gold_examples_annotator1.json)
python main.py --evaluate --data-folder heldout_data \
    --reference gold_data/heldout/heldout_reference_adjudicated.json \
    --results-folder heldout_results --usage-report heldout_results/usage.json
```

Useful options:
- `--doc-ids "A|B"` restricts a run to specific documents.
- `--workers N` sets how many PDFs are processed in parallel.
- `--usage-report` records token use and cost.

Model settings are in `constants.py`: gpt-4o-mini for generation and RAGAS, and
text-embedding-3-small for embeddings. Language-model output is not fully deterministic, so
reruns differ slightly from the published outputs. The manuscript reports how much
(run-to-run stability).

The development-set results used in the revised manuscript (`gold_results_rev1/`) were
produced with the corrected Annotator 1 reference:

```bash
python main.py --evaluate --reference gold_data/gold_examples_annotator1_revised.json \
    --results-folder gold_results_rev1
```

## 4. Data

| Path | Contents |
|---|---|
| `test_results/Done/` | Pipeline outputs for the 769-article corpus (one CSV per article-tool pair, or per article without a tool) |
| `gold_data/` | Development set: Annotator 1 (`gold_examples_annotator1.json`, the consensus of two experts; `_revised.json` with two confirmed corrections; `gold_examples.json` is an alias of the original kept for existing links), Annotator 2 (`gold_examples_annotator2*.json`), workbooks, `gold_adjudication_log.csv`, and the annotation guide given to Annotator 2 (`Annotation_Guide_development_set.docx`) |
| `gold_data/heldout/` | Held-out set: sample and sampling frame, Annotators A and B (JSON and workbooks), adjudicated reference, adjudication log, the recommendations prepared for the adjudicator, and the annotation guide given to Annotators A and B (`Annotation_Guide_heldout_set.docx`; it adds a definition of what counts as an instrument) |
| `data/registry/` | The frozen instrument registry (151 instruments), the change record for all 194 extracted tools, and metadata |
| `data/inputs/` | The expert-reviewed tool taxonomy that tool-name resolution starts from |
| `data/corpus/` | Corpus article list: PMCID, DOI or title for every PDF, and how it was resolved (`resolve_pmcids.py`) |
| `data/outputs/` | All analysis outputs and the Additional files |

## 5. Tests

```bash
python -m pytest tests
```

## 6. Steps not included

Some steps are run by the authors only, because they read the domain expert's working files
or produce the manuscript text:
- building the instrument registry and its sign-off workbook;
- the annotation packets and adjudication workbook;
- the change log against the originally submitted ranking;
- the manuscript and response letter.

Their outputs are all included in the repository.
