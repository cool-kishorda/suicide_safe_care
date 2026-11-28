"""File returned annotation workbooks as JSON (roadmap C1).

Reads one annotator's returned workbooks (one per article, built by
build_annotation_packet.py), validates them, copies them into gold_data, and writes:
  <out_dir>/<name>.json        {article_id: {field: answer}}
  <out_dir>/<name>_notes.json  {article_id: {field: note}}, non-empty notes only

Usage:
  python postprocessing/collect_annotations.py --workbooks "<packet>/Workbooks" \
      --copy-to gold_data/heldout/AnnotatorA --out gold_data/heldout --name heldout_annotatorA
"""
import argparse
import json
import shutil
from pathlib import Path

import openpyxl

FIELDS = ["studies_tool", "tool_name", "tool_type", "clinical_setting", "demographics_summary",
          "location", "duration_value", "duration_text", "population_size", "population_text",
          "medical_conditions", "outcome_summary"]


def read_workbook(path: Path):
    ws = openpyxl.load_workbook(path, data_only=True)["ragas_evaluation_results"]
    rows = list(ws.iter_rows(values_only=True))
    header = [str(c).strip() if c else "" for c in rows[0]]
    assert header[:2] == ["user_input", "gold_answer"], (path, header)
    answers, notes = {}, {}
    for r in rows[1:]:
        if not r or not r[0]:
            continue
        field = str(r[0]).strip()
        answers[field] = "" if r[1] is None else str(r[1]).strip()
        note = r[2] if len(r) > 2 else None
        if note is not None and str(note).strip():
            notes[field] = str(note).strip()
    return answers, notes


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--workbooks", required=True)
    ap.add_argument("--copy-to", required=True)
    ap.add_argument("--out", required=True)
    ap.add_argument("--name", required=True)
    a = ap.parse_args()

    src = Path(a.workbooks)
    files = sorted(src.glob("*.xlsx"))
    data, notes, problems = {}, {}, []
    for f in files:
        ans, nts = read_workbook(f)
        missing = [x for x in FIELDS if x not in ans]
        blank = [x for x in FIELDS if x in ans and not ans[x]]
        extra = [x for x in ans if x not in FIELDS]
        if missing or blank or extra:
            problems.append((f.stem, missing, blank, extra))
        st = ans.get("studies_tool", "").lower()
        if st not in ("yes", "no"):
            problems.append((f.stem, "studies_tool not yes/no", ans.get("studies_tool")))
        data[f.stem] = {x: ans.get(x, "") for x in FIELDS}
        if nts:
            notes[f.stem] = nts
    assert not problems, problems

    dest = Path(a.copy_to)
    dest.mkdir(parents=True, exist_ok=True)
    for f in files:
        shutil.copy2(f, dest / f.name)
    out = Path(a.out)
    (out / f"{a.name}.json").write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
    (out / f"{a.name}_notes.json").write_text(json.dumps(notes, ensure_ascii=False, indent=2), encoding="utf-8")
    n_notes = sum(len(v) for v in notes.values())
    yes = sum(v["studies_tool"].lower() == "yes" for v in data.values())
    print(f"{a.name}: {len(data)} articles x {len(FIELDS)} fields, all answered; "
          f"{n_notes} notes; studies_tool yes {yes} / no {len(data) - yes}; copied to {dest}")


if __name__ == "__main__":
    main()
