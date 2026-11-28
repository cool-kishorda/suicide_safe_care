"""Adjudicated held-out reference set and decision log (roadmap C9).

Reads the completed HeldOut_Adjudication_Workbook.xlsx and applies every decision:
  T1 auto-resolved  : resolved value from the formatting rule (R1-R5)
  T2 same substance : blank decision = accept the proposed (more complete) answer (R6)
  T3 needs decision : the adjudicator's decision (Accept proposed / Use A / Use B / Other)

Writes
  gold_data/heldout/heldout_reference_adjudicated.json  {HOxx: {field: answer}}
  gold_data/heldout/heldout_adjudication_log.csv        one row per article x field
"""
import json

import pandas as pd

WORKBOOK = "docs/BMC_Submission/Revision 1/HeldOut_Adjudication_Workbook.xlsx"
OUT_REF = "gold_data/heldout/heldout_reference_adjudicated.json"
OUT_LOG = "gold_data/heldout/heldout_adjudication_log.csv"
RECS = "gold_data/heldout/adjudication_recommendations.csv"
DECIDED_BY = "adjudicator (co-author; not Annotator A or B)"
DECISION_DATE = "2026-11-27"
FIELDS = ["studies_tool", "tool_name", "tool_type", "clinical_setting", "demographics_summary",
          "location", "duration_value", "duration_text", "population_size", "population_text",
          "medical_conditions", "outcome_summary"]


def resolve(row, tier):
    decision = row.get("decision")
    decision = "" if pd.isna(decision) else str(decision).strip()
    other = row.get("final_value (if Other)")
    if tier == "T1":
        return row["proposed_value"], "auto: formatting rule", "rule"
    if tier == "T2" and not decision:
        return row["proposed_value"], "accepted proposed (R6, more complete answer)", DECIDED_BY
    if decision == "Accept proposed":
        value = row["proposed_value"]
        if pd.isna(value) or not str(value).strip():
            # Workbook v1 bug: a recommended answer of exactly "N/A" was written as a blank
            # cell (pandas NA parsing). The recommendation itself is in RECS; use it.
            recs = pd.read_csv(RECS, keep_default_na=False).set_index(["doc_id", "field"])
            value = recs.loc[(row["doc_id"], row["field"]), "recommended_answer"]
            return value, "accepted proposed (value from recommendations file; blank in workbook)", DECIDED_BY
        return value, "accepted proposed", DECIDED_BY
    if decision == "Use A":
        return row["annotator_A"], "used A", DECIDED_BY
    if decision == "Use B":
        return row["annotator_B"], "used B", DECIDED_BY
    if decision.startswith("Other"):
        assert not pd.isna(other) and str(other).strip(), (row["doc_id"], row["field"], "Other without a value")
        return str(other).strip(), "other (adjudicator's own answer)", DECIDED_BY
    raise ValueError(f"{row['doc_id']}.{row['field']}: no usable decision ({decision!r})")


def main():
    sheets = {"T1": "T1 Auto-resolved", "T2": "T2 Same Substance", "T3": "T3 Needs Decision"}
    log, ref = [], {}
    for tier, sheet in sheets.items():
        # keep_default_na=False: the answer "N/A" must stay text, not become an empty cell
        df = pd.read_excel(WORKBOOK, sheet_name=sheet, dtype=str, keep_default_na=False, na_values=[""])
        for _, r in df.iterrows():
            value, how, who = resolve(r, tier)
            value = "" if pd.isna(value) else str(value).strip()
            assert value, (r["doc_id"], r["field"], "empty final value")
            ref.setdefault(r["doc_id"], {})[r["field"]] = value
            log.append({
                "doc_id": r["doc_id"], "field": r["field"], "tier": r["tier"],
                "annotator_A": r["annotator_A"], "annotator_B": r["annotator_B"],
                "basis": r["basis"],
                "recommendation_source": "AI-prepared (evidence quoted from article)" if tier == "T3"
                                         else ("rule R6" if tier == "T2" else "rule"),
                "resolution": how, "final_value": value,
                "decided_by": who, "date": DECISION_DATE,
                "adjudicator_note": r.get("adjudicator_note"),
            })
    # completeness: 30 articles x 12 fields, nothing missing or duplicated
    assert len(ref) == 30, len(ref)
    for doc, fields in ref.items():
        assert sorted(fields) == sorted(FIELDS), (doc, set(FIELDS) ^ set(fields))
    assert len(log) == 360
    ref = {d: {f: ref[d][f] for f in FIELDS} for d in sorted(ref)}
    for d in ref:
        assert ref[d]["studies_tool"].lower() in ("yes", "no"), (d, ref[d]["studies_tool"])
        ref[d]["studies_tool"] = ref[d]["studies_tool"].lower()

    with open(OUT_REF, "w", encoding="utf-8") as f:
        json.dump(ref, f, ensure_ascii=False, indent=2)
    pd.DataFrame(log).sort_values(["doc_id", "field"]).to_csv(OUT_LOG, index=False, encoding="utf-8")

    lg = pd.DataFrame(log)
    yes = sum(v["studies_tool"] == "yes" for v in ref.values())
    print(f"Reference: {len(ref)} articles x {len(FIELDS)} fields; studies_tool yes {yes} / no {len(ref) - yes}")
    print(lg.groupby(["tier", "resolution"]).size().to_string())
    print(f"Wrote {OUT_REF}\nWrote {OUT_LOG}")


if __name__ == "__main__":
    main()
