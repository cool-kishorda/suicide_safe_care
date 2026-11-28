"""Held-out adjudication workbook (roadmap C5-C7).

Sorts every article x field pair of Held-out Annotators A and B into one of three tiers:
  T1  auto-resolved    : the two answers are equivalent under a documented formatting rule
                         (rules R1-R5 below); the resolved value is filled in. Audit only.
  T2  same substance   : the field's agreement method says they agree (or free-text
                         similarity is above the chance p95), but the wording differs. Default
                         pick: the more complete (longer) answer, rule R6. The adjudicator
                         confirms in bulk or overrides.
  T3  needs a decision : genuine disagreement, a free-text pair at or below the chance p95,
                         or a pair the method could not compare. Each item carries passages
                         quoted from the article (page-numbered) and, where prepared, a
                         recommended answer with its reasoning. These recommendations come from
                         gold_data/heldout/adjudication_recommendations.csv, prepared with AI
                         assistance. The human adjudicator makes every final call.

Formatting rules (T1):
  R1 identical after normalising case, whitespace and punctuation
  R2 both answers N/A (any wording: "N/A", "not reported", ...)
  R3 studies_tool: same yes/no
  R4 population_size: same integer
  R5 duration_value: same number of months

Also checks the annotators' tool names against the frozen instrument registry (C6).

Output: docs/BMC_Submission/Revision 1/HeldOut_Adjudication_Workbook.xlsx
"""
import json
import re
import sys
from pathlib import Path

import fitz  # PyMuPDF
import pandas as pd
from openpyxl import Workbook
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.datavalidation import DataValidation

sys.path.insert(0, "postprocessing")
from gold_agreement import abbreviations, is_na, parse_int, parse_months  # noqa: E402
from extract_countries import extract_countries  # noqa: E402

DETAIL = "docs/BMC_Submission/Revision 1/Supporting_Material/heldout_agreement_detail.csv"
SUMMARY = "docs/BMC_Submission/Revision 1/Supporting_Material/heldout_agreement_summary.csv"
SAMPLE = "gold_data/heldout/heldout_sample.csv"
NOTES_A = "gold_data/heldout/heldout_annotatorA_notes.json"
NOTES_B = "gold_data/heldout/heldout_annotatorB_notes.json"
RECS = "gold_data/heldout/adjudication_recommendations.csv"
REGISTRY = "data/registry/instrument_registry_v1.csv"
ARTICLES = Path("docs/BMC_Submission/Revision 1/HeldOut_Packet_AnnotatorA/Articles")
OUT = "docs/BMC_Submission/Revision 1/HeldOut_Adjudication_Workbook.xlsx"
OUT_EVIDENCE = "gold_data/heldout/adjudication_evidence.json"

FREE_TEXT = ["clinical_setting", "demographics_summary", "duration_text", "population_text",
             "medical_conditions", "outcome_summary"]


def norm(v) -> str:
    return re.sub(r"[^a-z0-9]+", " ", str(v).lower()).strip()


def auto_rule(field, a, b):
    """Return (rule, resolved_value) if A and B are formatting-equivalent, else None."""
    if norm(a) == norm(b):
        return "R1", a
    if is_na(a) and is_na(b):
        return "R2", "N/A"
    if field == "studies_tool" and norm(a) == norm(b):
        return "R3", norm(a)
    if field == "population_size":
        na, nb = parse_int(a), parse_int(b)
        if na is not None and na == nb and not is_na(a) and not is_na(b):
            return "R4", str(na)
    if field == "duration_value":
        (ma, _), (mb, _) = parse_months(a), parse_months(b)
        if ma is not None and ma == mb:
            return "R5", a
    return None


# ------------------------------------------------------------------ evidence
_PAGES = {}


def pages(doc_id):
    if doc_id not in _PAGES:
        with fitz.open(ARTICLES / f"{doc_id}.pdf") as d:
            _PAGES[doc_id] = [re.sub(r"\s+", " ", p.get_text()) for p in d]
    return _PAGES[doc_id]


def search_terms(field, a, b):
    terms = set()
    for v in (a, b):
        s = str(v)
        terms |= {t for t in re.findall(r"\d[\d,\.]{1,}", s) if len(t.replace(",", "")) >= 2}
        terms |= abbreviations(s)
        terms |= {c for c in extract_countries(s)}
        if field in ("tool_name", "tool_type", "studies_tool"):
            terms |= set(re.findall(r"\b[A-Z][A-Za-z\-]{2,}(?: [A-Z][A-Za-z\-]{2,}){1,4}", s))
        if field in ("duration_value", "duration_text"):
            terms |= set(re.findall(r"\b(?:19|20)\d\d\b", s))
            terms |= {m for m in re.findall(r"\b(January|February|March|April|May|June|July|August|"
                                            r"September|October|November|December)\b", s)}
    terms |= {{"location": "conducted in", "duration_value": "follow-up",
                "population_size": "participants", "studies_tool": "screen"}.get(field, "")}
    return sorted(t for t in terms if t and len(t) >= 2)


def find_passages(doc_id, terms, max_hits=4, width=230):
    hits, seen = [], set()
    for t in terms:
        pat = re.escape(t).replace("\\,", ",?") if re.match(r"\d", t) else re.escape(t)
        for pno, text in enumerate(pages(doc_id), 1):
            for m in re.finditer(pat, text, flags=0 if t.isupper() else re.IGNORECASE):
                key = (pno, m.start() // 400)
                if key in seen:
                    continue
                seen.add(key)
                s, e = max(0, m.start() - width), min(len(text), m.end() + width)
                hits.append(f"p.{pno} [{t}]: …{text[s:e].strip()}…")
                break
            if len(hits) >= max_hits:
                return hits
    return hits


# ------------------------------------------------------------------ registry check (C6)
def registry_check(a_all, b_all):
    reg = pd.read_csv(REGISTRY)
    reg_abbr = {}
    for n in reg.canonical_tool_name:
        for ab in abbreviations(n) or {norm(n)}:
            reg_abbr.setdefault(ab, n)
    rows = []
    for doc in sorted(a_all):
        for who, data in (("A", a_all), ("B", b_all)):
            v = data[doc]["tool_name"]
            if is_na(v):
                continue
            found = abbreviations(v)
            matched = sorted({reg_abbr[x] for x in found if x in reg_abbr})
            unmatched = sorted(x for x in found if x not in reg_abbr)
            rows.append({"doc_id": doc, "annotator": who, "tool_name": v,
                         "registry_matches": "; ".join(matched),
                         "abbreviations_not_in_registry": "; ".join(unmatched),
                         "check": "OK" if matched and not unmatched else
                                  ("REVIEW: no registry instrument recognised" if not matched else
                                   "REVIEW: some named tools are not in the registry")})
    return pd.DataFrame(rows)


# ------------------------------------------------------------------ workbook
HEADER_FILL = PatternFill("solid", fgColor="1F4E79")
INPUT_FILL = PatternFill("solid", fgColor="FFF2CC")
THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
WRAP = Alignment(wrap_text=True, vertical="top")


def write_sheet(wb, title, df, widths, input_cols=(), dropdown=None):
    ws = wb.create_sheet(title)
    for j, c in enumerate(df.columns, 1):
        cell = ws.cell(row=1, column=j, value=c)
        cell.fill, cell.font, cell.alignment, cell.border = HEADER_FILL, Font(bold=True, color="FFFFFF"), WRAP, BORDER
    for i, row in enumerate(df.itertuples(index=False), 2):
        for j, v in enumerate(row, 1):
            if isinstance(v, float) and pd.isna(v):
                v = None
            if isinstance(v, str):
                v = ILLEGAL_CHARACTERS_RE.sub("", v)
            cell = ws.cell(row=i, column=j, value=v)
            cell.alignment, cell.border = WRAP, BORDER
            if df.columns[j - 1] in input_cols:
                cell.fill = INPUT_FILL
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[ws.cell(row=1, column=j).column_letter].width = w
    ws.freeze_panes = "C2"
    if len(df):
        ws.auto_filter.ref = f"A1:{ws.cell(row=1, column=len(df.columns)).column_letter}{len(df) + 1}"
    if dropdown and len(df):
        col, options = dropdown
        dv = DataValidation(type="list", formula1='"' + ",".join(options) + '"', allow_blank=True)
        ws.add_data_validation(dv)
        letter = ws.cell(row=1, column=list(df.columns).index(col) + 1).column_letter
        dv.add(f"{letter}2:{letter}{len(df) + 1}")
    return ws


def main():
    d = pd.read_csv(DETAIL, keep_default_na=False, na_values=[""])  # keep "N/A" as text
    summ = pd.read_csv(SUMMARY).set_index("field")
    sample = pd.read_csv(SAMPLE).set_index("heldout_id")
    notes_a = json.load(open(NOTES_A, encoding="utf-8"))
    notes_b = json.load(open(NOTES_B, encoding="utf-8"))
    recs = (pd.read_csv(RECS, keep_default_na=False, na_values=[""]).set_index(["doc_id", "field"])
            if Path(RECS).exists() else None)  # keep the answer "N/A" as text

    items, evidence = [], {}
    for r in d.itertuples():
        a, b, f = r.annotator_A, r.annotator_B, r.field
        rule = auto_rule(f, a, b)
        if rule:
            tier, value, why = "T1 auto-resolved", rule[1], f"rule {rule[0]}"
        else:
            if f in FREE_TEXT:
                p95 = summ.loc[f, "chance_baseline_p95"]
                agree = r.semantic_similarity > p95
                why = f"similarity {r.semantic_similarity:.2f} vs chance p95 {p95:.2f}"
            else:
                agree = r.agree is True or str(r.agree) == "True"
                why = f"{r.method}: {r.detail}" if isinstance(r.detail, str) else r.method
            if agree:
                tier = "T2 same substance"
                value = a if len(str(a)) >= len(str(b)) else b
                why += "; R6 default = more complete answer (" + ("A" if value == a else "B") + ")"
            else:
                tier, value = "T3 needs a decision", None
        rec_text, rec_why = None, None
        if recs is not None and (r.doc_id, f) in recs.index:
            rec_text = recs.loc[(r.doc_id, f), "recommended_answer"]
            rec_why = recs.loc[(r.doc_id, f), "rationale"]
        ev = []
        if tier.startswith("T3"):
            ev = find_passages(r.doc_id, search_terms(f, a, b))
            evidence[f"{r.doc_id}.{f}"] = ev
        items.append({
            "doc_id": r.doc_id, "field": f, "tier": tier,
            "title": sample.loc[r.doc_id, "title"],
            "annotator_A": a, "annotator_B": b,
            "note_A": notes_a.get(r.doc_id, {}).get(f), "note_B": notes_b.get(r.doc_id, {}).get(f),
            "basis": why,
            "proposed_value": rec_text if rec_text is not None else value,
            "recommendation_reasoning (AI-prepared)": rec_why,
            "evidence_from_article": "\n\n".join(ev) if ev else None,
            "decision": "Auto (formatting rule)" if tier.startswith("T1") else None,
            "final_value (if Other)": None,
            "adjudicator_note": None,
        })
    df = pd.DataFrame(items)
    Path(OUT_EVIDENCE).write_text(json.dumps(evidence, ensure_ascii=False, indent=2), encoding="utf-8")

    reg = registry_check(
        json.load(open("gold_data/heldout/heldout_annotatorA.json", encoding="utf-8")),
        json.load(open("gold_data/heldout/heldout_annotatorB.json", encoding="utf-8")))

    counts = df.tier.value_counts()
    wb = Workbook()
    ws = wb.active
    ws.title = "Instructions"
    lines = [
        ("Held-out adjudication workbook", True),
        ("", False),
        (f"30 articles x 12 fields = {len(df)} items from Held-out Annotators A and B, sorted into three tiers:", False),
        (f"T3 needs a decision ({counts.get('T3 needs a decision', 0)}): genuine disagreements. Read the quoted evidence, "
         "then choose a decision from the dropdown. 'Other' means you type the answer in final_value.", False),
        (f"T2 same substance ({counts.get('T2 same substance', 0)}): both annotators say the same thing in different words. "
         "proposed_value is the more complete answer. Leave the decision blank to accept it, or choose another option.", False),
        (f"T1 auto-resolved ({counts.get('T1 auto-resolved', 0)}): equivalent under a formatting rule (identical, both N/A, "
         "same number). Shown for audit only.", False),
        ("", False),
        ("The recommendations and evidence passages were prepared with AI assistance (passages are found by "
         "keyword search of the article PDF; page numbers refer to the PDF). You make every final decision; "
         "the 'Registry Check' sheet flags tool names that are not in the instrument registry.", False),
        ("Definition reminder (from the annotation guide): studies_tool = yes if the article uses, evaluates, or "
         "reports results from at least one suicide-risk screening or assessment instrument; no if instruments "
         "are only mentioned in passing, or the article only concerns interventions, frameworks/programs, "
         "attitude/stigma/literacy measures, surveillance surveys, or clinician-training measures.", False),
        ("Articles are in HeldOut_Packet_AnnotatorA/Articles (same PDFs as packet B).", False),
    ]
    for i, (t, bold) in enumerate(lines, 1):
        c = ws.cell(row=i, column=1, value=t)
        c.font = Font(bold=bold, size=13 if i == 1 else 11)
        c.alignment = WRAP
    ws.column_dimensions["A"].width = 130

    opts = ["Accept proposed", "Use A", "Use B", "Other (type in final_value)"]
    widths = [7, 16, 18, 30, 45, 45, 30, 30, 30, 45, 45, 70, 22, 40, 30]
    t3 = df[df.tier.str.startswith("T3")]
    t2 = df[df.tier.str.startswith("T2")]
    t1 = df[df.tier.str.startswith("T1")]
    write_sheet(wb, "T3 Needs Decision", t3, widths,
                input_cols=("decision", "final_value (if Other)", "adjudicator_note"),
                dropdown=("decision", opts))
    write_sheet(wb, "T2 Same Substance", t2.drop(columns=["evidence_from_article"]), widths[:11] + widths[12:],
                input_cols=("decision", "final_value (if Other)", "adjudicator_note"),
                dropdown=("decision", opts))
    write_sheet(wb, "T1 Auto-resolved", t1.drop(columns=["evidence_from_article", "recommendation_reasoning (AI-prepared)"]),
                [7, 16, 18, 30, 45, 45, 25, 25, 20, 45, 22, 30, 30])
    write_sheet(wb, "Registry Check", reg, [7, 10, 60, 50, 30, 40])
    wb.save(OUT)
    print(counts.to_string())
    print(df[df.tier.str.startswith("T3")].groupby("field").size().to_string())
    print("Registry check:", reg.check.value_counts().to_dict())
    print(f"Wrote {OUT}")


if __name__ == "__main__":
    main()
