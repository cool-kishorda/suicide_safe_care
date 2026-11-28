"""Build the domain expert's sign-off workbook for the frozen instrument registry (A4).

Reads data/registry/ (written by build_instrument_registry.py) and writes
docs/BMC_Submission/Revision 1/Registry_SignOff_v1.xlsx with six sheets:
  1. Instructions
  2. Questions: the 17 items that need the expert's decision
  3. Registry: the 151 instruments as the pipeline reads them
  4. All Changes: what happened to each of the 194 pipeline tools
  5. Frequency Check: each registry frequency rebuilt from the pipeline data
  6. Sign-off
"""
import json
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.datavalidation import DataValidation

REG_DIR = Path("data/registry")
OUT = Path("docs/BMC_Submission/Revision 1/Registry_SignOff_v1.xlsx")

NAME_QUESTIONS = [
    ("Plutchika Suicide Risk Scale", "Plutchik’s Suicide Risk Scale",
     "Our source spreadsheet's name, once its garbled characters are repaired, is "
     "\"Plutchik’s Suicide Risk Scale\". \"Plutchika\" looks like a slip."),
    ("Massachusetts Youth Screening Instrument. 2nd Version (MAYSI-2)",
     "Massachusetts Youth Screening Instrument – 2nd Version (MAYSI-2)",
     "Our source spreadsheet's name, once its garbled characters are repaired, uses a dash "
     "before \"2nd Version\", not a full stop."),
]

HEADER_FILL = PatternFill("solid", fgColor="1F4E79")
HEADER_FONT = Font(bold=True, color="FFFFFF")
INPUT_FILL = PatternFill("solid", fgColor="FFF2CC")
FLAG_FILL = PatternFill("solid", fgColor="FCE4D6")
THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
WRAP = Alignment(wrap_text=True, vertical="top")


def write_table(ws, df, widths, input_cols=(), start_row=1):
    for j, col in enumerate(df.columns, 1):
        c = ws.cell(row=start_row, column=j, value=col)
        c.fill, c.font, c.alignment, c.border = HEADER_FILL, HEADER_FONT, WRAP, BORDER
    for i, row in enumerate(df.itertuples(index=False), start_row + 1):
        for j, val in enumerate(row, 1):
            if isinstance(val, float) and pd.isna(val):
                val = None
            c = ws.cell(row=i, column=j, value=val)
            c.alignment, c.border = WRAP, BORDER
            if df.columns[j - 1] in input_cols:
                c.fill = INPUT_FILL
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[ws.cell(row=start_row, column=j).column_letter].width = w
    ws.freeze_panes = ws.cell(row=start_row + 1, column=1)
    ws.auto_filter.ref = f"A{start_row}:{ws.cell(row=start_row, column=len(df.columns)).column_letter}{start_row + len(df)}"


def add_dropdown(ws, col_letter, first, last, options):
    dv = DataValidation(type="list", formula1='"' + ",".join(options) + '"', allow_blank=True)
    ws.add_data_validation(dv)
    dv.add(f"{col_letter}{first}:{col_letter}{last}")


def main():
    reg = pd.read_csv(REG_DIR / "instrument_registry_v1.csv")
    chg = pd.read_csv(REG_DIR / "registry_changes_v1.csv")
    meta = json.loads((REG_DIR / "instrument_registry_v1.meta.json").read_text(encoding="utf-8"))

    wb = Workbook()

    # 1. Instructions
    ws = wb.active
    ws.title = "Instructions"
    lines = [
        ("Instrument registry v1: sign-off", True),
        ("", False),
        (f"This workbook shows your final list of {meta['instruments']} suicide screening/assessment "
         f"instruments ({meta['records']} article-tool records) as the analysis pipeline will now "
         f"read it. It also shows what happened to each of the {meta['pipeline_tools']} tools in "
         f"the original submission.", False),
        ("", False),
        ("What we need from you", True),
        ("1. Sheet \"Questions\": answer the 17 items in the yellow columns. Each needs a "
         "decision from the dropdown, plus a comment if you choose anything other than the "
         "proposal.", False),
        ("   - 15 tools were removed in your final review but were classed as instruments in your "
         "earlier version, so we have no stated reason for them. We have proposed a removal "
         "category for each; please confirm or correct it. These reasons will appear in "
         "Additional file 1 and in our response to Reviewer 2.", False),
        ("   - 2 tool names look like typos introduced when garbled characters were repaired.", False),
        ("2. Sheets \"Registry\", \"All Changes\" and \"Frequency Check\": skim them and note "
         "anything wrong in the comment column. No answer is needed if they are correct.", False),
        ("3. Sheet \"Sign-off\": enter your name and the date.", False),
        ("", False),
        ("How to read the other sheets", True),
        ("Registry: the frozen list, exactly as in your file Additional_file_3_LOINC_151_Suicide_Tools.xlsx.", False),
        ("All Changes: one row for each of the 194 original tools. Outcome is retained, renamed "
         "(spelling or encoding fix), merged (counted under another tool), or removed.", False),
        ("Frequency Check: each registry frequency recounted from the pipeline's article-level "
         "records. Every row should read TRUE in the Match column.", False),
        ("", False),
        (f"Source file checksum (SHA-256): {meta['source_sha256']}", False),
    ]
    for i, (text, bold) in enumerate(lines, 1):
        c = ws.cell(row=i, column=1, value=text)
        c.font = Font(bold=bold, size=13 if i == 1 else 11)
        c.alignment = Alignment(wrap_text=True, vertical="top")
    ws.column_dimensions["A"].width = 120

    # 2. Questions
    ws = wb.create_sheet("Questions")
    proposed = chg[chg.removal_basis.fillna("").str.contains("PROPOSED")]
    q_rows = []
    for n, (_, r) in enumerate(proposed.sort_values("removal_category").iterrows(), 1):
        q_rows.append({
            "#": n,
            "Item type": "Removal reason",
            "Tool (as extracted)": r.pipeline_tool_name,
            "Records": r.pipeline_frequency,
            "Your earlier reference / note": r.reference_or_note,
            "Proposed": r.removal_category,
            "Your decision": None,
            "Your comment / corrected reason": None,
        })
    for cur, prop, why in NAME_QUESTIONS:
        q_rows.append({
            "#": len(q_rows) + 1,
            "Item type": "Tool name",
            "Tool (as extracted)": cur,
            "Records": int(reg.loc[reg.canonical_tool_name == cur, "frequency"].iloc[0]),
            "Your earlier reference / note": why,
            "Proposed": prop,
            "Your decision": None,
            "Your comment / corrected reason": None,
        })
    qdf = pd.DataFrame(q_rows)
    write_table(ws, qdf, [5, 15, 45, 9, 55, 40, 22, 45],
                input_cols=("Your decision", "Your comment / corrected reason"))
    n_rm = len(proposed)
    add_dropdown(ws, "G", 2, 1 + n_rm,
                 ["Agree", "Different reason (see comment)", "Keep in registry"])
    add_dropdown(ws, "G", 2 + n_rm, 1 + len(qdf),
                 ["Use proposed name", "Keep current name", "Other (see comment)"])

    # 3. Registry
    ws = wb.create_sheet("Registry")
    rdf = reg.rename(columns={"rank": "Rank", "canonical_tool_name": "Tool", "scope": "Scope",
                              "frequency": "Frequency",
                              "justification_reference": "Justification / Reference"})
    rdf["Comment (only if wrong)"] = None
    write_table(ws, rdf, [6, 50, 30, 10, 70, 30], input_cols=("Comment (only if wrong)",))

    # 4. All Changes
    ws = wb.create_sheet("All Changes")
    cdf = chg.rename(columns={
        "pipeline_tool_name": "Tool (as extracted)", "pipeline_scope": "Original scope",
        "pipeline_frequency": "Records", "outcome": "Outcome",
        "registry_tool_name": "Registry name", "registry_scope": "Registry scope",
        "scope_changed": "Scope changed?", "removal_category": "Removal category",
        "removal_basis": "Basis", "reference_or_note": "Reference / note"})
    cdf = cdf.sort_values(["Outcome", "Tool (as extracted)"])
    cdf["Comment (only if wrong)"] = None
    write_table(ws, cdf, [45, 22, 9, 11, 45, 22, 10, 35, 30, 60, 30],
                input_cols=("Comment (only if wrong)",))
    for row in ws.iter_rows(min_row=2):
        outcome, basis = row[3].value, row[8].value or ""
        if outcome != "retained" or "PROPOSED" in basis:
            for c in row[:10]:
                c.fill = FLAG_FILL

    # 5. Frequency Check
    ws = wb.create_sheet("Frequency Check")
    kept = chg[chg.outcome != "removed"]
    agg = kept.groupby("registry_tool_name").agg(
        rebuilt=("pipeline_frequency", "sum"),
        sources=("pipeline_tool_name", lambda s: " + ".join(s)))
    fdf = reg.set_index("canonical_tool_name").join(agg)
    fdf = fdf.reset_index()[["rank", "canonical_tool_name", "frequency", "rebuilt", "sources"]]
    fdf["match"] = fdf.frequency == fdf.rebuilt
    fdf.columns = ["Rank", "Tool", "Your frequency", "Recounted from pipeline",
                   "Counted from (extracted names)", "Match"]
    write_table(ws, fdf, [6, 50, 12, 14, 70, 8])
    total_row = len(fdf) + 3
    ws.cell(row=total_row, column=2, value="Total").font = Font(bold=True)
    ws.cell(row=total_row, column=3, value=int(fdf["Your frequency"].sum())).font = Font(bold=True)
    ws.cell(row=total_row, column=4, value=int(fdf["Recounted from pipeline"].sum())).font = Font(bold=True)

    # 6. Sign-off
    ws = wb.create_sheet("Sign-off")
    rows = [
        ("Registry version", meta["version"]),
        ("Instruments / records", f"{meta['instruments']} / {meta['records']}"),
        ("Statement", "I confirm that the Registry sheet is my final list of suicide "
                      "screening/assessment instruments, and that the removal reasons and names "
                      "are correct as answered in the Questions sheet."),
        ("Name", None),
        ("Credentials (degree, role)", None),
        ("Date", None),
    ]
    for i, (k, v) in enumerate(rows, 1):
        ws.cell(row=i, column=1, value=k).font = Font(bold=True)
        c = ws.cell(row=i, column=2, value=v)
        c.alignment = WRAP
        if v is None:
            c.fill, c.border = INPUT_FILL, BORDER
    ws.column_dimensions["A"].width = 28
    ws.column_dimensions["B"].width = 90

    wb.save(OUT)
    print(f"Wrote {OUT}: {len(qdf)} questions, {len(rdf)} registry rows, {len(cdf)} change rows, "
          f"all frequencies match: {bool(fdf['Match'].all())}")


if __name__ == "__main__":
    main()
