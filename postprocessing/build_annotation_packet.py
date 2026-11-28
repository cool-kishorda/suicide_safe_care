"""Build a blinded annotation packet: one blank workbook per article, the article PDFs, and a Word guide.

  python postprocessing/build_annotation_packet.py --set gold    --packet "<dir>"   # the 20 gold articles
  python postprocessing/build_annotation_packet.py --set heldout --packet "<dir>"   # gold_data/heldout/heldout_sample.csv

Run from the repo root with the project venv. The packet contains no reference answers or pipeline outputs."""
import os
import shutil
import sys
from copy import copy

import openpyxl
from openpyxl.styles import Alignment, Font
from openpyxl.worksheet.datavalidation import DataValidation
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor

TEMPLATE_SRC = "gold_data/Gold-Examples-Annotator1/Gold10.xlsx"  # layout only; answers are cleared
PACKET = None      # set in main()
IDS = []           # article ids, e.g. Gold01.. or HO01..
SOURCES = {}       # id -> source PDF path

# (field, what to record, example)
FIELDS = [
    ("studies_tool",
     "yes if the article uses, evaluates, or reports results from at least one suicide-risk screening or "
     "assessment instrument (see \"What counts as an instrument\"). no if instruments are only mentioned in "
     "passing, or the article only concerns interventions, frameworks/programs, attitude/stigma/literacy "
     "measures, population surveillance surveys, or clinician-training measures.",
     "yes"),
    ("tool_name",
     "The tool's full name followed by its abbreviation. If the article studies more than one tool, list all "
     "of them separated by semicolons. For a review, say it is a review and name the main tools it covers.",
     "Patient Health Questionnaire-9 (PHQ-9); Columbia-Suicide Severity Rating Scale (C-SSRS)"),
    ("tool_type",
     "Start with one word - screening, assessment, or prediction - then add a short qualifier in "
     "parentheses if it helps (format, who administers it, type of study).",
     "screening (4-item self-report questionnaire)"),
    ("clinical_setting",
     "Where the tool was used: type of care setting and, if given, the institution.",
     "Pediatric emergency departments at two urban academic hospitals"),
    ("demographics_summary",
     "3-4 sentences on the participants: age (range, mean), gender, race/ethnicity, and any defining group.",
     "Adolescents aged 12-17 (mean 14.9 years); 61% female; 45% White, 30% Black, 18% Hispanic."),
    ("location",
     "Country where the study was done, with city or region if stated. For a review, describe where the "
     "included studies were done.",
     "Canada (Toronto, Ontario)"),
    ("duration_value",
     "Length of the study itself (not follow-up of the literature), as a number with its unit. Add ~ if "
     "approximate. If it does not apply, write N/A and a short reason.",
     "18 months"),
    ("duration_text",
     "The dates or periods as the article reports them, briefly.",
     "Enrollment March 2019 - August 2020; 6-month follow-up"),
    ("population_size",
     "Total number of participants (N) as a whole number, digits only. For a review, the number of included "
     "studies, and say so in population_text.",
     "452"),
    ("population_text",
     "One short sentence describing who the N is.",
     "N=452 pediatric ED patients aged 12-17"),
    ("medical_conditions",
     "All medical or psychiatric conditions studied, whether stated directly or clearly implied by the sample.",
     "Major depressive disorder; recent suicide attempt; substance use disorder"),
    ("outcome_summary",
     "3-4 sentences on what the study found about the tool: performance (e.g., sensitivity, specificity, "
     "AUC, reliability), main conclusions, and limitations the authors state.",
     "The tool identified 92% of youth who later returned with suicidal behavior (specificity 71%). ..."),
]


# ------------------------------------------------------------------ workbooks
def build_workbooks():
    out_dir = os.path.join(PACKET, "Workbooks")
    os.makedirs(out_dir, exist_ok=True)
    guide_text = {f: (what, ex) for f, what, ex in FIELDS}
    for gid in IDS:
        wb = openpyxl.load_workbook(TEMPLATE_SRC)
        ws = wb.active
        assert ws.title == "ragas_evaluation_results" and ws["B1"].value == "gold_answer"
        for r in range(2, 14):
            ws.cell(r, 2).value = None
            ws.cell(r, 2).alignment = Alignment(wrap_text=True, vertical="top")
        # notes column
        ws["C1"].value = "annotator_notes"
        ws["C1"].font = copy(ws["B1"].font)
        ws["C1"].alignment = copy(ws["B1"].alignment)
        for r in range(2, 14):
            c = ws.cell(r, 3)
            c.font = copy(ws.cell(r, 2).font)
            c.alignment = Alignment(wrap_text=True, vertical="top")
        ws.column_dimensions["B"].width = 100
        ws.column_dimensions["C"].width = 45
        for r in range(2, 14):
            ws.row_dimensions[r].height = 45
        ws.freeze_panes = "B2"
        # dropdown for studies_tool
        dv = DataValidation(type="list", formula1='"yes,no"', allow_blank=False)
        dv.add("B2")
        ws.add_data_validation(dv)
        assert [ws.cell(r, 1).value for r in range(2, 14)] == [f for f, _, _ in FIELDS]

        # read-only field guide sheet
        g = wb.create_sheet("field_guide")
        g.append(["field", "what to record", "example of the format"])
        for c in g[1]:
            c.font = Font(bold=True)
        for r in range(2, 14):
            field = ws.cell(r, 1).value
            what, ex = guide_text[field]
            g.append([field, what, ex])
        g.column_dimensions["A"].width = 22
        g.column_dimensions["B"].width = 90
        g.column_dimensions["C"].width = 50
        for row in g.iter_rows(min_row=2):
            for c in row:
                c.alignment = Alignment(wrap_text=True, vertical="top")
        g.protection.sheet = True
        wb.active = 0
        wb.save(os.path.join(out_dir, f"{gid}.xlsx"))


def copy_articles():
    out_dir = os.path.join(PACKET, "Articles")
    os.makedirs(out_dir, exist_ok=True)
    for gid in IDS:
        shutil.copy2(SOURCES[gid], os.path.join(out_dir, f"{gid}.pdf"))


# ------------------------------------------------------------------ guide
FONT = "Calibri"
ACCENT = RGBColor(0x1F, 0x3A, 0x5F)


def shade(cell, hex_fill):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hex_fill)
    tcPr.append(shd)


def set_cell_margins(table, top=60, bottom=60, left=90, right=90):
    tblPr = table._tbl.tblPr
    mar = OxmlElement("w:tblCellMar")
    for k, v in (("top", top), ("left", left), ("bottom", bottom), ("right", right)):
        e = OxmlElement(f"w:{k}")
        e.set(qn("w:w"), str(v))
        e.set(qn("w:type"), "dxa")
        mar.append(e)
    tblPr.append(mar)


def repeat_header(row):
    trPr = row._tr.get_or_add_trPr()
    e = OxmlElement("w:tblHeader")
    e.set(qn("w:val"), "true")
    trPr.append(e)


def build_guide():
    doc = Document()
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Inches(8.5), Inches(11)
    for side in ("left_margin", "right_margin", "top_margin", "bottom_margin"):
        setattr(sec, side, Inches(1))

    st = doc.styles
    st["Normal"].font.name = FONT
    st["Normal"].font.size = Pt(11)
    st["Normal"].paragraph_format.space_after = Pt(6)
    st["Normal"].element.rPr.rFonts.set(qn("w:eastAsia"), FONT)
    for name, size, before in (("Title", 22, 0), ("Heading 1", 14, 16), ("Heading 2", 12, 10)):
        s = st[name]
        s.font.name = FONT
        s.font.size = Pt(size)
        s.font.bold = True
        s.font.color.rgb = ACCENT
        rfonts = s.element.rPr.find(qn("w:rFonts"))
        if rfonts is None:
            rfonts = OxmlElement("w:rFonts")
            s.element.rPr.append(rfonts)
        for a in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
            rfonts.set(qn(a), FONT)
        for a in ("w:asciiTheme", "w:hAnsiTheme", "w:eastAsiaTheme", "w:cstheme"):
            if rfonts.get(qn(a)) is not None:
                del rfonts.attrib[qn(a)]
        s.paragraph_format.space_before = Pt(before)
        s.paragraph_format.space_after = Pt(6)
        s.paragraph_format.keep_with_next = True

    def para(text, bold_lead=None, style=None):
        p = doc.add_paragraph(style=style)
        if bold_lead:
            p.add_run(bold_lead).bold = True
        p.add_run(text)
        return p

    def bullet(text, bold_lead=None):
        return para(text, bold_lead, style="List Bullet")

    def numbered(text, bold_lead=None):
        return para(text, bold_lead, style="List Number")

    def restart_numbering(p):
        """Give paragraph p (and following List Number paragraphs) a fresh list starting at 1."""
        numbering = doc.part.numbering_part.element
        style_numPr = doc.styles["List Number"].element.pPr.find(qn("w:numPr"))
        old_num_id = style_numPr.find(qn("w:numId")).get(qn("w:val"))
        old_num = [n for n in numbering.findall(qn("w:num")) if n.get(qn("w:numId")) == old_num_id][0]
        abstract_id = old_num.find(qn("w:abstractNumId")).get(qn("w:val"))
        new_id = str(max(int(n.get(qn("w:numId"))) for n in numbering.findall(qn("w:num"))) + 1)
        num = OxmlElement("w:num")
        num.set(qn("w:numId"), new_id)
        a = OxmlElement("w:abstractNumId")
        a.set(qn("w:val"), abstract_id)
        num.append(a)
        ov = OxmlElement("w:lvlOverride")
        ov.set(qn("w:ilvl"), "0")
        so = OxmlElement("w:startOverride")
        so.set(qn("w:val"), "1")
        ov.append(so)
        num.append(ov)
        numbering.append(num)
        return new_id

    def set_num(p, num_id):
        pPr = p._p.get_or_add_pPr()
        numPr = OxmlElement("w:numPr")
        il = OxmlElement("w:ilvl")
        il.set(qn("w:val"), "0")
        ni = OxmlElement("w:numId")
        ni.set(qn("w:val"), num_id)
        numPr.append(il)
        numPr.append(ni)
        pPr.insert(0, numPr) if pPr.find(qn("w:pStyle")) is None else pPr.find(qn("w:pStyle")).addnext(numPr)

    t = doc.add_paragraph("Article Annotation Guide", style="Title")
    sub = doc.add_paragraph()
    r = sub.add_run(f"Independent extraction for {len(IDS)} articles on suicide risk screening tools")
    r.italic = True
    r.font.size = Pt(12)

    doc.add_heading("What you are being asked to do", level=1)
    para(f"Thank you for helping. You will read {len(IDS)} published articles and record 12 facts about each one in a "
         "spreadsheet: which suicide screening or assessment tool the article studies, who it was studied in, "
         "where, for how long, and what was found.")
    para("Your answers will be used as a reference set. They will be compared with answers recorded "
         "separately by other experts and with answers produced by an automated extraction system. For that "
         "comparison to be fair, your work needs to be independent, so please read the ground rules below "
         "before you start.")
    para("Most articles take 20-40 minutes. Reviews and long trials can take longer.")

    doc.add_heading("What is in this packet", level=1)
    bullet(f" the {len(IDS)} articles, {IDS[0]}.pdf to {IDS[-1]}.pdf.", "Articles folder:")
    bullet(f" one blank spreadsheet per article, {IDS[0]}.xlsx to {IDS[-1]}.xlsx. Each spreadsheet also has a "
           "field_guide tab repeating the field definitions from this guide.", "Workbooks folder:")
    bullet(" this document.", "Annotation_Guide.docx:")

    doc.add_heading("Ground rules", level=1)
    bullet(" Do not discuss the articles or your answers with anyone else working on this study, and do not "
           "ask for or look at anyone else's answers.", "Work on your own.")
    bullet(" Record what the article itself reports. Do not fill gaps from other papers, websites, or your own "
           "knowledge of a tool.", "Use only the article.")
    bullet(" Do not use ChatGPT, Claude, Copilot or any other AI tool to read, summarize or answer for you. "
           "The point of this exercise is a human expert's reading.", "No AI tools.")
    bullet(" Every answer cell needs something in it. If a field does not apply or the article does not "
           "report it, write N/A followed by a short reason, for example: N/A - systematic review, no "
           "participant sample.", "Never leave a cell blank.")
    bullet(" If something is unclear, record your best answer in the gold_answer column and explain the doubt "
           "in the annotator_notes column. Keep doubts out of the answer itself.", "Put doubts in the notes column.")

    doc.add_heading("How to fill in a workbook", level=1)
    numbered(f" Open the article (for example {IDS[6]}.pdf) and the matching workbook ({IDS[6]}.xlsx). Always work "
             "on the workbook with the same number as the article.", "Match the numbers.")
    numbered(" Read the whole article, including tables and supplementary text included in the PDF, before "
             "you start writing.", "Read first.")
    numbered(" Fill in column B (gold_answer) for all 12 rows. Do not change column A, rename the sheet, add "
             "rows, or rename the file.", "Fill in column B.")
    numbered(" Use column C (annotator_notes) for anything a reviewer should know: ambiguity, conflicting "
             "numbers in the article, or where you found a figure (e.g., \"N from Table 1, not abstract\").",
             "Add notes if needed.")
    numbered(" Save and close before moving to the next article.", "Save.")

    doc.add_heading("What counts as an instrument", level=1)
    para("Several fields depend on whether an article studies a suicide-risk screening or assessment "
         "instrument. For this task:")
    bullet(" a questionnaire, rating scale, structured interview, or risk-prediction model that produces a "
           "score or classification of suicide risk for an individual person - for example the Columbia-Suicide "
           "Severity Rating Scale, the PHQ-9 suicide item, or a machine-learning model that flags at-risk patients. "
           "General mental-health instruments count when the article uses their suicide-related item or subscale.",
           "Counts:")
    bullet(" suicide-prevention interventions (e.g., safety planning), frameworks, programs or protocols "
           "(e.g., Zero Suicide), attitude, stigma or literacy measures, population surveillance surveys, "
           "measures of clinician or gatekeeper skill, and data or decision-support systems that do not score "
           "an individual's risk.", "Does not count:")
    bullet(" an instrument that is only mentioned in the background or discussion, without being used or "
           "evaluated in the study, does not make studies_tool yes.", "Mentioned only in passing:")
    para("If you are unsure, record your best judgment and explain it in annotator_notes.")

    doc.add_heading("Field definitions", level=1)
    para("The examples show the expected format only. They are not taken from your articles.")
    tbl = doc.add_table(rows=1, cols=3)
    tbl.style = "Table Grid"
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    widths = (Inches(1.45), Inches(3.05), Inches(2.0))
    hdr = tbl.rows[0]
    repeat_header(hdr)
    for cell, text, w in zip(hdr.cells, ("Field", "What to record", "Example of the format"), widths):
        cell.text = ""
        run = cell.paragraphs[0].add_run(text)
        run.bold = True
        run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        shade(cell, "1F3A5F")
        cell.width = w
    for i, (field, what, ex) in enumerate(FIELDS):
        row = tbl.add_row()
        vals = (field, what, ex)
        for j, (cell, val, w) in enumerate(zip(row.cells, vals, widths)):
            cell.width = w
            cell.text = ""
            p = cell.paragraphs[0]
            p.paragraph_format.space_after = Pt(0)
            run = p.add_run(val)
            run.font.size = Pt(10)
            if j == 0:
                run.font.name = "Consolas"
                run.bold = True
            if j == 2:
                run.italic = True
            if i % 2 == 1:
                shade(cell, "EEF2F7")
    set_cell_margins(tbl)
    for row in tbl.rows:
        cs = OxmlElement("w:cantSplit")
        cs.set(qn("w:val"), "true")
        row._tr.get_or_add_trPr().append(cs)
        for idx, w in enumerate(widths):
            row.cells[idx].width = w

    doc.add_heading("Special cases", level=1)
    bullet(" List every tool the article studies in tool_name, separated by semicolons. Describe the "
           "population, setting and findings for the study as a whole.", "More than one tool.")
    bullet(" Answer studies_tool with yes if the review is about screening or assessment tools. In tool_name, "
           "say what kind of review it is and name the main tools covered. Use population_size for the "
           "number of included studies and say so in population_text.", "Systematic, scoping or narrative reviews.")
    bullet(" Answer studies_tool with no, and write N/A with a short reason in tool_name and tool_type. If the "
           "article is about an intervention, framework or other non-instrument, name it in the reason (e.g., "
           "N/A - evaluates the Safety Planning Intervention, not an instrument). Still fill in the other fields "
           "from the article (setting, participants, location and so on).",
           "No tool studied.")
    bullet(" If the abstract and the body disagree, use the body (usually the main results table) and say "
           "which number you used in annotator_notes.", "Numbers that disagree.")
    bullet(" If the article only gives dates, work out the length (e.g., January 2018 - June 2019 = 18 months) "
           "and add ~ if it is approximate.", "Duration given only as dates.")

    doc.add_heading("Returning your work", level=1)
    fresh = restart_numbering(None)
    set_num(numbered(f" Put all {len(IDS)} completed workbooks in one folder. Keep the original file names ({IDS[0]}.xlsx to "
                     f"{IDS[-1]}.xlsx).", "Keep the file names."), fresh)
    set_num(numbered(" Zip the folder and send it back to the person who sent you this packet.", "Send it back."), fresh)
    set_num(numbered(" In the same message, include your name, your discipline and role, years of relevant "
             "experience, the date you finished, and roughly how long the whole task took. This is needed "
             "to describe the annotators in the published study.", "Tell us about yourself."), fresh)
    para("If you have a question about the process, ask the person who sent you this packet. Please don't "
         "ask how anyone else answered, and note any question about a specific article in annotator_notes "
         "as well.")

    out = os.path.join(PACKET, "Annotation_Guide.docx")
    doc.core_properties.title = "Article Annotation Guide"
    doc.core_properties.author = ""
    doc.save(out)
    return out


def main():
    global PACKET, IDS, SOURCES
    import argparse
    import pandas as pd
    ap = argparse.ArgumentParser()
    ap.add_argument("--set", choices=["gold", "heldout"], required=True)
    ap.add_argument("--packet", required=True, help="output folder for the packet")
    ap.add_argument("--force", action="store_true", help="rebuild an existing packet folder")
    args = ap.parse_args()
    PACKET = args.packet
    if args.set == "gold":
        IDS = [f"Gold{i:02d}" for i in range(1, 21)]
        SOURCES = {g: f"gold_data/{g}.pdf" for g in IDS}
    else:
        sample = pd.read_csv("gold_data/heldout/heldout_sample.csv")
        IDS = list(sample.heldout_id)
        SOURCES = dict(zip(sample.heldout_id, sample.source_pdf))
    if os.path.exists(PACKET) and not args.force:
        sys.exit(f"{PACKET} already exists; pass --force to rebuild")
    build_workbooks()
    copy_articles()
    print(build_guide())


if __name__ == "__main__":
    main()
