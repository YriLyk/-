"""Build a lesson-plan Word document from a JSON description.

Usage: python3 build_docx.py plan.json output.docx
See SKILL.md for the JSON format.
"""
import json
import sys

from docx import Document
from docx.enum.section import WD_ORIENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Cm, Pt

FONT = "Times New Roman"


def setup(doc, landscape):
    st = doc.styles["Normal"]
    st.font.name = FONT
    st.font.size = Pt(12)
    st.element.rPr.rFonts.set(qn("w:eastAsia"), FONT)
    for s in doc.sections:
        if landscape:
            s.orientation = WD_ORIENT.LANDSCAPE
            s.page_width, s.page_height = s.page_height, s.page_width
        s.left_margin = s.right_margin = Cm(1.5)
        s.top_margin = s.bottom_margin = Cm(1.5)


def para(doc, text, bold=False, size=None, center=False):
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(3)
    if center:
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run(text)
    r.bold = bold
    if size:
        r.font.size = Pt(size)
    return p


def table(doc, columns, rows):
    t = doc.add_table(rows=1, cols=len(columns))
    t.style = "Table Grid"
    for cell, h in zip(t.rows[0].cells, columns):
        cell.text = ""
        cell.paragraphs[0].add_run(str(h)).bold = True
    for row in rows:
        cells = t.add_row().cells
        for cell, v in zip(cells, row):
            cell.text = str(v)
    for row in t.rows:
        for cell in row.cells:
            for p in cell.paragraphs:
                for r in p.runs:
                    r.font.size = Pt(11)
    doc.add_paragraph()


def main(src, out):
    with open(src, encoding="utf-8") as f:
        plan = json.load(f)
    sections = plan.get("sections", [])
    wide = any(len(s.get("table", {}).get("columns", [])) > 5 for s in sections)
    doc = Document()
    setup(doc, wide)

    para(doc, plan.get("title", "План урока"), bold=True, size=16, center=True)
    for key, value in plan.get("header", []):
        p = doc.add_paragraph()
        p.paragraph_format.space_after = Pt(1)
        p.add_run(f"{key}: ").bold = True
        p.add_run(str(value))
    doc.add_paragraph()

    for s in sections:
        if s.get("page_break"):
            doc.add_page_break()
        if s.get("heading"):
            para(doc, s["heading"], bold=True, size=13)
        if s.get("text"):
            for line in str(s["text"]).split("\n"):
                para(doc, line)
        for b in s.get("bullets", []):
            doc.add_paragraph(str(b), style="List Bullet")
        if s.get("table"):
            table(doc, s["table"]["columns"], s["table"].get("rows", []))

    doc.save(out)
    print(out)


if __name__ == "__main__":
    if len(sys.argv) != 3:
        sys.exit("Usage: build_docx.py plan.json output.docx")
    main(sys.argv[1], sys.argv[2])
