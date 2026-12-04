"""Build a lesson-plan Word document from a JSON description.

Usage: python3 build_docx.py plan.json output.docx
See SKILL.md for the JSON format.
"""
import json
import os
import sys

from docx import Document
from docx.enum.section import WD_ORIENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt

FONT = "Times New Roman"


def boxed(doc, text, size):
    """A bold paragraph with a border around it (for the lesson's key rule)."""
    p = para(doc, text, bold=True, size=size, center=True)
    ppr = p._p.get_or_add_pPr()
    borders = OxmlElement("w:pBdr")
    for side in ("top", "left", "bottom", "right"):
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), "18")
        el.set(qn("w:space"), "6")
        el.set(qn("w:color"), "000000")
        borders.append(el)
    ppr.append(borders)


def setup(doc, landscape, size=12):
    st = doc.styles["Normal"]
    st.font.name = FONT
    st.font.size = Pt(size)
    st.element.rPr.rFonts.set(qn("w:eastAsia"), FONT)
    for s in doc.sections:
        if landscape:
            s.orientation = WD_ORIENT.LANDSCAPE
            s.page_width, s.page_height = s.page_height, s.page_width
        s.left_margin = s.right_margin = Cm(1.5)
        s.top_margin = s.bottom_margin = Cm(1.5)


def runs(p, text, bold=False, size=None):
    """Add text to a paragraph; parts wrapped in ^...^ become superscript (x^2^)."""
    for i, part in enumerate(str(text).split("^")):
        if not part:
            continue
        r = p.add_run(part)
        r.bold = bold
        if size:
            r.font.size = Pt(size)
        if i % 2 == 1:
            r.font.superscript = True


def para(doc, text, bold=False, size=None, center=False, style=None):
    p = doc.add_paragraph(style=style)
    p.paragraph_format.space_after = Pt(3)
    if center:
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    runs(p, text, bold, size)
    return p


def table(doc, columns, rows, size=11):
    t = doc.add_table(rows=1, cols=len(columns))
    t.style = "Table Grid"
    for cell, h in zip(t.rows[0].cells, columns):
        runs(cell.paragraphs[0], h, bold=True, size=size)
    for row in rows:
        cells = t.add_row().cells
        for cell, v in zip(cells, row):
            for j, line in enumerate(str(v).split("\n")):
                cp = cell.paragraphs[0] if j == 0 else cell.add_paragraph()
                runs(cp, line, size=size)
    doc.add_paragraph()


def main(src, out):
    with open(src, encoding="utf-8") as f:
        plan = json.load(f)
    sections = plan.get("sections", [])
    wide = plan.get("landscape") or any(
        len(s.get("table", {}).get("columns", [])) > 5 for s in sections
    )
    size = plan.get("font_size", 12)
    doc = Document()
    setup(doc, wide, size)

    para(doc, plan.get("title", "План урока"), bold=True, size=size + 4, center=True)
    for key, value in plan.get("header", []):
        p = doc.add_paragraph()
        p.paragraph_format.space_after = Pt(1)
        runs(p, f"{key}: ", bold=True)
        runs(p, value)
    doc.add_paragraph()

    for s in sections:
        if s.get("page_break"):
            doc.add_page_break()
        if s.get("heading"):
            para(doc, s["heading"], bold=True, size=s.get("heading_size", size + 1),
                 center=s.get("center", False))
        if s.get("text"):
            for line in str(s["text"]).split("\n"):
                para(doc, line, size=s.get("size"), center=s.get("center", False))
        if s.get("highlight"):
            boxed(doc, s["highlight"], size + 2)
        for b in s.get("bullets", []):
            para(doc, b, size=s.get("size", size), style="List Bullet")
        if s.get("image"):
            img = os.path.join(os.path.dirname(os.path.abspath(src)), s["image"])
            doc.add_picture(img, width=Cm(s.get("image_width_cm", 12)))
            doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER
        if s.get("table"):
            table(doc, s["table"]["columns"], s["table"].get("rows", []),
                  s["table"].get("size", min(size, 11) if size <= 12 else size - 4))

    doc.save(out)
    print(out)


if __name__ == "__main__":
    if len(sys.argv) != 3:
        sys.exit("Usage: build_docx.py plan.json output.docx")
    main(sys.argv[1], sys.argv[2])
