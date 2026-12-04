# -*- coding: utf-8 -*-
"""Генератор комплекта документов по ПДн для ООО (80 работников)."""
import os
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_ALIGN_VERTICAL
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

FONT = "Times New Roman"
GREY = RGBColor(0x55, 0x55, 0x55)
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(ROOT, "docs")
os.makedirs(OUT, exist_ok=True)

ORG = "ООО «________________»"
INN = "9102048706"
HEAD = "_______________________ (директор)"


def _font(run, size=11, bold=False, italic=False, color=None):
    run.font.name = FONT
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.italic = italic
    if color is not None:
        run.font.color.rgb = color
    rpr = run._element.get_or_add_rPr()
    rf = rpr.find(qn("w:rFonts"))
    if rf is None:
        rf = OxmlElement("w:rFonts")
        rpr.append(rf)
    for a in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
        rf.set(qn(a), FONT)
    return run


def add_text(par, text, size=11, bold=False, italic=False, color=None):
    parts = str(text).split("\n")
    for i, part in enumerate(parts):
        if i:
            br_run = par.add_run()
            _font(br_run, size, bold, italic, color)
            br_run.add_break()
        if part:
            _font(par.add_run(part), size, bold, italic, color)
    return par


def new_doc():
    d = Document()
    s = d.sections[0]
    s.page_width, s.page_height = Cm(21), Cm(29.7)
    s.left_margin, s.right_margin = Cm(2.5), Cm(1.5)
    s.top_margin, s.bottom_margin = Cm(1.8), Cm(1.6)
    st = d.styles["Normal"]
    st.font.name = FONT
    st.font.size = Pt(11)
    st.element.rPr.rFonts.set(qn("w:eastAsia"), FONT)
    st.paragraph_format.space_before = Pt(0)
    st.paragraph_format.space_after = Pt(0)
    st.paragraph_format.line_spacing = 1.1
    return d


def P(d, text="", size=11, bold=False, italic=False, align=None, before=0, after=4,
      indent=0, first=1.25, color=None, spacing=1.1):
    p = d.add_paragraph()
    pf = p.paragraph_format
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)
    pf.line_spacing = spacing
    if indent:
        pf.left_indent = Cm(indent)
    if first:
        pf.first_line_indent = Cm(first)
    p.alignment = {"c": WD_ALIGN_PARAGRAPH.CENTER, "r": WD_ALIGN_PARAGRAPH.RIGHT,
                   "j": WD_ALIGN_PARAGRAPH.JUSTIFY}.get(align, WD_ALIGN_PARAGRAPH.JUSTIFY)
    if text:
        add_text(p, text, size, bold, italic, color)
    return p


def H(d, text, size=12, before=10, after=4, align=None):
    p = P(d, text, size=size, bold=True, align=align, before=before, after=after, first=0)
    return p


def TITLE(d, text, sub=None):
    P(d, text, 13, bold=True, align="c", after=2, first=0)
    if sub:
        P(d, sub, 10, italic=True, align="c", after=10, first=0, color=GREY)


def LI(d, items, size=11, sym="— "):
    for it in items:
        p = d.add_paragraph()
        pf = p.paragraph_format
        pf.space_after = Pt(2)
        pf.left_indent = Cm(1.0)
        pf.first_line_indent = Cm(-0.4)
        pf.line_spacing = 1.1
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        add_text(p, sym + it, size)


def TABLE(d, head, rows, widths, size=9.5, hsize=9.5):
    t = d.add_table(rows=1, cols=len(head))
    t.style = "Table Grid"
    t.autofit = False
    for i, h in enumerate(head):
        c = t.rows[0].cells[i]
        c.width = Cm(widths[i])
        c.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        pr = c._tc.get_or_add_tcPr()
        sh = OxmlElement("w:shd")
        sh.set(qn("w:val"), "clear")
        sh.set(qn("w:fill"), "EDEDED")
        pr.append(sh)
        pp = c.paragraphs[0]
        pp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pp.paragraph_format.space_after = Pt(0)
        pp.paragraph_format.line_spacing = 1.0
        add_text(pp, h, hsize, bold=True)
    for row in rows:
        r = t.add_row()
        for i, val in enumerate(row):
            c = r.cells[i]
            c.width = Cm(widths[i])
            pp = c.paragraphs[0]
            pp.paragraph_format.space_after = Pt(0)
            pp.paragraph_format.line_spacing = 1.0
            pp.alignment = WD_ALIGN_PARAGRAPH.LEFT
            add_text(pp, val, size)
    P(d, "", size=4, after=2, first=0)
    return t


def SIGN(d, left=("Директор " + ORG, "_______________ /______________/"),
         right=None, gap=36):
    P(d, "", 6, after=gap, first=0)
    if right:
        t = d.add_table(rows=1, cols=2)
        t.autofit = False
        for i, col in enumerate((left, right)):
            c = t.rows[0].cells[i]
            c.width = Cm(8.5)
            pp = c.paragraphs[0]
            pp.paragraph_format.space_after = Pt(10)
            add_text(pp, col[0], 10.5)
            p2 = c.add_paragraph()
            p2.paragraph_format.space_after = Pt(0)
            add_text(p2, col[1], 10.5)
    else:
        for i, line in enumerate(left):
            P(d, line, 11, after=12 if i == 0 else 0, first=0)


def save(d, name):
    path = os.path.join(OUT, name)
    d.save(path)
    return path
