"""Вёрстка доклада для ученого совета: Times New Roman, курсивные пометки."""

from __future__ import annotations

import re

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Mm, Pt, RGBColor, Twips

from data import UNIVERSITY_SHORT

FONT = "Times New Roman"
INK = "1C1C1C"
NAVY = "0B2545"
NOTE = "8C2F39"
MUTED = "5C6570"
RULE = "C4A46A"
HEAD_FILL = "0B2545"
ZEBRA = "F7F4EE"
PLACEHOLDER = re.compile(r"\{\{(.*?)\}\}", re.DOTALL)


def rgb(value: str) -> RGBColor:
    return RGBColor.from_string(value)


def set_run_font(run, size=14, color=INK, bold=False, italic=False):
    run.font.name = FONT
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = rgb(color)
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.append(rFonts)
    for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rFonts.set(qn(attr), FONT)


def _style_font(style, size, color, bold=False):
    style.font.name = FONT
    style.font.size = Pt(size)
    style.font.bold = bold
    style.font.color.rgb = rgb(color)
    rPr = style.element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.append(rFonts)
    for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rFonts.set(qn(attr), FONT)


def _page_field(paragraph):
    run = paragraph.add_run()
    set_run_font(run, 10, MUTED)
    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = " PAGE "
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    run._r.append(begin)
    run._r.append(instr)
    run._r.append(end)


def _header_footer(container, is_header: bool, header_text: str, footer_text: str):
    p = container.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.space_before = Pt(0)
    if is_header:
        run = p.add_run(header_text)
        set_run_font(run, 10, MUTED, italic=True)
    else:
        run = p.add_run(footer_text + "      ")
        set_run_font(run, 10, MUTED)
        _page_field(p)


def new_doc(header_text: str | None = None, footer_text: str | None = None) -> Document:
    doc = Document()
    section = doc.sections[0]
    section.page_width = Mm(210)
    section.page_height = Mm(297)
    section.left_margin = Cm(2.4)
    section.right_margin = Cm(1.7)
    section.top_margin = Cm(1.8)
    section.bottom_margin = Cm(1.7)
    section.header_distance = Cm(0.6)
    section.footer_distance = Cm(0.5)
    section.different_first_page_header_footer = True
    header_text = header_text or f"{UNIVERSITY_SHORT}  ·  Ученый совет  ·  молодежная политика"
    footer_text = footer_text or "Доклад  ·  2025/26 и перспективы 2026/27"

    normal = doc.styles["Normal"]
    _style_font(normal, 14, INK)
    normal.paragraph_format.space_after = Pt(0)
    normal.paragraph_format.space_before = Pt(0)
    normal.paragraph_format.line_spacing = 1.15

    _header_footer(section.header, True, header_text, footer_text)
    _header_footer(section.footer, False, header_text, footer_text)
    section.first_page_header.paragraphs[0].text = ""
    section.first_page_footer.paragraphs[0].text = ""

    core = doc.core_properties
    core.author = UNIVERSITY_SHORT
    core.title = "Доклад ученому совету о молодежной политике, 2025/26"
    core.language = "ru-RU"
    core.category = "Ученый совет"
    core.subject = "Молодежная политика и воспитательная деятельность"
    return doc


def shade_cell(cell, fill: str):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    for old in tcPr.findall(qn("w:shd")):
        tcPr.remove(old)
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill)
    tcPr.append(shd)


def set_cell_margins(cell, top=40, bottom=40, left=70, right=70):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    for old in tcPr.findall(qn("w:tcMar")):
        tcPr.remove(old)
    tcMar = OxmlElement("w:tcMar")
    for name, val in (("top", top), ("left", left), ("bottom", bottom), ("right", right)):
        node = OxmlElement(f"w:{name}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_widths(table, widths_cm):
    table.autofit = False
    table.allow_autofit = False
    total = sum(widths_cm)
    tbl = table._tbl
    tblPr = tbl.tblPr if tbl.tblPr is not None else OxmlElement("w:tblPr")
    tblW = tblPr.find(qn("w:tblW"))
    if tblW is None:
        tblW = OxmlElement("w:tblW")
        tblPr.append(tblW)
    tblW.set(qn("w:w"), str(int(total * 567)))
    tblW.set(qn("w:type"), "dxa")
    grid = tbl.find(qn("w:tblGrid"))
    if grid is not None:
        for child in list(grid):
            grid.remove(child)
    else:
        grid = OxmlElement("w:tblGrid")
        tblPr.addnext(grid)
    for width in widths_cm:
        gc = OxmlElement("w:gridCol")
        gc.set(qn("w:w"), str(int(width * 567)))
        grid.append(gc)
    for row in table.rows:
        for cell, width in zip(row.cells, widths_cm):
            cell.width = Cm(width)
            tc = cell._tc
            tcPr = tc.get_or_add_tcPr()
            tcW = tcPr.find(qn("w:tcW"))
            if tcW is None:
                tcW = OxmlElement("w:tcW")
                tcPr.append(tcW)
            tcW.set(qn("w:w"), str(int(width * 567)))
            tcW.set(qn("w:type"), "dxa")


def prevent_row_split(row):
    tr = row._tr
    trPr = tr.get_or_add_trPr()
    cant = OxmlElement("w:cantSplit")
    trPr.append(cant)


def rich_runs(paragraph, text, size=14, color=INK, bold=False, center=False):
    if center:
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    parts = PLACEHOLDER.split(text)
    for index, part in enumerate(parts):
        if not part:
            continue
        if index % 2 == 1:
            run = paragraph.add_run("[" + part.strip() + "]")
            set_run_font(run, size, NOTE, italic=True)
        else:
            run = paragraph.add_run(part)
            set_run_font(run, size, color, bold=bold)
    return paragraph


def add_body(doc, text, *, indent=True, space_after=8, space_before=0, size=14, bold=False, center=False, justify=True):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER if center else (
        WD_ALIGN_PARAGRAPH.JUSTIFY if justify else WD_ALIGN_PARAGRAPH.LEFT
    )
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.line_spacing = 1.15
    if indent and not center:
        p.paragraph_format.first_line_indent = Cm(1.25)
    rich_runs(p, text, size=size, bold=bold, center=center)
    return p


def add_heading_text(doc, text, level=1):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.space_before = Pt(16 if level == 1 else 12)
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.line_spacing = 1.08
    p.paragraph_format.keep_with_next = True
    run = p.add_run(text)
    set_run_font(run, 16 if level == 1 else 14, NAVY, bold=True)
    return p


def add_bullet(doc, text):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.left_indent = Cm(1.25)
    p.paragraph_format.first_line_indent = Cm(-0.45)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.line_spacing = 1.12
    rich_runs(p, "–  " + text, size=14)
    return p


def add_caption(doc, text):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    run = p.add_run(text)
    set_run_font(run, 12, NAVY, bold=True, italic=False)
    return p


def cell_text(cell, text, *, size=10, bold=False, color=INK, fill=None, center=False, italic=False):
    if fill:
        shade_cell(cell, fill)
    set_cell_margins(cell)
    cell.vertical_alignment = 1
    p = cell.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER if center else WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.line_spacing = 1.05
    if italic or PLACEHOLDER.search(text):
        rich_runs(p, text, size=size, color=color, bold=bold)
    else:
        run = p.add_run(text)
        set_run_font(run, size, color, bold=bold, italic=italic)


def collect_placeholders(blocks) -> list[str]:
    found = []
    for block in blocks:
        kind = block[0]
        if kind in {"p", "b", "h"}:
            found.extend(PLACEHOLDER.findall(block[1]))
        elif kind == "lines":
            for line in block[1]:
                found.extend(PLACEHOLDER.findall(line))
    return found
