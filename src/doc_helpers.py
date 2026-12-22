# -*- coding: utf-8 -*-
"""生成课程论文时复用的 python-docx 排版函数。"""

from __future__ import annotations

from pathlib import Path

from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

BODY_CN = "宋体"
HEAD_CN = "黑体"
BODY_EN = "Times New Roman"
CODE_EN = "Consolas"


def set_run_font(
    run,
    size: float = 12,
    cn: str = BODY_CN,
    en: str = BODY_EN,
    bold: bool = False,
    color: tuple[int, int, int] | None = None,
    italic: bool = False,
):
    run.font.name = en
    r_pr = run._element.get_or_add_rPr()
    r_fonts = r_pr.find(qn("w:rFonts"))
    if r_fonts is None:
        r_fonts = OxmlElement("w:rFonts")
        r_pr.insert(0, r_fonts)
    r_fonts.set(qn("w:ascii"), en)
    r_fonts.set(qn("w:hAnsi"), en)
    r_fonts.set(qn("w:eastAsia"), cn)
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.italic = italic
    if color is not None:
        run.font.color.rgb = RGBColor(*color)
    return run


def shade_paragraph(paragraph, fill: str) -> None:
    p_pr = paragraph._p.get_or_add_pPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill)
    p_pr.append(shd)


def border_paragraph(
    paragraph,
    color: str = "BFBFBF",
    size: int = 4,
    edges: tuple[str, ...] = ("top", "left", "bottom", "right"),
) -> None:
    p_pr = paragraph._p.get_or_add_pPr()
    p_bdr = p_pr.find(qn("w:pBdr"))
    if p_bdr is None:
        p_bdr = OxmlElement("w:pBdr")
        p_pr.append(p_bdr)
    for edge in edges:
        element = OxmlElement(f"w:{edge}")
        element.set(qn("w:val"), "single")
        element.set(qn("w:sz"), str(size))
        element.set(qn("w:space"), "4")
        element.set(qn("w:color"), color)
        p_bdr.append(element)


def shade_cell(cell, fill: str) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill)
    tc_pr.append(shd)


def set_cell_margins(cell, top: int = 50, bottom: int = 50, left: int = 90, right: int = 90) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    tc_mar = OxmlElement("w:tcMar")
    for name, value in [("top", top), ("left", left), ("bottom", bottom), ("right", right)]:
        element = OxmlElement(f"w:{name}")
        element.set(qn("w:w"), str(value))
        element.set(qn("w:type"), "dxa")
        tc_mar.append(element)
    tc_pr.append(tc_mar)


def set_table_borders(table, color: str = "A6A6A6", size: int = 4) -> None:
    tbl_pr = table._tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for edge in ["top", "left", "bottom", "right", "insideH", "insideV"]:
        element = OxmlElement(f"w:{edge}")
        element.set(qn("w:val"), "single")
        element.set(qn("w:sz"), str(size))
        element.set(qn("w:space"), "0")
        element.set(qn("w:color"), color)
        borders.append(element)
    tbl_pr.append(borders)


def set_table_width(table, width_cm: float) -> None:
    tbl_pr = table._tbl.tblPr
    tbl_w = OxmlElement("w:tblW")
    tbl_w.set(qn("w:w"), str(int(width_cm / 2.54 * 1440)))
    tbl_w.set(qn("w:type"), "dxa")
    tbl_pr.append(tbl_w)
    table.autofit = False


def repeat_header(row) -> None:
    tr_pr = row._tr.get_or_add_trPr()
    header = OxmlElement("w:tblHeader")
    header.set(qn("w:val"), "true")
    tr_pr.append(header)
    cant_split = OxmlElement("w:cantSplit")
    tr_pr.append(cant_split)


def no_split(row) -> None:
    tr_pr = row._tr.get_or_add_trPr()
    cant_split = OxmlElement("w:cantSplit")
    tr_pr.append(cant_split)


def add_page_field(paragraph, instr: str = " PAGE ") -> None:
    run = paragraph.add_run()
    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")
    run._r.append(begin)

    run2 = paragraph.add_run()
    ins = OxmlElement("w:instrText")
    ins.set(qn("xml:space"), "preserve")
    ins.text = instr
    run2._r.append(ins)

    run3 = paragraph.add_run()
    sep = OxmlElement("w:fldChar")
    sep.set(qn("w:fldCharType"), "separate")
    run3._r.append(sep)

    run4 = paragraph.add_run("1")

    run5 = paragraph.add_run()
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    run5._r.append(end)
    for item in (run, run2, run3, run4, run5):
        set_run_font(item, size=9, cn=BODY_CN, en=BODY_EN)


def add_heading(doc, text: str, level: int, new_page: bool = False):
    paragraph = doc.add_paragraph()
    if new_page:
        paragraph.paragraph_format.page_break_before = True
    paragraph.paragraph_format.keep_with_next = True
    paragraph.paragraph_format.space_before = Pt(12 if level == 1 else 8)
    paragraph.paragraph_format.space_after = Pt(6 if level == 1 else 3)
    paragraph.paragraph_format.line_spacing = 1.2
    sizes = {1: 16, 2: 14, 3: 12}
    run = paragraph.add_run(text)
    set_run_font(
        run,
        size=sizes.get(level, 12),
        cn=HEAD_CN,
        en="Times New Roman",
        bold=True,
    )
    if level == 1:
        border_paragraph(paragraph, color="A0A0A0", size=4, edges=("bottom",))
    return paragraph


def add_body(
    doc,
    text: str,
    indent: bool = True,
    align=WD_ALIGN_PARAGRAPH.JUSTIFY,
    size: float = 12,
    space_after: float = 4,
    line_spacing: float = 1.5,
    color=None,
):
    paragraph = doc.add_paragraph()
    pf = paragraph.paragraph_format
    pf.line_spacing = line_spacing
    pf.space_before = Pt(0)
    pf.space_after = Pt(space_after)
    if indent:
        pf.first_line_indent = Pt(size * 2)
    paragraph.alignment = align
    run = paragraph.add_run(text)
    set_run_font(run, size=size, color=color)
    return paragraph


def add_rich_body(doc, parts, indent: bool = True, size: float = 12, space_after: float = 4):
    paragraph = doc.add_paragraph()
    pf = paragraph.paragraph_format
    pf.line_spacing = 1.5
    pf.space_before = Pt(0)
    pf.space_after = Pt(space_after)
    if indent:
        pf.first_line_indent = Pt(size * 2)
    paragraph.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    for text, bold, color in parts:
        run = paragraph.add_run(text)
        set_run_font(run, size=size, bold=bold, color=color)
    return paragraph


def add_bullet(doc, text: str, size: float = 12):
    paragraph = doc.add_paragraph()
    pf = paragraph.paragraph_format
    pf.left_indent = Pt(24)
    pf.first_line_indent = Pt(-12)
    pf.line_spacing = 1.5
    pf.space_before = Pt(0)
    pf.space_after = Pt(3)
    paragraph.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    run = paragraph.add_run("• ")
    set_run_font(run, size=size)
    run2 = paragraph.add_run(text)
    set_run_font(run2, size=size)
    return paragraph


def add_caption(doc, text: str, kind: str = "图"):
    paragraph = doc.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    paragraph.paragraph_format.space_before = Pt(2 if kind == "表" else 3)
    paragraph.paragraph_format.space_after = Pt(6 if kind == "图" else 4)
    paragraph.paragraph_format.keep_with_next = kind == "表"
    run = paragraph.add_run(text)
    set_run_font(run, size=10, cn=BODY_CN, en=BODY_EN, bold=(kind == "表"))
    return paragraph


def add_figure(doc, image: str | Path, width_cm: float, caption: str):
    paragraph = doc.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    paragraph.paragraph_format.space_before = Pt(4)
    paragraph.paragraph_format.space_after = Pt(0)
    paragraph.paragraph_format.keep_with_next = True
    run = paragraph.add_run()
    run.add_picture(str(image), width=Cm(width_cm))
    add_caption(doc, caption, "图")


def add_table(
    doc,
    headers,
    rows,
    widths,
    caption: str | None = None,
    font_size: float = 9,
    header_fill: str = "EAF0F4",
    total_row: bool = False,
    align=None,
    keep_together: bool = True,
    first_col_left: bool = True,
):
    if caption:
        add_caption(doc, caption, "表")
    table = doc.add_table(rows=1, cols=len(headers))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.style = "Table Grid"
    set_table_width(table, sum(widths))
    set_table_borders(table, color="A6A6A6", size=4)
    header = table.rows[0]
    repeat_header(header)
    for index, (text, width) in enumerate(zip(headers, widths)):
        cell = header.cells[index]
        cell.width = Cm(width)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        set_cell_margins(cell)
        shade_cell(cell, header_fill)
        paragraph = cell.paragraphs[0]
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        paragraph.paragraph_format.space_before = Pt(0)
        paragraph.paragraph_format.space_after = Pt(0)
        run = paragraph.add_run(str(text))
        set_run_font(run, size=font_size, cn=HEAD_CN, bold=True)

    for row_index, row in enumerate(rows):
        cells = table.add_row().cells
        no_split(table.rows[-1])
        for column_index, (text, width) in enumerate(zip(row, widths)):
            cell = cells[column_index]
            cell.width = Cm(width)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            set_cell_margins(cell)
            if total_row and row_index == len(rows) - 1:
                shade_cell(cell, "F2F2F2")
            paragraph = cell.paragraphs[0]
            paragraph.paragraph_format.space_before = Pt(0)
            paragraph.paragraph_format.space_after = Pt(0)
            paragraph.paragraph_format.line_spacing = 1.05
            if align is None:
                if column_index == 0 and first_col_left:
                    paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
                else:
                    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
            else:
                paragraph.alignment = align
            run = paragraph.add_run(str(text))
            set_run_font(
                run,
                size=font_size,
                cn=BODY_CN,
                bold=(total_row and row_index == len(rows) - 1),
            )
    if keep_together:
        for row in table.rows[:-1]:
            for cell in row.cells:
                for paragraph in cell.paragraphs:
                    paragraph.paragraph_format.keep_with_next = True
    spacer = doc.add_paragraph()
    spacer.paragraph_format.space_before = Pt(0)
    spacer.paragraph_format.space_after = Pt(0)
    spacer.paragraph_format.line_spacing = 0.5
    return table


def add_code_block(doc, code: str, caption: str | None = None, size: float = 8.5):
    if caption:
        paragraph = doc.add_paragraph()
        paragraph.paragraph_format.space_before = Pt(4)
        paragraph.paragraph_format.space_after = Pt(2)
        paragraph.paragraph_format.keep_with_next = True
        run = paragraph.add_run(caption)
        set_run_font(run, size=9.5, cn=HEAD_CN, bold=True)
    paragraph = doc.add_paragraph()
    pf = paragraph.paragraph_format
    pf.left_indent = Cm(0.25)
    pf.right_indent = Cm(0.25)
    pf.space_before = Pt(2)
    pf.space_after = Pt(6)
    pf.line_spacing = 1.0
    pf.keep_together = True
    shade_paragraph(paragraph, "F5F5F5")
    border_paragraph(paragraph, color="D0D0D0", size=4)
    lines = code.strip("\n").split("\n")
    for index, line in enumerate(lines):
        run = paragraph.add_run(line if line else " ")
        set_run_font(run, size=size, cn="宋体", en=CODE_EN)
        if index < len(lines) - 1:
            run.add_break()
    return paragraph


def set_update_fields(doc) -> None:
    settings = doc.settings.element
    update = OxmlElement("w:updateFields")
    update.set(qn("w:val"), "true")
    settings.append(update)
