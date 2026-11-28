from __future__ import annotations

import io
import json
import math
import re
import zipfile
from collections import Counter
from datetime import datetime
from pathlib import Path

from PIL import Image, ImageDraw, ImageFont
from docx import Document
from docx.enum.section import WD_ORIENT, WD_SECTION
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK, WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor


PROJECT = Path(r"D:\codex\projects\head-alpha-2-0-33")
SOURCE = PROJECT / "source" / "Head_α2.0.33"
ANALYSIS = (
    PROJECT / "analysis" / "head-alpha-2-0-33_analysis_2026-07-30.json"
)
OUTPUT = (
    PROJECT
    / "outputs"
    / "head-alpha-2-0-33_project-report_final_2026-07-30.docx"
)
ARCH_DIAGRAM = (
    PROJECT / "analysis" / "head-alpha-2-0-33_architecture_2026-07-30.png"
)
PLATE_CONTACT = (
    PROJECT / "analysis" / "head-alpha-2-0-33_print-plates_2026-07-30.png"
)

SKILL_ROOT = Path(
    r"C:\Users\666666\.codex\plugins\cache\openai-primary-runtime"
    r"\documents\26.727.11326\skills\documents"
)
TABLE_GEOMETRY_HELPER = SKILL_ROOT / "scripts" / "table_geometry.py"

NAVY = "203748"
BLUE = "2E74B5"
DARK_BLUE = "1F4D78"
GOLD = "A37B2C"
INK = "20262E"
MUTED = "5C6670"
LIGHT_BLUE = "E8EEF5"
LIGHT_GRAY = "F2F4F7"
CALLOUT = "F4F6F9"
PALE_RED = "FCE8E6"
PALE_GOLD = "FFF4D6"
PALE_GREEN = "E7F3EC"
WHITE = "FFFFFF"
RED = "9B1C1C"
GREEN = "2B6B48"


def human_size(value: int) -> str:
    size = float(value)
    for unit in ("B", "KB", "MB", "GB"):
        if size < 1024 or unit == "GB":
            return f"{size:.1f} {unit}" if unit != "B" else f"{int(size)} B"
        size /= 1024
    return f"{size:.1f} GB"


def split_hash(value: str) -> str:
    return value[:32] + "\n" + value[32:]


def local_datetime(epoch: float) -> str:
    return datetime.fromtimestamp(epoch).strftime("%Y-%m-%d %H:%M")


def set_cell_shading(cell, fill: str) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = tc_pr.find(qn("w:shd"))
    if shd is None:
        shd = OxmlElement("w:shd")
        tc_pr.append(shd)
    shd.set(qn("w:fill"), fill)
    shd.set(qn("w:val"), "clear")


def set_cell_margins(cell, top=80, start=120, bottom=80, end=120) -> None:
    tc = cell._tc
    tc_pr = tc.get_or_add_tcPr()
    tc_mar = tc_pr.first_child_found_in("w:tcMar")
    if tc_mar is None:
        tc_mar = OxmlElement("w:tcMar")
        tc_pr.append(tc_mar)
    for margin, value in (("top", top), ("start", start), ("bottom", bottom), ("end", end)):
        node = tc_mar.find(qn(f"w:{margin}"))
        if node is None:
            node = OxmlElement(f"w:{margin}")
            tc_mar.append(node)
        node.set(qn("w:w"), str(value))
        node.set(qn("w:type"), "dxa")


def set_repeat_table_header(row) -> None:
    tr_pr = row._tr.get_or_add_trPr()
    tbl_header = OxmlElement("w:tblHeader")
    tbl_header.set(qn("w:val"), "true")
    tr_pr.append(tbl_header)


def set_table_geometry(table, widths_dxa: list[int], indent_dxa: int = 120) -> None:
    total = sum(widths_dxa)
    table.autofit = False
    table.alignment = WD_TABLE_ALIGNMENT.LEFT
    tbl_pr = table._tbl.tblPr
    tbl_w = tbl_pr.find(qn("w:tblW"))
    if tbl_w is None:
        tbl_w = OxmlElement("w:tblW")
        tbl_pr.append(tbl_w)
    tbl_w.set(qn("w:w"), str(total))
    tbl_w.set(qn("w:type"), "dxa")

    tbl_ind = tbl_pr.find(qn("w:tblInd"))
    if tbl_ind is None:
        tbl_ind = OxmlElement("w:tblInd")
        tbl_pr.append(tbl_ind)
    tbl_ind.set(qn("w:w"), str(indent_dxa))
    tbl_ind.set(qn("w:type"), "dxa")

    grid = table._tbl.tblGrid
    for child in list(grid):
        grid.remove(child)
    for width in widths_dxa:
        col = OxmlElement("w:gridCol")
        col.set(qn("w:w"), str(width))
        grid.append(col)

    for row in table.rows:
        for idx, cell in enumerate(row.cells):
            tc_pr = cell._tc.get_or_add_tcPr()
            tc_w = tc_pr.find(qn("w:tcW"))
            if tc_w is None:
                tc_w = OxmlElement("w:tcW")
                tc_pr.append(tc_w)
            tc_w.set(qn("w:w"), str(widths_dxa[idx]))
            tc_w.set(qn("w:type"), "dxa")
            cell.width = Inches(widths_dxa[idx] / 1440)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            set_cell_margins(cell)


def set_run_font(
    run,
    *,
    ascii_font="Calibri",
    east_asia_font="Microsoft YaHei",
    size=None,
    bold=None,
    italic=None,
    color=None,
) -> None:
    run.font.name = ascii_font
    run._element.get_or_add_rPr().rFonts.set(qn("w:ascii"), ascii_font)
    run._element.get_or_add_rPr().rFonts.set(qn("w:hAnsi"), ascii_font)
    run._element.get_or_add_rPr().rFonts.set(qn("w:eastAsia"), east_asia_font)
    if size is not None:
        run.font.size = Pt(size)
    if bold is not None:
        run.bold = bold
    if italic is not None:
        run.italic = italic
    if color is not None:
        run.font.color.rgb = RGBColor.from_string(color)


def format_paragraph_runs(paragraph, size=10.2, color=INK, bold=None) -> None:
    for run in paragraph.runs:
        set_run_font(run, size=size, color=color, bold=bold)


def set_cell_text(
    cell,
    text,
    *,
    bold=False,
    color=INK,
    size=9.2,
    align=WD_ALIGN_PARAGRAPH.LEFT,
) -> None:
    cell.text = ""
    paragraph = cell.paragraphs[0]
    paragraph.alignment = align
    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.space_after = Pt(0)
    paragraph.paragraph_format.line_spacing = 1.15
    run = paragraph.add_run(str(text) if text is not None else "")
    set_run_font(run, size=size, bold=bold, color=color)


def add_numbering_definition(doc: Document, kind: str) -> int:
    numbering = doc.part.numbering_part.element
    abstract_ids = [
        int(node.get(qn("w:abstractNumId")))
        for node in numbering.findall(qn("w:abstractNum"))
    ]
    num_ids = [int(node.get(qn("w:numId"))) for node in numbering.findall(qn("w:num"))]
    abstract_id = max(abstract_ids, default=0) + 1
    num_id = max(num_ids, default=0) + 1

    abstract = OxmlElement("w:abstractNum")
    abstract.set(qn("w:abstractNumId"), str(abstract_id))
    multi = OxmlElement("w:multiLevelType")
    multi.set(qn("w:val"), "singleLevel")
    abstract.append(multi)
    lvl = OxmlElement("w:lvl")
    lvl.set(qn("w:ilvl"), "0")
    start = OxmlElement("w:start")
    start.set(qn("w:val"), "1")
    lvl.append(start)
    num_fmt = OxmlElement("w:numFmt")
    num_fmt.set(qn("w:val"), "bullet" if kind == "bullet" else "decimal")
    lvl.append(num_fmt)
    lvl_text = OxmlElement("w:lvlText")
    lvl_text.set(qn("w:val"), "•" if kind == "bullet" else "%1.")
    lvl.append(lvl_text)
    suff = OxmlElement("w:suff")
    suff.set(qn("w:val"), "tab")
    lvl.append(suff)
    p_pr = OxmlElement("w:pPr")
    tabs = OxmlElement("w:tabs")
    tab = OxmlElement("w:tab")
    tab.set(qn("w:val"), "num")
    tab.set(qn("w:pos"), "540")
    tabs.append(tab)
    p_pr.append(tabs)
    ind = OxmlElement("w:ind")
    ind.set(qn("w:left"), "540")
    ind.set(qn("w:hanging"), "270")
    p_pr.append(ind)
    spacing = OxmlElement("w:spacing")
    spacing.set(qn("w:after"), "80")
    spacing.set(qn("w:line"), "300")
    spacing.set(qn("w:lineRule"), "auto")
    p_pr.append(spacing)
    lvl.append(p_pr)
    r_pr = OxmlElement("w:rPr")
    fonts = OxmlElement("w:rFonts")
    fonts.set(qn("w:ascii"), "Calibri")
    fonts.set(qn("w:hAnsi"), "Calibri")
    fonts.set(qn("w:eastAsia"), "Microsoft YaHei")
    r_pr.append(fonts)
    lvl.append(r_pr)
    abstract.append(lvl)
    numbering.append(abstract)

    num = OxmlElement("w:num")
    num.set(qn("w:numId"), str(num_id))
    abstract_ref = OxmlElement("w:abstractNumId")
    abstract_ref.set(qn("w:val"), str(abstract_id))
    num.append(abstract_ref)
    numbering.append(num)
    return num_id


def apply_numbering(paragraph, num_id: int) -> None:
    p_pr = paragraph._p.get_or_add_pPr()
    num_pr = p_pr.find(qn("w:numPr"))
    if num_pr is None:
        num_pr = OxmlElement("w:numPr")
        p_pr.append(num_pr)
    ilvl = OxmlElement("w:ilvl")
    ilvl.set(qn("w:val"), "0")
    num_id_el = OxmlElement("w:numId")
    num_id_el.set(qn("w:val"), str(num_id))
    num_pr.append(ilvl)
    num_pr.append(num_id_el)


def add_list_item(doc, text: str, num_id: int, *, bold_lead: str | None = None):
    p = doc.add_paragraph()
    apply_numbering(p, num_id)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.line_spacing = 1.25
    if bold_lead and text.startswith(bold_lead):
        first = p.add_run(bold_lead)
        set_run_font(first, size=10.2, bold=True, color=INK)
        rest = p.add_run(text[len(bold_lead) :])
        set_run_font(rest, size=10.2, color=INK)
    else:
        run = p.add_run(text)
        set_run_font(run, size=10.2, color=INK)
    return p


def add_body(doc, text: str, *, bold_lead: str | None = None, italic=False):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.line_spacing = 1.25
    p.paragraph_format.widow_control = True
    if bold_lead and text.startswith(bold_lead):
        lead = p.add_run(bold_lead)
        set_run_font(lead, size=10.5, bold=True, color=INK)
        rest = p.add_run(text[len(bold_lead) :])
        set_run_font(rest, size=10.5, color=INK, italic=italic)
    else:
        run = p.add_run(text)
        set_run_font(run, size=10.5, color=INK, italic=italic)
    return p


def add_heading(doc, text: str, level=1):
    p = doc.add_paragraph(style=f"Heading {level}")
    p.paragraph_format.keep_with_next = True
    p.add_run(text)
    return p


def add_caption(doc, text: str):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(8)
    p.paragraph_format.keep_with_next = False
    run = p.add_run(text)
    set_run_font(run, size=8.8, italic=True, color=MUTED)
    return p


def shade_paragraph(paragraph, fill: str, left_border: str | None = None):
    p_pr = paragraph._p.get_or_add_pPr()
    shd = p_pr.find(qn("w:shd"))
    if shd is None:
        shd = OxmlElement("w:shd")
        p_pr.append(shd)
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:fill"), fill)
    if left_border:
        p_bdr = p_pr.find(qn("w:pBdr"))
        if p_bdr is None:
            p_bdr = OxmlElement("w:pBdr")
            p_pr.append(p_bdr)
        left = OxmlElement("w:left")
        left.set(qn("w:val"), "single")
        left.set(qn("w:sz"), "18")
        left.set(qn("w:space"), "8")
        left.set(qn("w:color"), left_border)
        p_bdr.append(left)


def add_picture_with_alt(run, path: Path, width, alt: str):
    shape = run.add_picture(str(path), width=width)
    shape._inline.docPr.set("descr", alt)
    shape._inline.docPr.set("title", alt)
    return shape


def add_callout(doc, label: str, text: str, fill=CALLOUT, accent=BLUE):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.08)
    p.paragraph_format.right_indent = Inches(0.08)
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(8)
    p.paragraph_format.line_spacing = 1.2
    shade_paragraph(p, fill, accent)
    label_run = p.add_run(label + "  ")
    set_run_font(label_run, size=10.2, bold=True, color=accent)
    body_run = p.add_run(text)
    set_run_font(body_run, size=10.2, color=INK)
    return p


def add_table(doc, headers, rows, widths, *, font_size=9.0, header_fill=LIGHT_BLUE):
    table = doc.add_table(rows=1, cols=len(headers))
    table.style = "Table Grid"
    set_table_geometry(table, widths)
    header = table.rows[0]
    set_repeat_table_header(header)
    for idx, value in enumerate(headers):
        set_cell_shading(header.cells[idx], header_fill)
        set_cell_text(
            header.cells[idx],
            value,
            bold=True,
            color=NAVY,
            size=font_size,
            align=WD_ALIGN_PARAGRAPH.CENTER,
        )
    for row_values in rows:
        row = table.add_row()
        for idx, value in enumerate(row_values):
            align = (
                WD_ALIGN_PARAGRAPH.CENTER
                if idx == 0 and len(headers) > 2
                else WD_ALIGN_PARAGRAPH.LEFT
            )
            set_cell_text(
                row.cells[idx], value, size=font_size, align=align, color=INK
            )
    doc.add_paragraph().paragraph_format.space_after = Pt(2)
    return table


def add_page_field(paragraph):
    run = paragraph.add_run()
    fld_char_begin = OxmlElement("w:fldChar")
    fld_char_begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = " PAGE "
    fld_char_end = OxmlElement("w:fldChar")
    fld_char_end.set(qn("w:fldCharType"), "end")
    run._r.append(fld_char_begin)
    run._r.append(instr)
    run._r.append(fld_char_end)
    set_run_font(run, size=8.5, color=MUTED)


def configure_document(doc: Document):
    section = doc.sections[0]
    section.orientation = WD_ORIENT.PORTRAIT
    section.page_width = Inches(8.5)
    section.page_height = Inches(11)
    section.top_margin = Inches(1)
    section.bottom_margin = Inches(1)
    section.left_margin = Inches(1)
    section.right_margin = Inches(1)
    section.header_distance = Inches(0.492)
    section.footer_distance = Inches(0.492)
    section.different_first_page_header_footer = True

    styles = doc.styles
    normal = styles["Normal"]
    normal.font.name = "Calibri"
    normal._element.rPr.rFonts.set(qn("w:ascii"), "Calibri")
    normal._element.rPr.rFonts.set(qn("w:hAnsi"), "Calibri")
    normal._element.rPr.rFonts.set(qn("w:eastAsia"), "Microsoft YaHei")
    normal.font.size = Pt(11)
    normal.font.color.rgb = RGBColor.from_string(INK)
    normal.paragraph_format.space_before = Pt(0)
    normal.paragraph_format.space_after = Pt(6)
    normal.paragraph_format.line_spacing = 1.25

    heading_tokens = {
        1: (16, BLUE, 18, 10),
        2: (13, BLUE, 14, 7),
        3: (12, DARK_BLUE, 10, 5),
    }
    for level, (size, color, before, after) in heading_tokens.items():
        style = styles[f"Heading {level}"]
        style.font.name = "Calibri"
        style._element.rPr.rFonts.set(qn("w:ascii"), "Calibri")
        style._element.rPr.rFonts.set(qn("w:hAnsi"), "Calibri")
        style._element.rPr.rFonts.set(qn("w:eastAsia"), "Microsoft YaHei")
        style.font.size = Pt(size)
        style.font.bold = True
        style.font.color.rgb = RGBColor.from_string(color)
        style.paragraph_format.space_before = Pt(before)
        style.paragraph_format.space_after = Pt(after)
        style.paragraph_format.keep_with_next = True
        style.paragraph_format.line_spacing = 1.05

    for style_name in ("Title", "Subtitle"):
        style = styles[style_name]
        style._element.rPr.rFonts.set(qn("w:eastAsia"), "Microsoft YaHei")

    header = section.header
    hp = header.paragraphs[0]
    hp.clear()
    hp.paragraph_format.space_after = Pt(0)
    hp.paragraph_format.tab_stops.add_tab_stop(Inches(6.5))
    left = hp.add_run("ROBOTIC HEAD α2  |  PROJECT TECHNICAL ASSESSMENT")
    set_run_font(left, size=8.2, bold=True, color=MUTED)
    hp.add_run("\t")
    right = hp.add_run("2026-07-30")
    set_run_font(right, size=8.2, color=MUTED)

    first_header = section.first_page_header
    fp = first_header.paragraphs[0]
    fp.clear()

    footer = section.footer
    footer_p = footer.paragraphs[0]
    footer_p.clear()
    footer_p.paragraph_format.space_before = Pt(0)
    footer_p.paragraph_format.space_after = Pt(0)
    footer_p.paragraph_format.tab_stops.add_tab_stop(Inches(5.8))
    left = footer_p.add_run("Internal technical assessment")
    set_run_font(left, size=8.2, color=MUTED)
    footer_p.add_run("\t")
    page_label = footer_p.add_run("Page ")
    set_run_font(page_label, size=8.2, color=MUTED)
    add_page_field(footer_p)

    first_footer = section.first_page_footer
    first_footer.is_linked_to_previous = False
    ffp = first_footer.paragraphs[0]
    ffp.clear()
    ffp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = ffp.add_run("File-based assessment · source files preserved without modification")
    set_run_font(run, size=8.2, color=MUTED)


def make_architecture_diagram():
    canvas = Image.new("RGB", (2048, 840), "white")
    draw = ImageDraw.Draw(canvas)
    title_font = find_font(34)
    box_title_font = find_font(30)
    detail_font = find_font(23)
    label_font = find_font(21)

    def centered_text(rect, text, font, fill, y_offset=0, spacing=6):
        x1, y1, x2, y2 = rect
        bbox = draw.multiline_textbbox((0, 0), text, font=font, spacing=spacing, align="center")
        width = bbox[2] - bbox[0]
        height = bbox[3] - bbox[1]
        draw.multiline_text(
            ((x1 + x2 - width) / 2, (y1 + y2 - height) / 2 + y_offset),
            text,
            font=font,
            fill=fill,
            spacing=spacing,
            align="center",
        )

    def box(rect, title, detail, fill, edge):
        draw.rounded_rectangle(rect, radius=22, fill=fill, outline=edge, width=4)
        x1, y1, x2, y2 = rect
        if detail:
            title_rect = (x1, y1 + 20, x2, y1 + (y2 - y1) * 0.48)
            detail_rect = (x1 + 10, y1 + (y2 - y1) * 0.45, x2 - 10, y2 - 14)
            centered_text(title_rect, title, box_title_font, "#203748")
            centered_text(detail_rect, detail, detail_font, "#4B5661")
        else:
            centered_text(rect, title, detail_font, "#203748")

    def arrow(start, end, label, label_offset=(0, -34)):
        x1, y1 = start
        x2, y2 = end
        draw.line((x1, y1, x2, y2), fill="#66798A", width=5)
        angle = math.atan2(y2 - y1, x2 - x1)
        length = 22
        spread = 0.55
        points = [
            (x2, y2),
            (x2 - length * math.cos(angle - spread), y2 - length * math.sin(angle - spread)),
            (x2 - length * math.cos(angle + spread), y2 - length * math.sin(angle + spread)),
        ]
        draw.polygon(points, fill="#66798A")
        mx = (x1 + x2) / 2 + label_offset[0]
        my = (y1 + y2) / 2 + label_offset[1]
        bbox = draw.textbbox((0, 0), label, font=label_font)
        draw.rectangle(
            (
                mx - (bbox[2] - bbox[0]) / 2 - 8,
                my - 2,
                mx + (bbox[2] - bbox[0]) / 2 + 8,
                my + (bbox[3] - bbox[1]) + 7,
            ),
            fill="white",
        )
        draw.text(
            (mx - (bbox[2] - bbox[0]) / 2, my),
            label,
            font=label_font,
            fill="#485763",
        )

    centered_text((40, 10, 2008, 65), "Robotic Head α2 控制架构", title_font, "#203748")
    box((50, 300, 390, 560), "Windows 控制端", "HeadControlUI.py\nPySide6 + pyserial", "#F4F6F9", "#6A7C8C")
    box((530, 250, 930, 610), "嘴部主控", "MouthMaster.py\n12 路嘴部舵机\nGPIO 4–15", "#E8EEF5", "#2E74B5")
    box((1140, 120, 1480, 350), "眼部控制板", "eyes.py\n6 路舵机", "#E7F3EC", "#2B6B48")
    box((1140, 500, 1480, 730), "眉部控制板", "Brows.py\n4 路舵机", "#FFF4D6", "#A37B2C")
    box((1640, 120, 1980, 350), "眼部机构", "眼球 + 眼睑\n6 自由度", "#F8FBF9", "#2B6B48")
    box((1640, 500, 1980, 730), "眉部机构", "左右眉\n4 路舵机", "#FFFBF1", "#A37B2C")
    box((1120, 755, 1980, 825), "机械系统：8 个打印盘 / 52 个对象模型 / 84 个零件实例", "", "#F2F4F7", "#88939D")
    arrow((390, 430), (530, 430), "USB 串口 115200")
    arrow((930, 340), (1140, 235), "GPIO16/17 · 2 位", (0, -42))
    arrow((930, 520), (1140, 615), "GPIO18/19 · 2 位", (0, 12))
    arrow((1480, 235), (1640, 235), "PWM")
    arrow((1480, 615), (1640, 615), "PWM")
    centered_text(
        (430, 665, 1080, 785),
        "本地主控直接执行嘴部姿态：\n开/合、唇部、舌部、微笑/皱眉、宽/窄",
        label_font,
        "#5C6670",
    )
    ARCH_DIAGRAM.parent.mkdir(parents=True, exist_ok=True)
    canvas.save(ARCH_DIAGRAM, quality=95)


def find_font(size=22):
    candidates = [
        Path(r"C:\Windows\Fonts\msyh.ttc"),
        Path(r"C:\Windows\Fonts\msyhbd.ttc"),
        Path(r"C:\Windows\Fonts\arial.ttf"),
    ]
    for path in candidates:
        if path.exists():
            return ImageFont.truetype(str(path), size=size)
    return ImageFont.load_default()


def make_plate_contact_sheet():
    three_mf = SOURCE / "Printing and Assembly" / "BambuPrintfile.3mf"
    images = []
    with zipfile.ZipFile(three_mf) as package:
        for idx in range(1, 9):
            data = package.read(f"Metadata/plate_{idx}.png")
            images.append(Image.open(io.BytesIO(data)).convert("RGB"))
    cell_w, cell_h = 300, 330
    canvas = Image.new("RGB", (cell_w * 4, cell_h * 2), "white")
    draw = ImageDraw.Draw(canvas)
    font = find_font(24)
    for idx, image in enumerate(images):
        image.thumbnail((280, 280), Image.Resampling.LANCZOS)
        x = (idx % 4) * cell_w + (cell_w - image.width) // 2
        y = (idx // 4) * cell_h + 8
        canvas.paste(image, (x, y))
        label = f"打印盘 {idx + 1}"
        bbox = draw.textbbox((0, 0), label, font=font)
        tx = (idx % 4) * cell_w + (cell_w - (bbox[2] - bbox[0])) // 2
        draw.text((tx, y + image.height + 8), label, font=font, fill="#203748")
    PLATE_CONTACT.parent.mkdir(parents=True, exist_ok=True)
    canvas.save(PLATE_CONTACT, quality=94)


def add_cover(doc: Document, data: dict):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(14)
    p.paragraph_format.space_after = Pt(18)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run("PROJECT TECHNICAL ASSESSMENT")
    set_run_font(run, size=10.5, bold=True, color=GOLD)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_after = Pt(4)
    run = p.add_run("Robotic Head α2")
    set_run_font(run, size=30, bold=True, color=NAVY)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_after = Pt(12)
    run = p.add_run("Head_α2.0.33 项目整理与详细技术评估报告")
    set_run_font(run, size=15, color=DARK_BLUE)

    image_path = SOURCE / "Code" / "image.png"
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_after = Pt(8)
    add_picture_with_alt(
        p.add_run(),
        image_path,
        Inches(2.25),
        "Robotic Head α2 机器人头部参考外观",
    )

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_after = Pt(16)
    run = p.add_run("软件 · 电子设计 · 3D 打印与装配资产")
    set_run_font(run, size=11.5, bold=True, color=MUTED)

    meta_rows = [
        ("评估对象", "Head_2.0.33.zip / Head_α2.0.33"),
        ("评估日期", "2026-07-30"),
        ("评估方式", "文件清点、静态代码审阅、EDA/3MF 包解析、几何统计"),
        ("原始包校验", data["archive"]["sha256"]),
    ]
    for idx, (label, value) in enumerate(meta_rows):
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.25)
        p.paragraph_format.right_indent = Inches(0.25)
        p.paragraph_format.space_before = Pt(3 if idx == 0 else 0)
        p.paragraph_format.space_after = Pt(1)
        p.paragraph_format.line_spacing = 1.1
        shade_paragraph(p, LIGHT_GRAY)
        label_run = p.add_run(f"{label}：")
        set_run_font(label_run, size=9.2, bold=True, color=NAVY)
        display = split_hash(value) if len(value) == 64 else value
        value_run = p.add_run(display)
        set_run_font(value_run, size=9.2, color=INK)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(14)
    p.paragraph_format.space_after = Pt(0)
    run = p.add_run("结论等级：工程原型包（可继续开发，但尚非开箱即用发布版）")
    set_run_font(run, size=11, bold=True, color=RED)
    doc.add_page_break()


def add_executive_summary(doc: Document, data: dict, bullet_id: int):
    add_heading(doc, "执行摘要", 1)
    add_callout(
        doc,
        "核心结论",
        "该压缩包是一套结构完整的机器人头部工程原型资产，覆盖 PC 端控制、三块/三角色 MicroPython 控制逻辑、两套 EasyEDA Pro 板卡设计以及可打印的机械模型。资产足以支持二次开发与样机复现，但缺少运行依赖、装配说明、完整电气验证记录和发布级安全保护，不能直接视为可无风险上电的成品包。",
        fill=CALLOUT,
        accent=NAVY,
    )
    add_body(
        doc,
        f"已归档的原始 ZIP 为 {human_size(data['archive']['bytes'])}，包含 15 个压缩条目；原始有效文件共 {data['inventory_summary']['file_count']} 个，解压总量 {human_size(data['inventory_summary']['total_bytes'])}。本次整理保留原包、保留原始目录层级，并新增结构化分析文件、校验清单和本报告。"
    )
    for text in [
        "系统架构清晰：Windows/PySide6 控制面板通过 115200 bit/s 串口向嘴部主控发送文本命令；嘴部主控直接驱动 12 路舵机，并通过两组 2 位 GPIO 命令线分发眼部和眉部状态。",
        "软件存在一个确定的阻断缺陷：Mouth.py 无法通过语法编译；同时，Brows.py 的自动步进参数和若干姿态角度超出其声明范围，必须在连接舵机前整改。",
        "固件包不自包含：所有 MicroPython 文件依赖 machine 与外部 servo 模块，eyes.py 还依赖 picozero，但压缩包中没有 servo.py、固件镜像、requirements 或烧录说明。",
        "两套 EasyEDA Pro 工程均同时包含原理图、PCB、符号和封装：眼/眉/颈板识别出 21 个有位号器件，嘴板识别出 25 个有位号器件。",
        "Bambu Studio 3MF 包含 8 个打印盘、52 个对象模型、84 个零件实例；预设为 P1S、0.4 mm 喷嘴、0.2 mm 层高、25% 网格填充、6 圈墙、树状支撑。包内没有 G-code，必须在目标设备上重新切片。",
    ]:
        add_list_item(doc, text, bullet_id)
    add_heading(doc, "优先处理建议", 2)
    add_table(
        doc,
        ["优先级", "建议", "完成判据"],
        [
            ("P0", "修复 Mouth.py 语法；为所有舵机输出增加角度限幅、速度限制与安全初始位", "静态编译通过；断开负载的信号测试无越界"),
            ("P0", "确认三块控制板的 5 V 供电路径、共地与舵机峰值电流能力", "完成原理图/PCB 电源审计和限流台架测试"),
            ("P1", "补齐 servo.py、固件版本、依赖和刷写/接线说明", "新电脑与空白 Pico 可按文档复现"),
            ("P1", "移除 COM16 和 image.png 的硬编码，增加端口选择、状态与异常处理", "UI 在端口缺失/重连场景下可恢复"),
            ("P2", "建立 Git 版本库、许可证、BOM 导出、测试记录和发布清单", "可追溯发布包含版本号与校验值"),
        ],
        [1000, 4450, 3910],
        font_size=8.8,
    )


def add_scope_and_structure(doc: Document, data: dict, bullet_id: int):
    add_heading(doc, "1. 评估范围与整理结果", 1)
    add_heading(doc, "1.1 文件整理原则", 2)
    add_body(
        doc,
        "项目统一归入 D:\\codex\\projects\\head-alpha-2-0-33。原始 ZIP 被复制到 archive，原始内容按原层级解压到 source，未对源码、EDA 工程和机械文件做重命名或内容修改。新增产物放在 analysis、outputs 与 scratch 中，与原始资产隔离。"
    )
    add_table(
        doc,
        ["目录", "用途", "当前内容"],
        [
            ("archive/", "原始输入留档", "Head_2.0.33.zip"),
            ("source/", "原始项目内容", "Code、Electronics、Printing and Assembly"),
            ("analysis/", "可复核分析", "JSON、CSV、架构图、打印盘总览图"),
            ("outputs/", "最终交付", "Word/PDF 报告"),
            ("scratch/", "可再生成脚本与 QA 中间文件", "分析脚本、报告构建脚本、渲染检查文件"),
        ],
        [1500, 2650, 5210],
        font_size=9.0,
    )
    add_heading(doc, "1.2 文件构成", 2)
    ext_counts = data["inventory_summary"]["by_extension"]
    rows = [
        ("Python", f"{ext_counts.get('.py', 0)}", "PC 控制端与 MicroPython 控制逻辑"),
        ("PNG", f"{ext_counts.get('.png', 0)}", "控制界面中的机器人头部示意图"),
        ("EasyEDA Pro", f"{ext_counts.get('.epro', 0)}", "眼/眉/颈板与嘴板电子工程"),
        ("STL", f"{ext_counts.get('.stl', 0)}", "全部打印零件的合并几何"),
        ("3MF", f"{ext_counts.get('.3mf', 0)}", "Bambu Studio 多打印盘项目"),
        ("OBJ", f"{ext_counts.get('.obj', 0)}", "完整参考装配模型"),
    ]
    add_table(doc, ["类别", "数量", "用途"], rows, [1800, 900, 6660], font_size=9.2)
    add_heading(doc, "1.3 评估边界", 2)
    for text in [
        "本报告基于文件静态分析，没有连接真实控制板、舵机、电源或打印机。",
        "未在 EasyEDA Pro 中执行 ERC/DRC，也未验证 PCB 走线载流、铜厚、散热和连接器额定值。",
        "未对 STL/OBJ 做逐零件可打印性、干涉、强度或公差仿真；几何尺寸为文件统计与格式推断。",
        "3MF 不含 G-code，因此无法从包内确认最终打印时间、耗材重量与实际设备兼容性。",
    ]:
        add_list_item(doc, text, bullet_id)


def add_architecture(doc: Document, data: dict, bullet_id: int):
    add_heading(doc, "2. 系统架构与工作原理", 1)
    add_body(
        doc,
        "从命令映射、GPIO 分配和控制文件职责可以推断，项目采用“PC 上位机 + 嘴部主控 + 眼部从控 + 眉部从控”的分布式结构。嘴部主控是命令汇聚点，眼部和眉部板通过两位数字编码接收离散状态。该结论是基于源码接口关系的工程推断，硬件实物仍应通过接线图或万用表确认。"
    )
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.keep_with_next = True
    add_picture_with_alt(
        p.add_run(),
        ARCH_DIAGRAM,
        Inches(6.45),
        "Windows 控制端、嘴部主控、眼部与眉部控制板之间的系统架构图",
    )
    add_caption(doc, "图 1｜基于源码与 GPIO 关系复原的控制架构")
    add_heading(doc, "2.1 通信链路", 2)
    for text in [
        "PC → 嘴部主控：USB 串口，硬编码 COM16，115200 bit/s，UTF-8 文本命令，以换行结束。",
        "嘴部主控 → 眼部板：GPIO16/17 两位状态线；00=闭眼，10=睁眼，11=自动眼动，01 未定义。",
        "嘴部主控 → 眉部板：GPIO18/19 两位状态线；00=眉下，11=眉上，01=开心，10=生气。",
        "嘴部主控本地：GPIO4–15 共 12 路舵机，用离散姿态表控制下颌、上下唇、嘴角、舌头和预留执行器。",
    ]:
        add_list_item(doc, text, bullet_id)
    add_heading(doc, "2.2 命令协议", 2)
    command_rows = [
        ("on / off", "板载调试 LED", "MouthMaster"),
        ("eyes_close / eyes_open / eyes_move", "闭眼、睁眼、自动眼动", "Eyes 2 位命令线"),
        ("brows_up / brows_down", "眉上、眉下", "Brows 2 位命令线"),
        ("brows_happy / brows_angry", "开心眉、生气眉", "Brows 2 位命令线"),
        ("mouth_closed / mouth_open", "下颌闭合、打开", "嘴部 2 舵机"),
        ("lips_down / lips_up", "唇部下/上姿态", "嘴部 4 舵机"),
        ("tongue_down / tongue_up", "舌部下/上姿态", "嘴部 1 舵机"),
        ("smile / frown", "微笑/皱眉嘴角", "嘴角 4 舵机"),
        ("wide / narrow", "嘴型宽/窄", "嘴角 4 舵机"),
    ]
    add_table(
        doc,
        ["串口命令", "功能", "执行位置"],
        command_rows,
        [2800, 3260, 3300],
        font_size=8.8,
    )


def add_software(doc: Document, data: dict, bullet_id: int):
    add_heading(doc, "3. 软件与固件评估", 1)
    code = {row["file"]: row for row in data["code"]["files"]}
    add_heading(doc, "3.1 模块职责与可运行性", 2)
    module_rows = [
        ("HeadControlUI.py", "Windows 上位机，20 个按钮发送文本命令并显示示意图", "语法通过；依赖 PySide6、pyserial"),
        ("MouthMaster.py", "串口主控、12 路嘴部舵机、眼/眉命令分发", "语法通过；MicroPython"),
        ("Mouth.py", "嘴部测试/姿态版本", "语法失败；第 104 行 for 无有效循环体"),
        ("eyes.py", "6 路眼球/眼睑控制，含校准、睁闭眼与随机动作", "语法通过；MicroPython"),
        ("Brows.py", "4 路眉部控制，支持四种表情与测试扫动", "语法通过；MicroPython"),
    ]
    add_table(
        doc,
        ["文件", "职责", "状态"],
        module_rows,
        [2100, 4140, 3120],
        font_size=8.8,
    )
    add_callout(
        doc,
        "阻断缺陷 P0",
        "Mouth.py 第 104 行开始的 for s in servos.values(): 循环体全被注释；解析器在第 128 行遇到下一条 if 时报告 expected an indented block。该文件当前不能上传或执行。若它仅是废弃测试稿，应明确移入 legacy；若仍需保留，应加入 pass 或恢复有效逻辑并重新测试。",
        fill=PALE_RED,
        accent=RED,
    )
    add_heading(doc, "3.2 GPIO 与舵机映射", 2)
    add_body(
        doc,
        "以下映射直接来自源码。由于三个控制角色复用了部分 GPIO，必须按独立控制板理解；不要把全部脚本同时部署到同一块 MCU。"
    )
    add_table(
        doc,
        ["控制角色", "信号/执行器", "GPIO", "角度/用途"],
        [
            ("Eyes", "enable / mode", "6 / 1", "输入，上拉；enable 当前未实际生效"),
            ("Eyes", "SDA / SCL", "16 / 17", "两位命令输入，名称并非实际 I²C"),
            ("Eyes", "LR / UD", "8 / 9", "眼球左右 40–140；上下 60–140"),
            ("Eyes", "TL / BL / TR / BR", "13 / 12 / 11 / 10", "四路眼睑，方向与范围不对称"),
            ("Brows", "mode / SDA / SCL", "1 / 16 / 17", "模式与两位命令输入"),
            ("Brows", "LO / LI / RI / RO", "8 / 9 / 13 / 12", "四路眉舵机；声明范围 80–100 或反向"),
            ("MouthMaster", "JL / JR", "4 / 5", "下颌，90→50 与 90→130"),
            ("MouthMaster", "LUL / LUR / LLL / LLR", "6 / 7 / 8 / 9", "上下唇"),
            ("MouthMaster", "CUL / CUR / CLL / CLR", "10 / 11 / 12 / 13", "嘴角与宽窄"),
            ("MouthMaster", "TON / EXA", "14 / 15", "舌头与预留执行器"),
            ("MouthMaster", "Eyes / Brows 位线", "16–17 / 18–19", "四路数字输出"),
        ],
        [1650, 2650, 1550, 3510],
        font_size=8.2,
    )
    add_heading(doc, "3.3 关键代码问题", 2)
    issue_rows = [
        ("P0", "Brows.py 自动模式调用 s.step(90)", "声明舵机行程仅约 20°，90°步长会在约 100 Hz 循环中反复打到两端。", "改为小步长并加速率限制；无负载验证"),
        ("P0", "Brows.py 直接写入 60°/120°", "超出 SCFG 声明的 80–100°范围；move() 未限幅。", "所有输出统一 clamp，按机构重新标定"),
        ("P0", "MouthMaster.py 姿态瞬时跳变", "最多 12 路舵机同步大角度跳转，可能产生冲击与电流尖峰。", "插值轨迹、最大速度、上电安全位、急停"),
        ("P1", "缺少 servo.py", "压缩包内无法独立复现 MicroPython 运行环境。", "归档确切版本、许可证与 API 说明"),
        ("P1", "COM16 与 image.png 相对路径硬编码", "换电脑/工作目录后 UI 可能启动失败或图片丢失。", "端口选择；基于 __file__ 解析资源"),
        ("P1", "串口启动无异常处理与握手", "端口不存在会在 UI 创建前退出；无设备身份确认。", "异常提示、重试、握手、状态栏与日志"),
        ("P2", "eyes.py enable_state 未使用", "使能输入不能真正禁止动作；另有未使用 ADC/Button 与函数。", "明确状态机并清理死代码"),
        ("P2", "输入循环缺少统一节拍", "闭眼/睁眼状态会高频重复写舵机；空串口循环也可能忙等。", "固定调度周期与变化触发更新"),
    ]
    add_table(
        doc,
        ["等级", "问题", "影响", "建议"],
        issue_rows,
        [750, 2300, 3240, 3070],
        font_size=7.9,
        header_fill=LIGHT_GRAY,
    )
    add_heading(doc, "3.4 依赖与建议运行环境", 2)
    add_body(
        doc,
        "PC 端建议使用独立 Python 虚拟环境，安装 PySide6 与 pyserial；控制板端应固定 MicroPython 固件版本，并把与源码匹配的 servo.py、picozero 版本一并归档。源文件没有 requirements.txt、pyproject.toml 或设备固件版本记录，因此目前不能给出严格可复现的版本矩阵。"
    )
    add_table(
        doc,
        ["环境", "依赖", "当前证据", "缺口"],
        [
            ("Windows PC", "Python、PySide6、pyserial", "HeadControlUI.py 导入", "无版本锁定、无安装脚本"),
            ("Mouth/Brows", "MicroPython machine、servo", "machine.Pin / Servo", "servo.py 与固件版本缺失"),
            ("Eyes", "MicroPython machine、servo、picozero", "imports 与 sleep_ms", "picozero 版本与板型未记录"),
            ("接口", "USB 串口 115200", "serial.Serial('COM16', 115200)", "无 VID/PID 识别与握手"),
        ],
        [1550, 2700, 2590, 2520],
        font_size=8.7,
    )


def add_electronics(doc: Document, data: dict, bullet_id: int):
    add_heading(doc, "4. 电子设计评估", 1)
    eyes, mouth = data["electronics"]
    add_body(
        doc,
        "两份 .epro 均为 ZIP 容器化的 EasyEDA Pro 工程，含项目清单、原理图、PCB、符号、封装和 3D/BLOB 资源。项目记录的编辑器版本均为 2.2.37.7，原理图项目名为 Robotic Head α2。"
    )
    add_table(
        doc,
        ["工程", "原理图记录", "PCB 名称", "有位号器件", "符号/封装/设备"],
        [
            (
                "Eyes/Brow/Neck",
                str(eyes["schematic"]["record_counts"].get("COMPONENT")),
                ", ".join(eyes["pcb_names"]),
                str(eyes["designator_count"]),
                f"{eyes['symbol_count']} / {eyes['footprint_count']} / {eyes['device_count']}",
            ),
            (
                "Mouth Board",
                str(mouth["schematic"]["record_counts"].get("COMPONENT")),
                ", ".join(mouth["pcb_names"]),
                str(mouth["designator_count"]),
                f"{mouth['symbol_count']} / {mouth['footprint_count']} / {mouth['device_count']}",
            ),
        ],
        [1900, 1450, 2450, 1450, 2110],
        font_size=8.6,
    )
    add_heading(doc, "4.1 眼/眉/颈板关键器件", 2)
    eye_parts = {row["designator"]: row for row in eyes["bom_components"]}
    eye_keys = [
        "U2",
        "D2",
        "C10",
        "C11",
        "C12",
        "C13",
        "C14",
        "H1",
        "H2",
        "J1",
        "J2",
        "J3",
        "SW1",
    ]
    eye_rows = []
    for ref in eye_keys:
        row = eye_parts.get(ref)
        if not row:
            continue
        part = row.get("manufacturer_part") or row.get("device_title") or ""
        eye_rows.append(
            (
                ref,
                part,
                row.get("value") or "—",
                row.get("supplier_part") or "—",
            )
        )
    add_table(
        doc,
        ["位号", "器件/型号", "值", "LCSC"],
        eye_rows,
        [1100, 4600, 1600, 2060],
        font_size=8.6,
    )
    add_heading(doc, "4.2 嘴板关键器件", 2)
    mouth_parts = {row["designator"]: row for row in mouth["bom_components"]}
    mouth_keys = [
        "U1",
        "U2",
        "U3",
        "U4",
        "U5",
        "U6",
        "U7",
        "U8",
        "U9",
        "U10",
        "C1",
        "C2",
        "C3",
        "C5",
        "C7",
        "C8",
        "D1",
        "D2",
    ]
    mouth_rows = []
    for ref in mouth_keys:
        row = mouth_parts.get(ref)
        if not row:
            continue
        part = row.get("manufacturer_part") or row.get("device_title") or ""
        mouth_rows.append(
            (
                ref,
                part,
                row.get("value") or "—",
                row.get("supplier_part") or "—",
            )
        )
    add_table(
        doc,
        ["位号", "器件/型号", "值", "LCSC"],
        mouth_rows,
        [1100, 4600, 1600, 2060],
        font_size=8.4,
    )
    add_heading(doc, "4.3 电气风险与验证重点", 2)
    add_callout(
        doc,
        "上电前门禁",
        "源码可让多路舵机同时跃迁，而电子包未提供电源预算、保险/限流说明或台架记录。必须先确认 XT60/5 V 电源路径、逻辑与舵机电源是否分域、地线回流、调压器用途和各连接器载流能力；在结论明确前，不应直接接满全部舵机。",
        fill=PALE_RED,
        accent=RED,
    )
    for text in [
        "核对 AMS1117-5.0 与 L78M05 的实际负载。如果它们仅供逻辑电路，需确认舵机 5 V 轨旁路；如果舵机电流经过线性稳压器，则热耗散与电流能力很可能不足。",
        "检查大电解电容的耐压、极性和分布。嘴板包含 1000 µF 与多颗 220 µF，表明设计考虑了瞬态，但仍不能替代电源容量与布线验证。",
        "确认 SS1045/SS34 二极管的方向与功能（反接保护、隔离或续流），并核对压降与峰值电流。",
        "为每块板建立连接器针脚表：电源、地、信号、舵机顺序、GPIO、线色和插接方向；目前包内没有独立接线说明。",
        "在 EasyEDA Pro 中执行 ERC/DRC，导出 BOM、Pick-and-Place、Gerber 与装配图，并记录板版本和修改日期。",
    ]:
        add_list_item(doc, text, bullet_id)


def add_mechanical(doc: Document, data: dict, bullet_id: int):
    add_heading(doc, "5. 机械与 3D 打印资产评估", 1)
    mechanical = data["mechanical"]
    mf = mechanical["three_mf"]
    stl = mechanical["stl"]
    obj = mechanical["obj"]
    add_heading(doc, "5.1 Bambu Studio 3MF", 2)
    add_body(
        doc,
        f"3MF 由 {mf['application']} 于 {mf['creation_date']} 创建，含 {mf['plate_thumbnail_count']} 个打印盘、{mf['object_model_files']} 个对象模型文件、{mf['model_settings_parts']} 个零件实例和 {mf['package_entries']} 个容器条目。包内没有 G-code，因此它是可编辑切片工程而不是直接打印文件。"
    )
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.keep_with_next = True
    add_picture_with_alt(
        p.add_run(),
        PLATE_CONTACT,
        Inches(6.45),
        "Bambu Studio 3MF 中八个打印盘的缩略图总览",
    )
    add_caption(doc, "图 2｜3MF 中 8 个打印盘的缩略图总览")
    settings = mf["selected_settings"]
    add_table(
        doc,
        ["参数", "项目预设", "评估提示"],
        [
            ("打印机/喷嘴", f"{settings.get('printer_model')} / {settings.get('printer_variant')} mm", "更换设备或喷嘴后必须重切片"),
            ("层高", f"{settings.get('layer_height')} mm（首层 {settings.get('initial_layer_print_height')} mm）", "适合功能件；关键配合面需实测"),
            ("填充", f"{settings.get('sparse_infill_density')} {settings.get('sparse_infill_pattern')}", "结构件强度还取决于方向和墙数"),
            ("墙/顶/底", f"{settings.get('wall_loops')} / {settings.get('top_shell_layers')} / {settings.get('bottom_shell_layers')}", "6 圈墙偏重耐用性"),
            ("支撑", f"{settings.get('support_type')}；enable={settings.get('enable_support')}", "逐盘检查接触面和拆除空间"),
            ("底边", f"{settings.get('brim_type')}，{settings.get('brim_width')} mm", "适合提高小件附着"),
            ("材料配置", "PLA 与 TPU 配置并存", "逐盘核对实际耗材、硬度与材料槽"),
            ("热床", settings.get("curr_bed_type"), "设备板材不同时需重新校准"),
        ],
        [1850, 3350, 4160],
        font_size=8.5,
    )
    add_heading(doc, "5.2 几何文件统计", 2)
    stl_dims = " × ".join(f"{value:.1f}" for value in stl["dimensions"])
    obj_dims_mm = " × ".join(f"{value * 1000:.1f}" for value in obj["dimensions"])
    add_table(
        doc,
        ["文件", "几何规模", "包围盒", "用途判断"],
        [
            (
                "AllComponents.stl",
                f"{stl['triangles']:,} 三角面；{human_size(stl['file_bytes'])}",
                f"{stl_dims}（推定 mm）",
                "零件排布总集合；跨度远超 P1S 单盘，不应整体一次打印",
            ),
            (
                "Reference Assembly.obj",
                f"{obj['vertices']:,} 顶点；{obj['faces']:,} 面",
                f"{obj_dims_mm} mm（按米→毫米推定）",
                "完整参考装配；适合 3D Viewer/Blender 检查关系",
            ),
            (
                "BambuPrintfile.3mf",
                f"{mf['object_model_files']} 对象模型；{mf['model_settings_parts']} 零件实例",
                "8 个 256 × 256 mm 级打印盘",
                "实际打印与材料/支撑设置的主入口",
            ),
        ],
        [2000, 2500, 2100, 2760],
        font_size=8.2,
    )
    add_body(
        doc,
        "OBJ 的数值包围盒约为 0.174 × 0.212 × 0.241。若按 Onshape 常见 OBJ 导出尺度理解为米，则成品头部约为 174 × 212 × 241 mm；由于 OBJ 格式本身不强制单位，该换算必须与实体尺寸或 CAD 原始文件交叉确认。"
    )
    add_heading(doc, "5.3 制造前检查", 2)
    for text in [
        "在 Bambu Studio 目标版本或更高兼容版本中逐盘打开，检查丢失模型、修复警告、悬空、薄壁、支撑接口和盘边界。",
        "建立材料映射：刚性结构件默认 PLA/更高温材料，柔性件确认 TPU 硬度、挤出路径与打印速度；不要仅依赖项目中的材料槽名称。",
        "以舵机输出轴、连杆孔、轴承/紧固件孔为关键尺寸，先打印校准件或单个机构；测量间隙后再批量打印。",
        "用 OBJ 参考装配核对零件方向与层级，但以 3MF 中的分盘模型作为切片入口；STL 合并集合主要用于归档/查看。",
        "记录每盘耗材、时长、失败原因和后处理要求，最终形成可重复的打印与装配工艺卡。",
    ]:
        add_list_item(doc, text, bullet_id)


def add_reproduction(doc: Document, data: dict, decimal_id: int, bullet_id: int):
    add_heading(doc, "6. 建议复现与调试流程", 1)
    add_callout(
        doc,
        "安全顺序",
        "先软件、后信号；先单板、后联机；先空载、后连杆；先单舵机、后多舵机；全程使用限流电源并保留物理断电手段。",
        fill=PALE_GOLD,
        accent=GOLD,
    )
    steps = [
        "建立版本基线。核对 archive 中 ZIP 的 SHA-256；把 source 作为只读基线，修订代码放在新的工作分支或副本中。",
        "补齐软件依赖。归档 servo.py、目标 MicroPython UF2/版本、picozero 版本；PC 端创建 requirements.txt 并固定 PySide6、pyserial。",
        "修复 P0 代码。处理 Mouth.py 语法错误，为 SCFG.move() 增加限幅，为所有动作增加插值、最大速度、超时与安全位。",
        "做离线协议测试。用伪串口或串口回环验证 19 个命令、未知命令、断线与重连；UI 不应因 COM 口缺失崩溃。",
        "执行板卡审查。EasyEDA Pro 内运行 ERC/DRC，确认 5 V 轨、电源分域、连接器方向、Pico 引脚和舵机接口。",
        "单板空载上电。断开舵机，仅测量各电源轨与 GPIO 高低电平；用逻辑分析仪核对 2 位命令编码。",
        "单舵机标定。每次只接一路，使用限流电源，从 90°附近以小步长寻找安全范围并记录机械限位。",
        "分系统联调。依次联调眼、眉、嘴，最后连接 PC 控制端；监测 5 V 电压跌落、峰值电流、舵机温升和机构干涉。",
        "打印与装配。逐盘重切片，先打印关键配合件；按装配顺序记录紧固件、轴、线束和零位设定。",
        "建立验收记录。保存固件哈希、板版本、打印配置、BOM、接线图、动作测试结果和异常日志。",
    ]
    for step in steps:
        add_list_item(doc, step, decimal_id)
    add_heading(doc, "6.1 最小验收清单", 2)
    for text in [
        "全部 Python 文件语法检查通过；固件依赖齐全，能在空白控制板上部署。",
        "每路舵机均有软件限位、速度限制与上电安全位；未知命令不会触发动作。",
        "UI 能选择串口、显示连接状态、处理断线并在退出时关闭串口。",
        "眼/眉两位命令编码与硬件实测一致，未定义状态具有安全行为。",
        "满载动作时 5 V 轨无不可接受跌落，稳压器、连接器和线束温升可控。",
        "3MF 每个打印盘在目标切片器中无丢件/越界；材料、支撑和喷嘴配置已确认。",
        "项目包含 README、接线图、BOM、固件版本、装配步骤、许可证与发布校验值。",
    ]:
        add_list_item(doc, text, bullet_id)


def add_roadmap(doc: Document):
    add_heading(doc, "7. 整改路线图", 1)
    add_table(
        doc,
        ["阶段", "目标", "主要任务", "建议产物"],
        [
            ("阶段 0：安全冻结", "避免硬件损伤", "禁用 Brows 自动扫动；修复语法；断开全部舵机", "P0 修复清单、代码补丁、上电门禁"),
            ("阶段 1：可复现", "新环境可部署", "依赖锁定、固件版本、端口配置、资源路径", "README、requirements、firmware/、配置文件"),
            ("阶段 2：单板验证", "电气与信号可信", "ERC/DRC、电源预算、逻辑分析、单舵机标定", "板卡测试报告、针脚表、舵机标定表"),
            ("阶段 3：系统联调", "动作稳定", "轨迹插值、错误处理、日志、急停、满载测试", "联调记录、动作库、故障矩阵"),
            ("阶段 4：发布化", "可制造可维护", "BOM/Gerber、分盘工艺、装配手册、版本与许可", "v2.0.34 或后续可追溯发布包"),
        ],
        [1450, 1800, 3470, 2640],
        font_size=8.5,
    )
    add_heading(doc, "7.1 建议的目标目录", 2)
    add_body(
        doc,
        "后续开发建议在保留 source 只读基线的同时，将可维护版本拆分为 pc-ui、firmware/mouth-master、firmware/eyes、firmware/brows、electronics、mechanical、docs 和 tests。每个固件目录应包含 main.py、servo.py 或依赖说明、板型与 GPIO 表；electronics 应导出 BOM/Gerber；mechanical 应保留原 CAD 来源与打印配置。"
    )
    add_callout(
        doc,
        "版本建议",
        "当前包名含 α2.0.33，适合继续作为原型基线。完成 P0/P1 后再创建新的版本目录，避免直接覆盖本次归档的源文件与原始 ZIP。",
        fill=PALE_GREEN,
        accent=GREEN,
    )


def add_inventory_appendix(doc: Document, data: dict):
    doc.add_page_break()
    add_heading(doc, "附录 A｜原始文件清单与校验值", 1)
    add_body(
        doc,
        "下表列出 source/Head_α2.0.33 中全部 11 个原始文件。SHA-256 完整值同时保存在 analysis/head-alpha-2-0-33_inventory_2026-07-30.csv。"
    )
    rows = []
    for item in data["inventory"]:
        rows.append(
            (
                item["relative_path"],
                human_size(item["bytes"]),
                local_datetime(item["modified_local"]),
                split_hash(item["sha256"]),
            )
        )
    add_table(
        doc,
        ["相对路径", "大小", "修改时间", "SHA-256"],
        rows,
        [3350, 900, 1500, 3610],
        font_size=7.2,
        header_fill=LIGHT_GRAY,
    )
    add_heading(doc, "附录 B｜电子工程 BOM 位号汇总", 1)
    for electronic in data["electronics"]:
        add_heading(doc, electronic["title"], 2)
        rows = []
        for item in electronic["bom_components"]:
            rows.append(
                (
                    item.get("designator") or "",
                    item.get("manufacturer_part") or item.get("device_title") or "—",
                    item.get("value") or "—",
                    item.get("supplier_part") or "—",
                )
            )
        add_table(
            doc,
            ["位号", "器件/型号", "值", "LCSC"],
            rows,
            [1100, 4550, 1650, 2060],
            font_size=8.1,
        )
    add_heading(doc, "附录 C｜证据与限制说明", 1)
    add_body(
        doc,
        "本报告的数据来源仅为归档包及其可解析元数据：Python 源码、EasyEDA Pro 容器中的 project.json/原理图记录、3MF 配置与模型清单、STL/OBJ 几何统计。器件功能和系统拓扑中的推断均已使用“推断、可能、需确认”等限定语。任何上电、打印和制造决策仍应以实物测量、EDA 检查和目标设备切片结果为准。"
    )


def finalize_docx(doc: Document):
    core = doc.core_properties
    core.title = "Robotic Head α2 项目整理与详细技术评估报告"
    core.subject = "Head_α2.0.33 软件、电子与机械资产评估"
    core.author = "Codex"
    core.keywords = "Robotic Head, MicroPython, EasyEDA, Bambu Studio, 3MF"
    core.comments = "Generated from file-based static analysis; source files preserved."
    core.created = datetime(2026, 7, 30, 0, 0, 0)
    core.modified = datetime(2026, 7, 30, 0, 0, 0)

    settings = doc.settings.element
    update_fields = settings.find(qn("w:updateFields"))
    if update_fields is None:
        update_fields = OxmlElement("w:updateFields")
        settings.append(update_fields)
    update_fields.set(qn("w:val"), "true")


def main():
    OUTPUT.parent.mkdir(parents=True, exist_ok=True)
    data = json.loads(ANALYSIS.read_text(encoding="utf-8"))
    make_architecture_diagram()
    make_plate_contact_sheet()

    doc = Document()
    configure_document(doc)
    bullet_id = add_numbering_definition(doc, "bullet")
    decimal_id = add_numbering_definition(doc, "decimal")

    add_cover(doc, data)
    add_executive_summary(doc, data, bullet_id)
    add_scope_and_structure(doc, data, bullet_id)
    add_architecture(doc, data, bullet_id)
    add_software(doc, data, bullet_id)
    add_electronics(doc, data, bullet_id)
    add_mechanical(doc, data, bullet_id)
    add_reproduction(doc, data, decimal_id, bullet_id)
    add_roadmap(doc)
    add_inventory_appendix(doc, data)
    finalize_docx(doc)
    doc.save(OUTPUT)
    print(OUTPUT)


if __name__ == "__main__":
    main()
