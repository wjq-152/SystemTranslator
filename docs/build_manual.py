# -*- coding: utf-8 -*-
"""Generate the SystemTranslator executable production manual (.docx)."""
import os
import re
import sys
from datetime import date

from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor, Emu
from PIL import Image, ImageDraw, ImageFont

ROOT = r"D:\AI\deepseek\translator"
DOCS = os.path.join(ROOT, "docs")
ASSETS = os.path.join(DOCS, "manual_assets")
OUTPUT = r"D:\AI\划词翻译可执行文件制作说明书.docx"
os.makedirs(ASSETS, exist_ok=True)

NAVY = RGBColor(0x17, 0x36, 0x5D)
BLUE = RGBColor(0x1F, 0x4E, 0x79)
MIDBLUE = RGBColor(0x2E, 0x75, 0xB6)
DARK = RGBColor(0x26, 0x2B, 0x33)
GRAY = RGBColor(0x5F, 0x6B, 0x7A)
LIGHTGRAY = RGBColor(0x8A, 0x94, 0xA6)
GREEN = RGBColor(0x1E, 0x7B, 0x4F)
RED = RGBColor(0xB4, 0x3C, 0x2E)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)

FONT_CN = "微软雅黑"
FONT_CODE = "Consolas"


def make_fonts_images():
    regular = r"C:\Windows\Fonts\msyh.ttc"
    bold = r"C:\Windows\Fonts\msyhbd.ttc"

    # App icon for the cover.
    size = 256
    icon = Image.new("RGBA", (size, size), (255, 255, 255, 0))
    d = ImageDraw.Draw(icon)
    d.rounded_rectangle((8, 8, size - 8, size - 8), radius=56, fill=(37, 99, 235, 255))
    f = ImageFont.truetype(bold, 132)
    d.text((size // 2, size // 2 - 3), "译", font=f, fill=(255, 255, 255, 255), anchor="mm")
    icon.save(os.path.join(ASSETS, "app_icon.png"))

    # Architecture diagram.
    W, H = 1800, 590
    img = Image.new("RGB", (W, H), "#FFFFFF")
    dr = ImageDraw.Draw(img)
    title_f = ImageFont.truetype(bold, 35)
    body_f = ImageFont.truetype(regular, 23)
    small_f = ImageFont.truetype(regular, 20)
    bottom_f = ImageFont.truetype(regular, 21)
    boxes = [
        ("全局输入层", [
            "鼠标悬停 / 拖选 / 右键",
            "Alt+T 翻译选区",
            "Esc 关闭浮层",
            "WH_MOUSE_LL / WH_KEYBOARD_LL",
        ]),
        ("取词与判定", [
            "UI Automation TextPattern",
            "GetSelection + 剪贴板兜底",
            "中文判断 · 词 / 句 / 段提取",
            "光标位置与前台窗口校验",
        ]),
        ("翻译引擎层", [
            "MyMemory（默认，免费）",
            "DeepSeek（手动「AI 精译」）",
            "分块 / 超时 / 错误提示",
            "本地缓存 translator.cache.json",
        ]),
        ("展示与常驻", [
            "悬浮「译」按钮（44 × 40）",
            "无焦点译文卡片 / 复制",
            "系统托盘 / 配置 / 菜单",
            "WS_EX_NOACTIVATE 不抢焦点",
        ]),
    ]
    margin_x, gap = 75, 50
    box_w, box_h, top = 375, 300, 42
    accent = "#2E75B6"
    for i, (title, lines) in enumerate(boxes):
        x = margin_x + i * (box_w + gap)
        y = top
        dr.rounded_rectangle((x, y, x + box_w, y + box_h), radius=24, fill="#F3F7FC", outline="#C9DAF0", width=3)
        dr.rounded_rectangle((x + 24, y + 24, x + box_w - 24, y + 32), radius=4, fill=accent)
        dr.text((x + 28, y + 48), title, font=title_f, fill="#17365D")
        for j, line in enumerate(lines):
            dr.text((x + 28, y + 118 + j * 43), line, font=body_f, fill="#34495E")
        if i < 3:
            ax = x + box_w + 8
            ay = y + box_h // 2
            ex = x + box_w + gap - 8
            dr.line((ax, ay, ex - 16, ay), fill=accent, width=5)
            dr.polygon([(ex, ay), (ex - 18, ay - 12), (ex - 18, ay + 12)], fill=accent)
            labels = ["事件 / 坐标", "文本 / 语言", "译文"]
            tw = dr.textlength(labels[i], font=small_f)
            dr.text(((ax + ex) / 2 - tw / 2, ay - 38), labels[i], font=small_f, fill="#5B6B7F")
    # Bottom support bar.
    by = 382
    dr.rounded_rectangle((margin_x, by, W - margin_x, by + 92), radius=20, fill="#F5F7FA", outline="#DCE3EC", width=2)
    support = "支撑层：translator.config.json（配置）  ｜  translator.cache.json（缓存）  ｜  translator.log（可选日志）  ｜  exe 完整性标签修正（High）"
    tw = dr.textlength(support, font=bottom_f)
    dr.text(((W - tw) / 2, by + 31), support, font=bottom_f, fill="#3C4B5D")
    arch_path = os.path.join(ASSETS, "architecture.png")
    img.save(arch_path)
    return arch_path


# ---------------------------------------------------------------------------
# python-docx helpers
# ---------------------------------------------------------------------------

def set_cell_shading(cell, fill):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill)
    tcPr.append(shd)


def set_cell_margins(cell, top=80, bottom=80, left=120, right=120):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = tcPr.find(qn("w:tcMar"))
    if tcMar is None:
        tcMar = OxmlElement("w:tcMar")
        tcPr.append(tcMar)
    for side, value in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        node = tcMar.find(qn("w:" + side))
        if node is None:
            node = OxmlElement("w:" + side)
            tcMar.append(node)
        node.set(qn("w:w"), str(value))
        node.set(qn("w:type"), "dxa")


def set_table_borders(table, color="D5DCE6", size=4):
    tbl = table._tbl
    tblPr = tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        element = OxmlElement("w:" + edge)
        element.set(qn("w:val"), "single")
        element.set(qn("w:sz"), str(size))
        element.set(qn("w:space"), "0")
        element.set(qn("w:color"), color)
        borders.append(element)
    tblPr.append(borders)


def set_repeat_header(row):
    trPr = row._tr.get_or_add_trPr()
    tblHeader = OxmlElement("w:tblHeader")
    tblHeader.set(qn("w:val"), "true")
    trPr.append(tblHeader)


def set_row_cant_split(row):
    trPr = row._tr.get_or_add_trPr()
    cantSplit = OxmlElement("w:cantSplit")
    cantSplit.set(qn("w:val"), "true")
    trPr.append(cantSplit)


def set_run_font(run, size=10.5, bold=False, color=DARK, name=FONT_CN, eastasia=FONT_CN, italic=False):
    run.font.name = name
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = color
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    rFonts.set(qn("w:ascii"), name)
    rFonts.set(qn("w:hAnsi"), name)
    rFonts.set(qn("w:eastAsia"), eastasia)
    rFonts.set(qn("w:cs"), name)


def add_rich(paragraph, text, size=10.5, color=DARK, bold_all=False, name=FONT_CN, eastasia=FONT_CN):
    """Add text with **bold** and `code` inline markup."""
    tokens = re.split(r"(\*\*.+?\*\*|`[^`]+`)", text)
    for token in tokens:
        if not token:
            continue
        if token.startswith("**") and token.endswith("**") and len(token) > 4:
            run = paragraph.add_run(token[2:-2])
            set_run_font(run, size=size, bold=True, color=color, name=name, eastasia=eastasia)
        elif token.startswith("`") and token.endswith("`") and len(token) > 2:
            run = paragraph.add_run(token[1:-1])
            set_run_font(run, size=size - 1.0, bold=bold_all, color=RGBColor(0x9C, 0x3D, 0x1F), name=FONT_CODE, eastasia=FONT_CN)
        else:
            run = paragraph.add_run(token)
            set_run_font(run, size=size, bold=bold_all, color=color, name=name, eastasia=eastasia)
    return paragraph


def para(doc, text="", size=10.5, color=DARK, bold=False, align=WD_ALIGN_PARAGRAPH.LEFT,
         space_before=0, space_after=4, line=1.35, first_line_indent=None):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = line
    p.alignment = align
    if first_line_indent is not None:
        p.paragraph_format.first_line_indent = Cm(first_line_indent)
    if text:
        add_rich(p, text, size=size, color=color, bold_all=bold)
    return p


def bullet(doc, text, level=0, size=10.5, color=DARK, space_after=2.5):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Cm(0.55 + 0.55 * level)
    p.paragraph_format.first_line_indent = Cm(-0.35)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.32
    mark = "• " if level == 0 else "– "
    run = p.add_run(mark)
    set_run_font(run, size=size, color=MIDBLUE, bold=True)
    add_rich(p, text, size=size, color=color)
    return p


def numbered(doc, number, text, size=10.5, color=DARK, indent=0.65, space_after=2.5):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Cm(indent)
    p.paragraph_format.first_line_indent = Cm(-indent)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.32
    run = p.add_run(number + " ")
    set_run_font(run, size=size, bold=True, color=MIDBLUE)
    add_rich(p, text, size=size, color=color)
    return p


def add_bottom_border(paragraph, color="2E75B6", size=12, space=4):
    pPr = paragraph._p.get_or_add_pPr()
    pBdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), str(size))
    bottom.set(qn("w:space"), str(space))
    bottom.set(qn("w:color"), color)
    pBdr.append(bottom)
    pPr.append(pBdr)


def add_top_border(paragraph, color="D5DCE6", size=4, space=2):
    pPr = paragraph._p.get_or_add_pPr()
    pBdr = OxmlElement("w:pBdr")
    top = OxmlElement("w:top")
    top.set(qn("w:val"), "single")
    top.set(qn("w:sz"), str(size))
    top.set(qn("w:space"), str(space))
    top.set(qn("w:color"), color)
    pBdr.append(top)
    pPr.append(pBdr)


def heading(doc, text, level):
    p = doc.add_paragraph(style="Heading %d" % level)
    run = p.add_run(text)
    if level == 1:
        set_run_font(run, size=16.5, bold=True, color=NAVY)
    elif level == 2:
        set_run_font(run, size=12.5, bold=True, color=BLUE)
    else:
        set_run_font(run, size=11, bold=True, color=MIDBLUE)
    return p


def caption(doc, text):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(3)
    p.paragraph_format.space_after = Pt(9)
    run = p.add_run(text)
    set_run_font(run, size=9, color=GRAY)
    return p


def add_table(doc, headers, rows, widths=None, font_size=9.2, header_size=9.2,
              header_fill="1F4E79", zebra=True, first_col_bold=False, align_center_cols=None):
    table = doc.add_table(rows=1, cols=len(headers))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    set_table_borders(table)
    header_cells = table.rows[0].cells
    for i, header in enumerate(headers):
        cell = header_cells[i]
        set_cell_shading(cell, header_fill)
        set_cell_margins(cell)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER if (align_center_cols is None or i in align_center_cols or True) else WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.line_spacing = 1.15
        run = p.add_run(header)
        set_run_font(run, size=header_size, bold=True, color=WHITE)
    set_repeat_header(table.rows[0])
    set_row_cant_split(table.rows[0])
    for r_idx, row in enumerate(rows):
        cells = table.add_row().cells
        set_row_cant_split(table.rows[-1])
        for c_idx, value in enumerate(row):
            cell = cells[c_idx]
            set_cell_margins(cell)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            if zebra and r_idx % 2 == 1:
                set_cell_shading(cell, "F3F6FA")
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.18
            if align_center_cols is not None:
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER if c_idx in align_center_cols else WD_ALIGN_PARAGRAPH.LEFT
            else:
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            add_rich(p, str(value), size=font_size, color=DARK, bold_all=(first_col_bold and c_idx == 0))
    if widths:
        for i, width in enumerate(widths):
            table.columns[i].width = Cm(width)
            for row in table.rows:
                row.cells[i].width = Cm(width)
    # Space after table.
    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(0)
    sp.paragraph_format.line_spacing = 0.6
    run = sp.add_run("")
    set_run_font(run, size=4)
    return table


def add_callout(doc, title, body, fill="EAF2FB", title_color=BLUE, border_color="9DC3E6"):
    table = doc.add_table(rows=1, cols=1)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    set_row_cant_split(table.rows[0])
    tblPr = table._tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for edge, sz, color in (("top", 4, border_color), ("bottom", 4, border_color), ("right", 4, border_color), ("left", 28, border_color), ("insideH", 0, "auto"), ("insideV", 0, "auto")):
        el = OxmlElement("w:" + edge)
        el.set(qn("w:val"), "single" if sz else "nil")
        el.set(qn("w:sz"), str(sz))
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), color)
        borders.append(el)
    tblPr.append(borders)
    cell = table.rows[0].cells[0]
    cell.width = Cm(16.6)
    table.columns[0].width = Cm(16.6)
    set_cell_shading(cell, fill)
    set_cell_margins(cell, top=150, bottom=150, left=220, right=200)
    p = cell.paragraphs[0]
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.line_spacing = 1.25
    if title:
        r = p.add_run(title)
        set_run_font(r, size=10, bold=True, color=title_color)
    if body:
        if title:
            p2 = cell.add_paragraph()
        else:
            p2 = p
        p2.paragraph_format.space_before = Pt(0)
        p2.paragraph_format.space_after = Pt(0)
        p2.paragraph_format.line_spacing = 1.3
        add_rich(p2, body, size=9.8, color=DARK)
    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(0)
    sp.paragraph_format.line_spacing = 0.6
    r = sp.add_run("")
    set_run_font(r, size=4)
    return table


def add_code(doc, code, fill="F5F7FA"):
    lines = code.strip("\n").split("\n")
    table = doc.add_table(rows=1, cols=1)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    set_row_cant_split(table.rows[0])
    set_table_borders(table, color="D5DDE7", size=4)
    cell = table.rows[0].cells[0]
    cell.width = Cm(16.6)
    table.columns[0].width = Cm(16.6)
    set_cell_shading(cell, fill)
    set_cell_margins(cell, top=120, bottom=120, left=180, right=160)
    p0 = cell.paragraphs[0]
    first = True
    for line in lines:
        p = p0 if first else cell.add_paragraph()
        first = False
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.line_spacing = 1.05
        run = p.add_run(line if line else " ")
        set_run_font(run, size=8.2, color=RGBColor(0x33, 0x3F, 0x4E), name=FONT_CODE, eastasia=FONT_CN)
    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(0)
    sp.paragraph_format.line_spacing = 0.6
    r = sp.add_run("")
    set_run_font(r, size=4)
    return table


def add_page_number_footer(section):
    footer = section.footer
    p = footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    r = p.add_run("第 ")
    set_run_font(r, size=8.5, color=GRAY)
    run = p.add_run()
    set_run_font(run, size=8.5, color=GRAY)
    fldBegin = OxmlElement("w:fldChar")
    fldBegin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = " PAGE "
    fldSep = OxmlElement("w:fldChar")
    fldSep.set(qn("w:fldCharType"), "separate")
    t = OxmlElement("w:t")
    t.text = "1"
    fldEnd = OxmlElement("w:fldChar")
    fldEnd.set(qn("w:fldCharType"), "end")
    run._r.append(fldBegin)
    run._r.append(instr)
    run._r.append(fldSep)
    run._r.append(t)
    run._r.append(fldEnd)
    r2 = p.add_run(" 页  /  共 ")
    set_run_font(r2, size=8.5, color=GRAY)
    run2 = p.add_run()
    set_run_font(run2, size=8.5, color=GRAY)
    fb = OxmlElement("w:fldChar"); fb.set(qn("w:fldCharType"), "begin")
    ins = OxmlElement("w:instrText"); ins.set(qn("xml:space"), "preserve"); ins.text = " NUMPAGES "
    fs = OxmlElement("w:fldChar"); fs.set(qn("w:fldCharType"), "separate")
    tt = OxmlElement("w:t"); tt.text = "1"
    fe = OxmlElement("w:fldChar"); fe.set(qn("w:fldCharType"), "end")
    run2._r.append(fb); run2._r.append(ins); run2._r.append(fs); run2._r.append(tt); run2._r.append(fe)
    r3 = p.add_run(" 页")
    set_run_font(r3, size=8.5, color=GRAY)


def style_document(doc):
    sec = doc.sections[0]
    sec.page_width = Cm(21.0)
    sec.page_height = Cm(29.7)
    sec.top_margin = Cm(2.15)
    sec.bottom_margin = Cm(1.95)
    sec.left_margin = Cm(2.2)
    sec.right_margin = Cm(2.2)
    sec.header_distance = Cm(1.1)
    sec.footer_distance = Cm(1.0)
    sec.different_first_page_header_footer = True

    normal = doc.styles["Normal"]
    normal.font.name = FONT_CN
    normal.font.size = Pt(10.5)
    normal.font.color.rgb = DARK
    rPr = normal.element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts"); rPr.insert(0, rFonts)
    rFonts.set(qn("w:ascii"), FONT_CN)
    rFonts.set(qn("w:hAnsi"), FONT_CN)
    rFonts.set(qn("w:eastAsia"), FONT_CN)
    rFonts.set(qn("w:cs"), FONT_CN)
    normal.paragraph_format.line_spacing = 1.35
    normal.paragraph_format.space_after = Pt(4)

    for lvl, size in ((1, 16.5), (2, 12.5), (3, 11)):
        st = doc.styles["Heading %d" % lvl]
        st.font.name = FONT_CN
        st.font.size = Pt(size)
        st.font.bold = True
        st.font.color.rgb = NAVY if lvl == 1 else (BLUE if lvl == 2 else MIDBLUE)
        rPr = st.element.get_or_add_rPr()
        rFonts = rPr.find(qn("w:rFonts"))
        if rFonts is None:
            rFonts = OxmlElement("w:rFonts"); rPr.insert(0, rFonts)
        rFonts.set(qn("w:ascii"), FONT_CN)
        rFonts.set(qn("w:hAnsi"), FONT_CN)
        rFonts.set(qn("w:eastAsia"), FONT_CN)
        pf = st.paragraph_format
        if lvl == 1:
            pf.page_break_before = False
            pf.space_before = Pt(20)
            pf.space_after = Pt(10)
            pf.keep_with_next = True
        elif lvl == 2:
            pf.space_before = Pt(12)
            pf.space_after = Pt(5)
            pf.keep_with_next = True
        else:
            pf.space_before = Pt(8)
            pf.space_after = Pt(3)
            pf.keep_with_next = True
    # Border under Heading 1.
    h1 = doc.styles["Heading 1"]
    pPr = h1.element.get_or_add_pPr()
    pBdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single"); bottom.set(qn("w:sz"), "14"); bottom.set(qn("w:space"), "6"); bottom.set(qn("w:color"), "2E75B6")
    pBdr.append(bottom)
    pPr.append(pBdr)

    # Header (not on first page).
    header = sec.header
    hp = header.paragraphs[0]
    hp.alignment = WD_ALIGN_PARAGRAPH.LEFT
    hp.paragraph_format.space_after = Pt(2)
    hr = hp.add_run("划词翻译（SystemTranslator） · 可执行文件制作说明书")
    set_run_font(hr, size=8.2, color=GRAY)
    # right-side tag with tab stop
    tab_stops = hp.paragraph_format.tab_stops
    tab_stops.add_tab_stop(Cm(16.6), alignment=2)  # right aligned? WD_TAB_ALIGNMENT.RIGHT numeric is 2
    hr2 = hp.add_run("\tv1.1")
    set_run_font(hr2, size=8.2, color=LIGHTGRAY)
    add_bottom_border(hp, color="D5DCE6", size=4, space=2)
    add_page_number_footer(sec)


def add_cover(doc, arch_path):
    # Top accent rule and label.
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after = Pt(22)
    r = p.add_run("TECHNICAL MANUAL   /   技术说明书")
    set_run_font(r, size=9.5, bold=True, color=MIDBLUE)

    # Icon and title.
    p_icon = doc.add_paragraph()
    p_icon.paragraph_format.space_before = Pt(0)
    p_icon.paragraph_format.space_after = Pt(10)
    run = p_icon.add_run()
    run.add_picture(os.path.join(ASSETS, "app_icon.png"), width=Cm(1.45))

    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.line_spacing = 1.12
    r = p.add_run("划词翻译（SystemTranslator）")
    set_run_font(r, size=29, bold=True, color=NAVY)

    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(8)
    p.paragraph_format.line_spacing = 1.12
    r = p.add_run("可执行文件制作说明书")
    set_run_font(r, size=29, bold=True, color=NAVY)

    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after = Pt(14)
    r = p.add_run("从需求到可执行文件：制作流程、关键实现、问题记录与验证")
    set_run_font(r, size=12.5, color=GRAY)
    add_bottom_border(p, color="2E75B6", size=18, space=14)

    meta_rows = [
        ("程序名称", "划词翻译（SystemTranslator）", "文档版本", "v1.1（图标与分发更新）"),
        ("适用系统", "Windows 10 / 11 x64", "编写日期", "2026 年 12 月 30 日"),
        ("实测环境", "Windows 11 专业版 26H2（10.0.26300.9974）", "开发语言", "C# 5 / .NET Framework 4.8"),
    ]
    table = doc.add_table(rows=0, cols=4)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    set_table_borders(table, color="DCE3EC", size=4)
    widths = [2.3, 6.1, 2.2, 6.0]
    for row in meta_rows:
        cells = table.add_row().cells
        for i, val in enumerate(row):
            cell = cells[i]
            cell.width = Cm(widths[i])
            set_cell_margins(cell, top=90, bottom=90, left=120, right=100)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.15
            if i in (0, 2):
                set_cell_shading(cell, "EDF3FA")
                set_run_font(p.add_run(val), size=8.8, bold=True, color=BLUE)
            else:
                set_run_font(p.add_run(val), size=8.8, color=DARK)
    for i, w in enumerate(widths):
        table.columns[i].width = Cm(w)

    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(16)
    p.paragraph_format.space_after = Pt(4)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run()
    r.add_picture(os.path.join(ROOT, "docs", "preview.png"), width=Cm(9.6))
    caption(doc, "封面图  程序运行效果：悬停取词后弹出的译文卡片（测试数据）")

    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after = Pt(0)
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    r = p.add_run("说明：本文档记录划词翻译可执行文件的完整制作过程、重新编译方法，以及开发与交付中遇到的全部关键问题。第 6 章为独立的问题清单。")
    set_run_font(r, size=8.8, color=GRAY)


def add_toc(doc):
    # Manual, page-number-free contents page.
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(3)
    r = p.add_run("目  录")
    set_run_font(r, size=22, bold=True, color=NAVY)
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(16)
    r = p.add_run("CONTENTS  ·  章节导航")
    set_run_font(r, size=8.5, bold=True, color=MIDBLUE)
    add_bottom_border(p, color="2E75B6", size=12, space=10)

    toc = [
        ("1  文档概述", "编写目的 · 软件简介 · 交付物清单 · 环境与验证基线"),
        ("2  需求与方案选型", "目标约束 · 交互设计 · 技术选型对比 · 总体架构"),
        ("3  功能说明与使用方式", "启动与常驻 · 悬停 · 划词与右键 · 快捷键 · 译文卡片 · 引擎策略"),
        ("4  可执行文件制作过程", "环境确认 · 项目结构 · 应用清单 · 源码 · 编译脚本 · 完整性标签 · 配置 · 交付"),
        ("5  核心实现解析", "输入钩子 · UI Automation 取词 · 剪贴板兜底 · 悬浮界面 · 翻译服务 · 托盘"),
        ("6  遇到的问题与解决方案", "独立问题清单：13 个问题的现象、根因、处理与验证"),
        ("7  测试与验收记录", "测试方法 · 测试矩阵与实际结果 · 验收结论"),
        ("8  已知限制与后续优化", "UIA 覆盖边界 · 免费额度 · 未包含能力 · 安全与分发提示"),
        ("9  附录", "默认配置 · 构建命令 · 文件速查 · 术语表 · 参考链接 · 修订记录"),
    ]
    for idx, (title, sub) in enumerate(toc):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(7 if idx else 0)
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.line_spacing = 1.15
        r = p.add_run(title)
        set_run_font(r, size=12, bold=True, color=BLUE)
        p2 = doc.add_paragraph()
        p2.paragraph_format.left_indent = Cm(0.55)
        p2.paragraph_format.space_before = Pt(1)
        p2.paragraph_format.space_after = Pt(1)
        p2.paragraph_format.line_spacing = 1.2
        r2 = p2.add_run(sub)
        set_run_font(r2, size=9, color=GRAY)

    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(18)
    add_callout(doc, "阅读建议",
                "想直接使用程序，请看第 3 章；想重新编译或了解 exe 是怎样生成的，请看第 4 章；遇到编译或运行问题，请直接查阅第 6 章的问题清单。日常配置字段与命令速查见附录。")


# ---------------------------------------------------------------------------
# Document content
# ---------------------------------------------------------------------------

def build():
    arch_path = make_fonts_images()
    doc = Document()
    style_document(doc)

    cp = doc.core_properties
    cp.title = "划词翻译（SystemTranslator）可执行文件制作说明书"
    cp.subject = "可执行文件制作过程、关键实现与问题记录"
    cp.author = "DeepSeek Harness"
    cp.keywords = "SystemTranslator, 划词翻译, C#, WinForms, UI Automation, Shell_NotifyIcon, 完整性标签"
    cp.comments = "v1.1，2026-12-30"
    cp.category = "技术说明书"

    add_cover(doc, arch_path)
    doc.add_page_break()
    add_toc(doc)
    doc.add_page_break()

    # ------------------------------------------------------------------ 1
    heading(doc, "1  文档概述", 1)
    heading(doc, "1.1  编写目的", 2)
    para(doc, "本文档总结划词翻译程序（SystemTranslator）从需求确认、源码编写、编译构建到测试交付的完整过程，重点说明可执行文件是怎样生成的、重新编译需要哪些步骤，以及制作过程中遇到的全部关键问题与解决方法。文档面向后续维护者、需要重新打包的开发者，以及想了解程序工作原理的使用者。")
    para(doc, "文档以最终交付的可执行文件为基准：`SystemTranslator.exe`（88,576 字节，2026-12-30 11:45 构建，v1.1 已嵌入程序图标）。源码、构建脚本、默认配置与测试素材均位于 `D:\\AI\\deepseek\\translator` 目录。")

    heading(doc, "1.2  软件简介", 2)
    para(doc, "划词翻译是一个 Windows 桌面全局取词工具。它把浏览器里常见的划词翻译体验搬到整个桌面：鼠标停在非中文文字上会浮现一个蓝色「译」按钮，点击后弹出译文卡片；拖选或右键选中文字也可以翻译。系统右键菜单保持原样，不修改、不拦截。程序常驻系统托盘，没有主窗口。")
    bullet(doc, "**默认翻译引擎**：MyMemory（免费、免注册、无需 API Key），自动检测源语言并译为目标语言；中英文方向自动切换。")
    bullet(doc, "**可选增强**：DeepSeek API。默认关闭且不会自动调用；只有用户在译文卡片上手动点击「AI 精译」时才消耗 DeepSeek 额度。")
    bullet(doc, "**极简依赖**：全部源码在单个 C# 文件中，使用 Windows 自带的 .NET Framework 编译器与运行时，不依赖 Python、Node、AutoHotkey 或任何第三方 DLL。")
    bullet(doc, "**程序图标**：蓝底白字「译」的多尺寸 ICO（16–256 像素）通过 `/win32icon` 嵌入 exe，与运行时的托盘图标一致。")
    bullet(doc, "**低干扰交互**：悬浮按钮与译文卡片不抢焦点、不占任务栏；划词兜底取词会恢复原剪贴板。")

    heading(doc, "1.3  交付物清单", 2)
    add_table(doc,
              ["路径（相对 translator 目录）", "类型", "说明"],
              [
                  ["dist\\SystemTranslator.exe", "可执行文件", "正式程序，x64 GUI 应用；88,576 字节；凭 Windows 自带 .NET Framework 4.8 即可运行。"],
                  ["dist\\translator.config.json", "配置", "默认配置：MyMemory、DeepSeek 关闭、调试日志关闭。"],
                  ["src\\Translator.cs", "源码", "全部逻辑，单文件 C# 5，2,582 行，约 100 KB。"],
                  ["src\\app.manifest", "应用清单", "DPI 感知（dpiAware=true）、asInvoker 权限级别、Windows 10/11 兼容声明。"],
                  ["src\\app.ico", "程序图标", "蓝底白字「译」多尺寸 ICO，编译时嵌入 exe；与托盘图标一致。"],
                  ["build.ps1", "构建脚本", "调用系统 csc 编译，复制清单，并修正输出文件的完整性标签。"],
                  ["README.md", "使用说明", "功能、操作方式、配置项、DeepSeek 启用方法、边界与隐私说明。"],
                  ["docs\\preview.png", "截图", "实测译文卡片截图（封面图的来源）。"],
                  ["docs\\build_manual.py", "文档脚本", "生成本说明书的 python-docx 脚本；仅用于维护文档，不参与 exe 构建。"],
                  ["test\\sample.html、test\\sample.txt", "测试素材", "包含英文、法文、中文的手动测试文本。"],
                  ["D:\\AI\\划词翻译可执行文件制作说明书.docx", "本文档", "位于 D:\\AI 目录下的 Word 说明书。"],
              ],
              widths=[5.3, 2.2, 9.1], font_size=8.8, header_size=9.0)
    para(doc, "运行后会额外生成 `translator.cache.json`（翻译缓存）与可选的 `translator.log`（仅 `debug: true` 时写入）。这两个文件属于运行期数据，不是运行程序的必需文件。", size=9.5, color=GRAY)

    heading(doc, "1.4  环境与验证基线", 2)
    add_table(doc,
              ["项目", "取值", "项目", "取值"],
              [
                  ["操作系统", "Windows 11 专业版 26H2", "系统版本", "10.0.26300.9974（64 位）"],
                  ["编译器", "csc.exe 14.8.10001.0（C# 5）", "目标运行时", ".NET Framework 4.8（Windows 自带）"],
                  ["目标平台", "x64（/platform:x64）", "子系统", "Windows GUI（/target:winexe）"],
                  ["源码语言", "C# 5（兼容旧编译器）", "第三方依赖", "无"],
                  ["源文件规模", "Translator.cs：2,582 行 / 100,576 字节", "最终 exe", "88,576 字节"],
                  ["构建产物目录", "D:\\AI\\deepseek\\translator\\dist", "实测日期", "2026-12-30"],
              ],
              widths=[2.4, 5.7, 2.4, 6.1], font_size=8.8, header_size=9.0, first_col_bold=True)
    add_callout(doc, "关键结论",
                "程序使用系统自带编译器直接生成一个标准的 Windows PE 可执行文件，没有安装包、没有第三方运行库、没有脚本解释器依赖。真正需要特别处理的只有两件事：**源码/API 的正确性**，以及 **DSH 工作区给 exe 带来的 Low 完整性标签**（见 4.7 与 6.11）。")

    # ------------------------------------------------------------------ 2
    heading(doc, "2  需求与方案选型", 1)
    heading(doc, "2.1  目标与约束", 2)
    para(doc, "最初的需求是一个“实时翻译”的工具，随后逐步澄清为：不需要先做前端网页，而是做一个类似“安装在浏览器里的翻译插件”的桌面程序，让它在整个 Windows 范围内工作。最终确认的核心约束如下：")
    bullet(doc, "**全局生效**：在浏览器、Word 等任意可访问文本的程序中都能悬停或划词，而不是只在一个页面里生效。")
    bullet(doc, "**保留系统右键菜单**：不替换、不拦截原生右键菜单；翻译入口以一个独立的小按钮形式出现。")
    bullet(doc, "**悬停与范围选择**：鼠标停在非中文文字上出现悬浮按钮；点击后可翻译光标所在位置的单词、句子或段落。")
    bullet(doc, "**划词与快捷键**：拖选文字即可翻译；右键选中文字也可触发；`Alt+T` 直接翻译当前选区；`Esc` 关闭浮层。")
    bullet(doc, "**译文以弹窗显示**：卡片展示原文、译文、引擎/缓存状态，支持复制，不抢输入焦点。")
    bullet(doc, "**减少 DeepSeek 消耗**：普通翻译先用免费引擎；DeepSeek 仅作手动“精译”，并对结果做缓存。")
    bullet(doc, "**极简依赖**：优先单文件、少依赖、无需额外运行环境；第一步先按免费 MyMemory 引擎与浏览器/Word 场景实现。")

    heading(doc, "2.2  交互方案设计", 2)
    para(doc, "Windows 并没有一个通用的官方机制能让任意第三方程序把自己的“翻译”项插入所有应用的右键菜单并同时拿到选中的文本。浏览器扩展能修改浏览器自己的菜单，但换到其他程序就不成立。因此本项目采用“旁路伴随按钮”的方案：")
    bullet(doc, "**悬停**：鼠标停在非中文文字上约 0.5 秒，光标旁出现一个 44×40 像素的蓝色「译」按钮；这一步只做取词与语言判断，**不请求翻译接口**。")
    bullet(doc, "**点击「译」**：弹出译文卡片，默认翻译“句子”，可在「单词 / 句子 / 段落」之间切换。")
    bullet(doc, "**划词**：拖选松手后，选区旁自动出现「译」按钮，点击即翻译选中的整段文本。中文选区自动往英文翻译，其他语言自动往中文翻译。")
    bullet(doc, "**右键**：系统右键菜单照常弹出，同时程序也会在光标旁显示「译」按钮。若原生菜单挡在按钮上方，可先按 Esc 收起系统菜单再点击按钮，或直接使用拖选自动出现的按钮。")
    bullet(doc, "**快捷键兜底**：`Alt+T` 直接翻译当前选区；`Esc` 关闭卡片或悬浮按钮。")

    heading(doc, "2.3  技术选型对比", 2)
    para(doc, "本机最初没有安装 Python、AutoHotkey、Node 等常用运行环境，但 Windows 自带 .NET Framework 的 C# 编译器。对比三种可行技术路线后，选择 C# WinForms 单文件实现：")
    add_table(doc,
              ["方案", "优势", "主要问题", "结论"],
              [
                  ["AutoHotkey v2", "代码量最少；热键、鼠标钩子、托盘和界面都很方便。", "机器上未安装 AutoHotkey；需要额外安装运行时；复杂 UI 自动化与 HTTP/JSON 处理不如 C# 直接。", "未采用"],
                  ["Python", "生态丰富；requests、pynput 等库可快速实现。", "机器上未安装 Python；需要打包解释器与依赖，难以做到真正的单文件零依赖。", "未采用"],
                  ["C# WinForms（.NET Framework 4.8）", "Windows 自带 csc，可生成单文件 exe；P/Invoke、全局钩子、UI Automation、WinForms 自绘窗口、HTTP/JSON、托盘全部可直接使用。", "代码相对较长；系统自带 csc 只支持 C# 5 语法（不能用插值字符串、?.、out var 等新语法）。", "**采用**"],
              ],
              widths=[2.8, 5.2, 6.1, 2.5], font_size=8.8, header_size=9.0)
    add_callout(doc, "关于“极简代码”",
                "这里的“极简”落实为**单文件、零第三方依赖、无需安装运行环境**，而不是最少行数。全局钩子、UI Automation、Chromium 取词偏差修正、自绘浮窗、HTTP/JSON、缓存与托盘都是可用性必需的工程代码，最终集中在 2,582 行的单个源码文件中，维护时按内部类划分模块即可。")

    heading(doc, "2.4  总体架构", 2)
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.keep_with_next = True
    p.add_run().add_picture(arch_path, width=Cm(16.4))
    caption(doc, "图 1  划词翻译分层架构（输入 → 取词 → 翻译 → 展示；底部为配置、缓存、日志与完整性标签支撑）")
    para(doc, "整个程序由四个处理层和一个支撑层组成：")
    bullet(doc, "**全局输入层**：通过 `WH_MOUSE_LL` 与 `WH_KEYBOARD_LL` 低级钩子感知鼠标悬停、拖选、右键与快捷键；只监听不拦截，右键菜单保持原生行为。")
    bullet(doc, "**取词与判定层**：用 UI Automation 的 `TextPattern` 在光标处取词并扩展为句/段；用选区读取或剪贴板兜底获取拖选内容；本地判断中文、非中文与是否有可翻译文字。")
    bullet(doc, "**翻译引擎层**：MyMemory（默认免费）与 DeepSeek（手动精译）统一封装；负责分块、超时、错误信息、缓存和额度保护。")
    bullet(doc, "**展示与常驻层**：无边框、置顶、不抢焦点的悬浮「译」按钮与译文卡片；系统托盘、配置文件、菜单和退出清理。")
    bullet(doc, "**支撑层**：`translator.config.json`、`translator.cache.json`、可选的 `translator.log`，以及决定托盘能否注册的 exe 完整性标签。")

    # ------------------------------------------------------------------ 3
    heading(doc, "3  功能说明与使用方式", 1)
    heading(doc, "3.1  启动与常驻", 2)
    para(doc, "双击 `dist\\SystemTranslator.exe` 启动。程序没有主窗口，只在系统托盘显示蓝色「译」图标；启动时会弹出一个短提示气泡。右键托盘图标可使用菜单：**启用划词翻译（可勾选暂停/恢复）、打开配置文件、打开程序目录、退出**。双击托盘图标会打开配置文件。")
    add_callout(doc, "找不到托盘图标时",
                "Windows 11 默认会把新出现的托盘图标放进任务栏右下角的 `^`（显示隐藏的图标）面板。先点开 `^` 查找“划词翻译 · 运行中”，把它拖到任务栏；或到 **设置 → 个性化 → 任务栏 → 其他系统托盘图标** 打开“划词翻译”。如果两处都没有，请检查第 6.11 节所述的完整性标签问题。")

    heading(doc, "3.2  悬停取词", 2)
    para(doc, "把鼠标停在浏览器、Word 等程序中的**非中文文字**上约 0.5 秒，光标右下方浮现蓝色「译」按钮。出现按钮本身不会请求任何翻译接口；鼠标停在中文、纯数字或纯标点上不会触发。点击「译」后弹出译文卡片。")
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.keep_with_next = True
    p.add_run().add_picture(os.path.join(ROOT, "docs", "preview.png"), width=Cm(11.4))
    caption(doc, "图 2  译文卡片实测界面：顶部为原文与范围切换，中部为译文与引擎/缓存状态，底部为复制按钮")
    para(doc, "卡片默认翻译光标所在的句子（以 UI Automation 的 Line 单元近似），可以点击「单词」「句子」「段落」切换范围并重新翻译；若某个范围取不到文字，对应的标签会置灰。来自光标位置的空单词文本会自动以句子/行作为兜底。")

    heading(doc, "3.3  划词与右键翻译", 2)
    para(doc, "用鼠标拖选文字后松手，选区旁会自动出现「译」按钮，点击即可翻译选中内容。如果选区是中文，翻译方向为中文 → 英文；其他语言自动检测后译为中文。译文卡片直接显示原文与译文，不显示范围切换标签。")
    para(doc, "系统右键菜单保持原样。选中文字后右键，系统菜单照常弹出，同时程序在光标旁显示「译」按钮；若系统菜单遮挡了按钮，先按 Esc 收起系统菜单再点击「译」，或直接点击拖选后已经出现的「译」按钮。")
    para(doc, "为避免取不到选区，划词路径在 UI Automation 读取为空时，会对白名单程序（Edge、Chrome、Firefox、Word、记事本、Notepad++、WPS、写字板）模拟 Ctrl+C 读取选区文本，并在读取后恢复原剪贴板内容；右键操作不做该兜底，保证无选区时右键即时响应。")

    heading(doc, "3.4  快捷键", 2)
    bullet(doc, "`Alt + T`：直接翻译当前选中的文字，直接弹出译文卡片，无需先找到悬浮按钮。")
    bullet(doc, "`Esc`：关闭译文卡片；如果只有悬浮按钮，则隐藏按钮；弹窗打开时 Esc 会被程序消费，不传给下方应用。")
    bullet(doc, "点击译文卡片以外的区域也会关闭卡片。")

    heading(doc, "3.5  译文卡片", 2)
    para(doc, "卡片是无边框、置顶、不抢输入焦点的自定义绘制窗口；点击卡片按钮不会把你正在编辑的窗口切走。卡片内容包含：标题、范围切换（仅悬停取词时）、原文（带浅灰背景，最多三行）、译文（最多显示 16 行高度）、引擎/缓存标识、复制按钮（复制的是完整译文，不受显示行数限制）以及可选的「AI 精译」按钮。原文过长时以省略号截断显示；复制按钮在复制后会短暂显示“已复制”。")
    para(doc, "卡片宽度为 448 像素（按 DPI 缩放），高度随内容自适应，并自动避开屏幕边缘。错误时用红色文字显示原因，并提供「重试」按钮。")

    heading(doc, "3.6  翻译引擎与额度策略", 2)
    bullet(doc, "**MyMemory（默认）**：调用 `https://api.mymemory.translated.net/get`；非中文用 `Autodetect|zh-CN`，中文用 `zh-CN|en-GB`。匿名额度约 5,000 字符/天；在配置中填写 `myMemoryEmail` 后按 MyMemory 官方说明可提升到 50,000 字符/天。")
    bullet(doc, "**分块与缓存**：长文本按句号、问号、换行或空白切成不超过约 480 字符的片段，逐段翻译后拼接；相同文本、相同方向命中本地缓存则直接返回，不重复请求。缓存最多保留约 800 条，超出时删除一批旧键。")
    bullet(doc, "**DeepSeek（可选）**：默认关闭；配置 `deepSeekEnabled: true` 并填写 `deepSeekApiKey` 后重启程序，卡片底部才会出现「AI 精译」按钮。请求发往 `${deepSeekBaseUrl}/chat/completions`，默认模型 `deepseek-chat`，只要求翻译当前范围文本，并将结果写入缓存。")
    bullet(doc, "**额度保护**：普通翻译永远不会自动回退到 DeepSeek；只有用户手动点击「AI 精译」才会使用 DeepSeek API。")

    heading(doc, "3.7  托盘与配置文件", 2)
    para(doc, "程序同目录下的 `translator.config.json` 保存全部可调参数；修改后需要退出并重新启动程序（双击托盘图标或菜单「打开配置文件」可直接用记事本打开）。字段说明见 4.8 与附录 A。默认关闭调试日志，不收集、不上传遥测数据；注意 MyMemory 与 DeepSeek 的调用会把待翻译文本发送给对应服务。")

    # ------------------------------------------------------------------ 4
    heading(doc, "4  可执行文件制作过程", 1)
    heading(doc, "4.1  制作流程总览", 2)
    add_table(doc,
              ["步骤", "工作内容", "产物 / 检查点"],
              [
                  ["1  环境检查", "确认没有 Python/AutoHotkey/Node；确认系统自带 csc 可用；探测网络与 TLS。", "选用 C# + .NET Framework 4.8；获得 csc 与框架路径。"],
                  ["2  创建项目结构", "在 D:\\AI\\deepseek\\translator 下建立 src、dist、docs、test 目录。", "清晰的源码、构建、文档、测试分区。"],
                  ["3  编写应用清单", "设置 DPI 感知、asInvoker 执行级别与兼容性声明。", "src\\app.manifest。"],
                  ["4  编写源码", "单文件实现全局钩子、UIA 取词、界面、翻译、缓存、托盘与配置。", "src\\Translator.cs。"],
                  ["5  编写构建脚本", "调用系统 csc，携带所需引用与清单，输出到 dist；修正完整性标签。", "build.ps1 → dist\\SystemTranslator.exe。"],
                  ["6  默认配置", "写入 MyMemory 默认、DeepSeek 关闭、debug 关闭的配置。", "dist\\translator.config.json。"],
                  ["7  功能与集成测试", "UIA 取词探针、弹窗演示、真实鼠标事件、MyMemory 真实网络、DeepSeek 本地模拟、托盘注册。", "测试记录与缺陷修复（详见第 6、7 章）。"],
                  ["8  打包交付", "清理测试工具与临时日志，保留正式 exe、配置、源码、构建脚本与说明文档。", "可运行单文件 exe + 完整文档。"],
              ],
              widths=[2.6, 8.7, 5.3], font_size=8.8, header_size=9.0, first_col_bold=True)

    heading(doc, "4.2  步骤一：环境确认与工具链选择", 2)
    para(doc, "最初的探测发现：`python` 只是 Windows Store 的占位快捷方式（提示运行 `python` 安装）；AutoHotkey 未安装；PATH 中没有可用的 Node；系统存在 `C:\\Windows\\Microsoft.NET\\Framework64\\v4.0.30319\\csc.exe`，版本为 **14.8.10001.0（for C# 5）**。因此选择 C# 单文件方案，避免给用户增加任何运行环境安装步骤。")
    add_code(doc, r'''& 'C:\Windows\Microsoft.NET\Framework64\v4.0.30319\csc.exe' /help
# Microsoft (R) Visual C# Compiler version 14.8.10001.0
# for C# 5

# 系统 .NET Framework 版本（注册表 Release）
(Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\NET Framework Setup\NDP\v4\Full').Release
# 534296''')
    para(doc, "同时，在 DSH 的沙箱命令行中测得 HTTPS 请求握手失败，而普通 HTTP 可用。使用完整权限复核后 HTTPS 正常，说明这是低完整性沙箱环境的限制而不是机器网络故障。该发现也提示了后面的关键问题：工作区文件的权限标签会影响运行行为。")

    heading(doc, "4.3  步骤二：创建项目结构", 2)
    add_code(doc, r'''D:\AI\deepseek\translator\
├─ src\
│  ├─ Translator.cs          全部源码（单文件，2,582 行）
│  ├─ app.manifest           应用清单（DPI 感知、asInvoker）
│  └─ app.ico                程序图标（16–256 像素多尺寸）
├─ build.ps1                 一键编译脚本 + 完整性标签修正
├─ dist\
│  ├─ SystemTranslator.exe   正式可执行文件
│  ├─ translator.config.json 默认配置
│  └─ app.manifest           清单副本（运行不依赖）
├─ docs\
│  ├─ preview.png            实测截图
│  └─ build_manual.py        本说明书的生成脚本
├─ test\
│  ├─ sample.html            浏览器手动测试页
│  └─ sample.txt             记事本手动测试文本
└─ README.md                 使用说明''')
    para(doc, "把源码集中在 `src\\Translator.cs` 一个文件中，所有类都声明为 `internal`；构建时不需要项目文件（.csproj）、NuGet 还原或 MSBuild，只靠一条 csc 命令即可完成编译，适合离线环境与后续维护。")

    heading(doc, "4.4  步骤三：编写应用清单（app.manifest）", 2)
    para(doc, "清单包含三项关键信息：① `requestedExecutionLevel level=\"asInvoker\"`，不要求管理员权限；② `<dpiAware>true</dpiAware>`，让 WinForms 窗口与系统鼠标/UI Automation 坐标使用一致的物理像素；③ Windows 10/11 的 `<supportedOS>` 声明。清单通过 csc 的 `/win32manifest` 开关嵌入 exe。")
    add_code(doc, r'''<assembly manifestVersion="1.0" xmlns="urn:schemas-microsoft-com:asm.v1">
  <trustInfo xmlns="urn:schemas-microsoft-com:asm.v2">
    <security><requestedPrivileges xmlns="urn:schemas-microsoft-com:asm.v3">
      <requestedExecutionLevel level="asInvoker" uiAccess="false" />
    </requestedPrivileges></security>
  </trustInfo>
  <application xmlns="urn:schemas-microsoft-com:asm.v3">
    <windowsSettings>
      <dpiAware xmlns="http://schemas.microsoft.com/SMI/2005/WindowsSettings">true</dpiAware>
    </windowsSettings>
  </application>
</assembly>''')

    heading(doc, "4.5  步骤四：编写单文件源码", 2)
    para(doc, "源码按职责在同一个文件中组织为若干 `internal` 类，核心模块如下：")
    add_table(doc,
              ["模块 / 类", "职责", "关键点"],
              [
                  ["Program", "入口、单实例互斥、全局异常处理、启动消息循环。", "STAThread；TLS 1.2；Mutex 防止重复运行。"],
                  ["NativeMethods", "Win32 P/Invoke 声明。", "钩子、鼠标/键盘结构、SendInput 所需结构、DestroyIcon、UIA 相关无需 P/Invoke。"],
                  ["AppConfig", "配置模型、默认值、读写 `translator.config.json`。", "JavaScriptSerializer 反序列化；缺字段保默认；首次运行写模板。"],
                  ["Log", "调试日志。", "仅 `debug: true` 时写 `translator.log`；超过 1 MB 时清空。"],
                  ["Theme", "颜色、字体、DPI 缩放与圆角路径工具。", "启动时读取 Graphics DpiX；字体以像素为单位按比例缩放。"],
                  ["Language", "文本清理、可译判断、中文识别。", "CJK/假名/谚文计数；中文→英文，其他→中文。"],
                  ["TextExtractor", "悬停取词、选区读取。", "FromPoint + TextPattern；词框校验；GetSelection。"],
                  ["TranslationService", "MyMemory / DeepSeek 调用、分块、缓存、错误信息。", "静态构造函数设置 TLS 1.2；最多 800 条缓存；DeepSeek 手动触发。"],
                  ["GlobalMouseHook / GlobalKeyboardHook", "全局低级钩子。", "WH_MOUSE_LL=14 / WH_KEYBOARD_LL=13；MainModule 句柄；委托保活。"],
                  ["PillForm", "蓝色「译」悬浮按钮。", "无边框、置顶、WS_EX_NOACTIVATE；重写 WM_GETMINMAXINFO 取消系统最小宽度限制。"],
                  ["TranslationForm", "译文卡片。", "自绘、命中区域、异步翻译、范围切换、复制、重试、AI 精译。"],
                  ["TranslatorContext", "应用上下文：托盘、状态机、定时器、事件绑定、清理。", "ApplicationContext；鼠标/键盘钩子回调；悬停/选区版本号防过期结果。"],
              ],
              widths=[4.3, 5.2, 7.1], font_size=8.6, header_size=9.0, first_col_bold=True)
    para(doc, "由于系统自带的编译器只支持 C# 5，编写时有意避开了字符串插值、空条件运算符、`out var`、自动属性初始化器、`nameof` 等新语法；仅使用 `async/await`、lambda、LINQ 之外的集合操作与基础泛型。编译过程中由编译器直接校验全部语法与类型。")

    heading(doc, "4.6  步骤五：编写 build.ps1 并编译", 2)
    para(doc, "编译脚本做了四件事：定位系统编译器与 WPF 目录；准备 dist 目录；执行 csc 并检查退出码；复制清单，并为输出文件与目录设置 High 完整性标签（原因见 4.7）。核心编译命令为：")
    add_code(doc, r'''$csc = "C:\Windows\Microsoft.NET\Framework64\v4.0.30319\csc.exe"
$fw  = "C:\Windows\Microsoft.NET\Framework64\v4.0.30319\WPF"

& $csc /nologo /target:winexe /platform:x64 /optimize+ /codepage:65001 `
  "/out:$out" "/win32manifest:$manifest" `
  /r:System.dll /r:System.Core.dll /r:System.Drawing.dll `
  /r:System.Windows.Forms.dll /r:System.Web.Extensions.dll `
  "/r:$fw\UIAutomationClient.dll" "/r:$fw\UIAutomationTypes.dll" `
  "/r:$fw\WindowsBase.dll" `
  $src
if ($LASTEXITCODE -ne 0) { throw "csc failed with exit code $LASTEXITCODE" }''')
    add_table(doc,
              ["参数 / 引用", "作用"],
              [
                  ["/target:winexe", "生成 GUI 子系统可执行文件，不弹出控制台窗口。"],
                  ["/platform:x64", "面向 64 位进程，与 UI Automation、钩子及系统位数一致。"],
                  ["/optimize+", "启用编译优化，减小体积并提升运行速度。"],
                  ["/codepage:65001", "按 UTF-8 读取源码，保证中文字符串与注释正确编码。"],
                  ["/win32manifest:src\\app.manifest", "嵌入应用清单（DPI 感知、asInvoker）。"],
                  ["/win32icon:src\\app.ico", "嵌入程序图标（蓝底白字「译」，与托盘图标一致；16–256 像素多尺寸）。"],
                  ["System、System.Core、System.Drawing、System.Windows.Forms", "基础类库、集合/LINQ、GDI+ 绘图、WinForms 界面。"],
                  ["System.Web.Extensions", "使用 JavaScriptSerializer 解析 MyMemory/DeepSeek 的 JSON 与读写缓存。"],
                  ["UIAutomationClient、UIAutomationTypes、WindowsBase", "System.Windows.Automation（UI Automation 客户端）及 System.Windows.Rect 类型。"],
              ],
              widths=[6.4, 10.2], font_size=8.8, header_size=9.0, first_col_bold=True)
    para(doc, "执行 `powershell -NoProfile -ExecutionPolicy Bypass -File .\\build.ps1` 即可生成 `dist\\SystemTranslator.exe`。重要注意：如果上一次生成的 exe 仍在运行，csc 写输出文件会失败（报 CS0016 无法写入），请先从托盘退出/结束 `SystemTranslator.exe` 再重新编译。图标资源 `src\\app.ico` 已随工程提供；重新制作可运行 `docs\\make_icon.py`。")

    heading(doc, "4.7  步骤六：修正可执行文件的完整性标签（关键）", 2)
    para(doc, "DSH 的 `workspace-write` 沙箱会把工作区以及其中生成的文件标记为 **Low Mandatory Level（低完整性）**。从资源管理器双击一个带有 Low 标签的 exe 时，新进程也会以低完整性运行；而资源管理器/任务栏以 High 完整性运行，Windows 的 UIPI 会阻止低完整性进程向高完整性窗口发送消息，于是 `Shell_NotifyIcon` 调用失败（错误码 5），进程虽然活着却无法显示托盘图标。")
    para(doc, "解决方式是在编译完成后显式把交付目录与文件设为 High 完整性。`build.ps1` 已内置以下步骤：")
    add_code(doc, r'''& icacls $dist /setintegritylevel "(OI)(CI)High" | Out-Null
Get-ChildItem $dist -File | ForEach-Object {
  & icacls $_.FullName /setintegritylevel High | Out-Null
}''')
    para(doc, "注意：在 DSH 低完整性沙箱中运行 `icacls /setintegritylevel` 可能报“拒绝访问”；此时应在普通 PowerShell（或完整权限的终端）中执行构建脚本，或在构建后手动对 exe 执行：`icacls \"完整路径\\SystemTranslator.exe\" /setintegritylevel High`。检查方式：`icacls` 输出中应显示 `Mandatory Label\\High Mandatory Level` 而不是 `Low`。本交付的 exe 已修正并验证。")

    heading(doc, "4.8  步骤七：默认配置与首次运行", 2)
    para(doc, "首次运行时若 `translator.config.json` 不存在，程序会写出默认配置；本交付的 dist 目录已附带一份默认配置。配置字段如下：")
    add_table(doc,
              ["字段", "默认值", "说明"],
              [
                  ["hoverDelayMs", "550", "悬停多少毫秒后出现「译」按钮；程序限制在 200–5000。"],
                  ["hoverEnabled", "true", "是否启用悬停取词。"],
                  ["selectionPillEnabled", "true", "拖选文字后是否显示「译」按钮。"],
                  ["rightClickPillEnabled", "true", "右键选中文字时是否同时显示「译」按钮。"],
                  ["myMemoryEmail", "\"\"", "可选；填有效邮箱后作为 de 参数发送给 MyMemory，以获得更高免费额度。"],
                  ["deepSeekEnabled", "false", "是否显示并使用「AI 精译」。"],
                  ["deepSeekApiKey", "\"\"", "DeepSeek API Key；只保存在本机配置文件中（明文）。"],
                  ["deepSeekBaseUrl", "https://api.deepseek.com", "DeepSeek 或兼容的 OpenAI 风格接口 Base URL。"],
                  ["deepSeekModel", "deepseek-chat", "模型名。"],
                  ["debug", "false", "是否写调试日志；开启后日志可能包含被翻译文本。"],
              ],
              widths=[4.2, 3.5, 8.9], font_size=8.8, header_size=9.0, first_col_bold=True)
    para(doc, "运行期文件：`translator.cache.json`（本地翻译缓存）位于 exe 同目录；`translator.log` 仅在 `debug: true` 时生成。二者不是启动必需文件。")

    heading(doc, "4.9  步骤八：测试、整理与交付", 2)
    para(doc, "编译完成后按第 7 章矩阵逐项验证，包括真实系统鼠标事件、UI Automation 取词、MyMemory 真实联网、DeepSeek 模拟接口、剪贴板保持、托盘注册与完整性标签。随后清理探针、模拟服务器与临时日志，只保留正式 exe、默认配置、源码、构建脚本、截图、说明文档与测试样例。最终 exe 为 88,576 字节，已嵌入蓝底白字「译」程序图标，具有 High 完整性标签，启动后已确认在系统 `NotifyIconSettings` 中注册成功。")
    para(doc, "分发方面：`translator.config.json` 不是运行必需文件，程序首次运行会自动按默认值生成；发布时既可只发送 exe，也可附带干净的默认配置与 README。工程已提供 `dist\\SystemTranslator-分享包.zip`（exe + 默认配置 + README，不含个人密钥）。")

    # ------------------------------------------------------------------ 5
    heading(doc, "5  核心实现解析", 1)
    heading(doc, "5.1  全局输入钩子与状态机", 2)
    para(doc, "`GlobalMouseHook` 通过 `SetWindowsHookEx(WH_MOUSE_LL, ...)` 安装低级鼠标钩子，回调中只读取 `MSLLHOOKSTRUCT` 的坐标并转发给 `TranslatorContext.OnRawMouse`，不阻塞系统输入。`GlobalKeyboardHook` 同理监听 `WH_KEYBOARD_LL`。钩子只观察，不拦截鼠标事件，因此系统右键菜单不受影响；键盘钩子只在需要消费 `Esc` 或在 `Alt+T` 被识别时返回非零值。")
    para(doc, "上下文维护 `_leftDown`、`_dragging`、`_hoverTriggered`、`_hoverVersion`、`_selectionVersion` 等状态以及悬停锚点时间。`_hoverTimer` 每 80 ms 检查一次：指针在锚点附近停留超过 `hoverDelayMs` 且未被暂停/无弹窗/无按钮时，启动一次异步取词；版本号用于丢弃已经过期的异步结果，避免“鼠标已移走、弹窗才出现”。")
    para(doc, "悬浮按钮隐藏在鼠标离开后的短延时（悬停按钮 450 ms；选区按钮 6 秒）后发生；鼠标进入按钮矩形时停止隐藏计时，保证可以从文字移动到按钮上点击。")

    heading(doc, "5.2  悬停取词：UI Automation 与 Chromium 偏差修正", 2)
    para(doc, "`TextExtractor.ExtractAt(point)` 先调用 `AutomationElement.FromPoint` 获得光标下的元素，跳过密码框（`IsPassword`），再沿 ControlView 父链最多上溯 50 层找到第一个支持 `TextPattern` 的元素。随后确定取词范围：")
    bullet(doc, "如果提供者就是命中元素本身（上溯层数 0），使用 `TextPattern.DocumentRange`；否则使用 `TextPattern.RangeFromChild(命中元素)`，把范围限定在该子元素对应的文本切片内。")
    bullet(doc, "先以 `TextPattern.RangeFromPoint(point)` 得到的范围作快速路径并扩展到单词；但**只有该单词包围盒确实包含光标坐标才接受**。这是因为 Chromium 的 `RangeFromPoint` 在链接、段落等场景可能返回相距很远的错误位置。")
    bullet(doc, "快速路径不可信时，从范围起点开始 `Clone → ExpandToEnclosingUnit(Word)`，循环最多 400 个单词：对当前单词调用 `GetBoundingRectangles()`，若任一矩形（容差 1 px）包含光标则命中，记录单词并克隆扩展到 `Line` 与 `Paragraph`，得到句、段文本。")
    bullet(doc, "如果范围提供者不支持包围盒（例如部分普通文本控件），则回退到旧的 `RangeFromPoint` + `Expand` 结果，保证仍能按行/段取词。")
    para(doc, "这一算法参考了公开项目对 Chromium `RangeFromPoint` 偏差的修复思路（用子元素范围 + 逐词包围盒定位，而不是直接信任坐标返回范围）。取词完成后，控制逻辑仅对“包含字母且非中文”的触发文本显示悬浮按钮，中文、纯数字与纯标点被跳过。")

    heading(doc, "5.3  划词取词与剪贴板兜底", 2)
    para(doc, "`TextExtractor.GetSelectedText(point)` 优先从光标处元素开始上溯查找支持 `TextPattern` 的元素并调用 `GetSelection()`；如果为空，再尝试 `AutomationElement.FocusedElement`。在拖选松手后延迟 140 ms 触发，以等待选区稳定；右键则在按下时立即尝试，保证在系统菜单打开前读取选区。")
    para(doc, "若 UI Automation 返回空，且不是右键路径、当前前台进程属于白名单，则使用剪贴板兜底：先保存原 `IDataObject` 与文本，模拟 Ctrl+C（`keybd_event`），最多轮询 15×20 ms 等待剪贴板序列号变化并读取 Unicode 文本，最后把原内容恢复。右键不执行此兜底，避免在没有选区时每次右键都等待剪贴板。")

    heading(doc, "5.4  悬浮按钮与译文卡片", 2)
    para(doc, "`PillForm` 为 44×40 像素（96 DPI 基准）的圆角蓝色按钮，使用 `WS_EX_NOACTIVATE` 与 `WS_EX_TOOLWINDOW` 扩展样式，因此点击不抢焦点、不占任务栏。Windows 会给顶层窗口强制约 136 像素的最小宽度，导致按钮最初被拉成细长条；代码重写了 `WndProc` 对 `WM_GETMINMAXINFO` 的处理，把 `ptMinTrackSize` 设为 1，从而恢复 44×40 的方形外观。")
    para(doc, "`TranslationForm` 同样是无边框、置顶、不抢焦点的自绘窗体。它维护一组命中区域（关闭、范围标签、复制、AI 精译、重试），在 `OnMouseMove` 中更新悬停高亮与手型光标，在 `OnMouseDown` 中直接处理点击，不依赖窗体激活。布局按内容动态测量宽高、最多三行原文与十六行译文，并调用 `PlaceAtAnchor` 将卡片放到光标附近且约束在屏幕工作区内。异步翻译使用递增的 `_requestId` 丢弃过期结果，关闭窗口时同步作废未完成的请求。")

    heading(doc, "5.5  翻译引擎、分块与缓存", 2)
    para(doc, "`TranslationService` 是静态类，统一封装两个引擎与缓存。`TranslateMyMemoryAsync` 先查整段缓存，再按 480 字符切块并对每块查/写缓存，最后按目标语言选择无空格或单空格拼接；`RequestMyMemory` 解析 JSON 的 `responseStatus`、`responseDetails`、`responseData.translatedText`，将错误（长度超限、额度用尽、语言组合无效、网络失败）转换为可读中文提示，并做 HTML 解码。")
    para(doc, "`TranslateDeepSeekAsync` 仅在 `DeepSeekConfigured` 为真时可用，POST 到 `/chat/completions`，Authorization 使用 Bearer Token，JSON Body 包括 model、stream=false、temperature=0.2、max_tokens（限制在 512–2048 之间），messages 为一条翻译系统提示加用户原文。缓存键带上引擎、目标语言与原文；成功结果写入 `translator.cache.json`。")
    para(doc, "`TLS 1.2` 的设置放在 TranslationService 的静态构造函数中，而不是只放在程序入口，因此即使通过反射/测试探针单独调用服务也能正常建立 HTTPS 连接。")

    heading(doc, "5.6  托盘、配置与清理", 2)
    para(doc, "`TranslatorContext` 构造时创建 `NotifyIcon`、自定义蓝底白字「译」图标、右键菜单，并安装两个钩子。托盘菜单的「启用划词翻译」切换暂停状态；暂停时隐藏所有浮层并忽略悬停/划词/快捷键。退出时依次停止定时器、隐藏并关闭窗体、卸载钩子、隐藏并释放托盘图标、刷新缓存文件，最后结束消息循环。")
    para(doc, "托盘图标是否能够出现最终取决于 exe 的完整性标签与调用 `Shell_NotifyIcon` 的权限，相关排查与修复构成第 6.11 节的独立问题记录。")

    # ------------------------------------------------------------------ 6
    heading(doc, "6  遇到的问题与解决方案（独立清单）", 1)
    para(doc, "本章按问题类型单独列出制作过程中遇到的 13 个主要问题。前 12 个来自真实的编译/运行/测试现象，第 13 个来自设计阶段发现的额度与分块约束。每个问题均说明现象、根因、处理与验证方式。")
    add_table(doc,
              ["编号", "问题", "类别", "结果"],
              [
                  ["6.1", "没有 Python / AutoHotkey / Node，如何构建 exe", "环境与选型", "改用系统自带 csc"],
                  ["6.2", "沙箱命令行 HTTPS 握手失败（证书凭据错误）", "环境/网络", "HIGH 环境复核 + 服务层 TLS 1.2"],
                  ["6.3", "UI Automation 类型/方法编译错误", "源码/API", "修正命名空间与方法"],
                  ["6.4", "重新编译时报 CS0016 无法写入 exe", "构建", "编译前退出运行实例"],
                  ["6.5", "Chromium 中 RangeFromPoint 返回错误位置", "取词准确性", "词框校验 + 逐词扫描"],
                  ["6.6", "悬浮按钮被系统最小宽度拉宽到约 136 px", "界面", "重写 WM_GETMINMAXINFO"],
                  ["6.7", "剪贴板兜底的延迟与污染风险", "交互/稳定性", "白名单 + 非右键 + 恢复剪贴板"],
                  ["6.8", "自动化会话中 Edge/Word 无法切到前台", "测试环境", "用 UIA 控件夹具验证；用户确认基本功能"],
                  ["6.9", "没有可用 DeepSeek Key，如何验证调用路径", "测试", "本地模拟 OpenAI 兼容接口"],
                  ["6.10", "Windows 11 新图标默认进入隐藏区域", "系统行为", "引导用户在 ^ / 设置中固定"],
                  ["6.11", "托盘图标完全不显示（关键问题）", "权限/系统", "修正 Low → High 完整性标签"],
                  ["6.12", "高 DPI / 多屏坐标与缩放不一致风险", "兼容性设计", "清单 DPI 感知 + 像素缩放"],
                  ["6.13", "MyMemory 单请求长度与每日免费额度限制", "外部服务", "分块 + 缓存 + 邮箱额度 + 错误提示"],
              ],
              widths=[1.2, 6.7, 2.6, 6.1], font_size=8.6, header_size=9.0, align_center_cols=[0])

    heading(doc, "6.1  环境缺少 Python / AutoHotkey / Node", 2)
    para(doc, "**现象：** 按常见方案准备用 Python 或 AutoHotkey 实现时，运行 `python --version` 只得到 Windows Store 占位提示；未发现 AutoHotkey；PATH 中也没有 Node。", size=10)
    para(doc, "**原因：** 这是一台普通的 Windows 11 机器，没有预装开发者运行时；如果坚持 Python/AHK，就需要额外安装环境，无法满足“下载即可运行”的极简交付目标。")
    para(doc, "**处理：** 改用系统自带的 .NET Framework 4.8 与 `csc.exe` 直接编译 C# 单文件 exe；所有依赖都是 Windows 组件，不需要下载任何第三方运行时。")
    para(doc, "**验证：** 最终 exe 在目标机器上双击即可运行；源码为 2,582 行单文件，无 NuGet/DLL 依赖。")

    heading(doc, "6.2  沙箱命令行 HTTPS 握手失败", 2)
    para(doc, "**现象：** 在 DSH 沙箱的 PowerShell/curl 中请求 MyMemory 等 HTTPS 地址时，报“基础连接已经关闭：接收时发生错误 / 未能创建 SSL/TLS 安全通道 / SEC_E_NO_CREDENTIALS”；同一命令在完整权限终端中执行则返回正常译文。")
    para(doc, "**原因：** 沙箱进程以低完整性运行，Schannel 无法取得客户端凭据；程序本身并没有网络故障。另外，最初只在 `Program.Main` 设置 TLS 1.2，导致通过测试探针直接调用 `TranslationService` 时仍沿用系统默认协议而握手失败。")
    para(doc, "**处理：** ① 测试与发布验证在完整权限/正常桌面会话中进行；② 将 `ServicePointManager.SecurityProtocol |= Tls12` 与 `Expect100Continue=false` 移入 TranslationService 的静态构造函数。")
    para(doc, "**验证：** 在完整权限下 MyMemory 真实翻译通过（hello→您好、英文句子→中文、法文→中文、中文→英文）；探针在服务层初始化后不再出现 TLS 失败。")

    heading(doc, "6.3  UI Automation 类型与方法编译错误", 2)
    para(doc, "**现象：** 首次编译报 `TextPatternRange` / `TextUnit` 找不到；补上命名空间后报 `TextPatternRange` 不包含 `ExpandToUnit`；使用 `double[]` 接收 `GetBoundingRectangles()` 时报类型无法转换。")
    para(doc, "**原因：** .NET 托管 UI Automation 的文本类型位于 `System.Windows.Automation.Text` 命名空间，扩展单位的方法是 `ExpandToEnclosingUnit`，而 `GetBoundingRectangles()` 返回的是 `System.Windows.Rect[]`，与 UIA COM 文档中的 `double[]` 不同。")
    para(doc, "**处理：** 增加 `using System.Windows.Automation.Text;`，把方法改为 `ExpandToEnclosingUnit(TextUnit.Word/Line/Paragraph)`，并把 `BoxContains` 改为遍历 `System.Windows.Rect[]` 的 `X/Y/Width/Height`。")
    para(doc, "**验证：** 最终构建零错误；UIA 取词夹具返回了正确的单词、行与段落文本。")

    heading(doc, "6.4  重新编译时报 CS0016 无法写入 exe", 2)
    para(doc, "**现象：** 修改源码后运行构建脚本，csc 报 `error CS0016: 未能写入输出文件 ...（另一个程序正在使用此文件）`。")
    para(doc, "**原因：** 上一次运行的 `SystemTranslator.exe` 仍在后台（托盘/隐藏）运行，Windows 锁定了 exe 文件，编译器不能覆盖它。")
    para(doc, "**处理：** 编译前先退出正在运行的实例（托盘右键退出或任务管理器结束进程），再运行 `build.ps1`。")
    para(doc, "**验证：** 结束测试进程后重新构建成功，得到最终 88,576 字节、带图标的 exe。")

    heading(doc, "6.5  Chromium 中 RangeFromPoint 返回错误位置", 2)
    para(doc, "**现象/风险：** 最初版本对悬停取词直接调用 `TextPattern.RangeFromPoint(光标)`，在普通文本框上可用；但在 Chromium（Chrome/Edge）的链接、段落、卡片文字上，公开资料表明该 API 可能返回相距很远的错误文本，导致取到毫不相关的词。")
    para(doc, "**原因：** Chromium 的 UI Automation 文本提供者与 `RangeFromPoint` 的坐标映射存在偏差，不能把返回范围当作唯一真相。")
    para(doc, "**处理：** 采用“命中元素 → `RangeFromChild` 限定范围 → 逐词 `ExpandToEnclosingUnit(Word)` → `GetBoundingRectangles()` 包围盒是否包含光标”的算法；`RangeFromPoint` 只作为快速候选，候选词框不包含光标就继续逐词扫描。逐词上限 400，带 1 px 容差，并对无包围盒的旧控件回退到 RangeFromPoint。")
    para(doc, "**验证：** UIA 夹具的 RichTextBox 返回正确单词；真实鼠标悬停测试窗口中取到了 `over`、`intelligence` 等词；用户后续确认浏览器/Word 基本功能可用。")

    heading(doc, "6.6  悬浮按钮被系统最小宽度拉宽", 2)
    para(doc, "**现象：** 自测截图发现悬浮按钮实际窗口为 136×40 像素，而不是设计的 44×40；蓝色背景被横向拉成一条长条。")
    para(doc, "**原因：** Windows 对顶层窗口有约 136 像素的最小跟踪宽度（`WM_GETMINMAXINFO` 的 `ptMinTrackSize`），无边框小窗口也会被强制扩宽。")
    para(doc, "**处理：** 在 `PillForm.WndProc` 中拦截 `WM_GETMINMAXINFO`，将 `ptMinTrackSize.X/Y` 设为 1，再交回默认处理。")
    para(doc, "**验证：** 重新编译后截图为 44×40，图标比例正常，点击区域与视觉一致。")

    heading(doc, "6.7  剪贴板兜底的延迟与污染风险", 2)
    para(doc, "**现象/风险：** 在 UIA 无法读取选区时，用模拟 Ctrl+C 兜底会暂时改写用户剪贴板；若每次右键都执行，无选区时会等待数百毫秒，而且可能把用户原来的文本/图片剪贴板内容弄丢。")
    para(doc, "**原因：** 模拟复制依赖剪贴板，且必须等待目标程序写入。右键是高频操作，不能无条件阻塞。")
    para(doc, "**处理：** 仅对白名单文本程序启用；仅在非右键路径且 UIA 返回空时启用；轮询上限 15×20=300 ms；复制前保存 `IDataObject` 与旧文本，读取后恢复。右键不做兜底。")
    para(doc, "**验证：** 用剪贴板哨兵 `CLIPBOARD_SENTINEL` 做拖选抓取测试，读取到选区文本后剪贴板仍为原哨兵；右键无选区时即时返回，不触发复制。")

    heading(doc, "6.8  自动化会话中 Edge/Word 无法切到前台", 2)
    para(doc, "**现象：** 在制作阶段的桌面自动化会话里，Windows 拒绝把 Edge/Word 窗口激活到前台（FOREGROUND_DENIED），因此无法用真实鼠标在浏览器/Word 上完成端到端自动化回放。")
    para(doc, "**原因：** 这是测试环境的窗口前台权限限制，不是程序逻辑问题；另外 UIA 取词要求目标窗口实际可见且未被遮挡。")
    para(doc, "**处理：** 用同类的 WinForms 文本框 / RichTextBox 建立 UIA 夹具，直接调用真实 `TextExtractor` 验证单词/句子/段落与选区读取；再通过一个测试构建（窗口可见、非工具窗）用真实系统鼠标事件完成悬停 → 按钮 → 弹窗 → 划词 → 右键 → Alt+T → Esc 的端到端流程；Edge/Word 的最终 UIA 行为以 OS 提供者的标准实现为准，交付时明确提示需用户实际确认。")
    para(doc, "**验证：** 夹具取词、真实鼠标事件流程全部通过；用户反馈“已实现基本功能”，确认了浏览器/Word 场景基本可用。")

    heading(doc, "6.9  没有真实 DeepSeek Key 的验证方法", 2)
    para(doc, "**现象：** 默认使用免费 MyMemory，不配置 DeepSeek Key；不能为了测试而消耗真实 DeepSeek 额度或写入真实密钥。")
    para(doc, "**处理：** 编写一个本地 `TcpListener` 模拟 OpenAI 兼容的 `/chat/completions` 接口，设置 `deepSeekBaseUrl=http://127.0.0.1:18765`、假的 API Key 与模型名，调用真实 `TranslationService.TranslateDeepSeekAsync`。")
    para(doc, "**验证：** 模拟服务收到 `POST /chat/completions`、`Authorization: Bearer sk-mock-key`，请求 JSON 包含 model=deepseek-chat、stream=false、temperature=0.2、max_tokens=512、正确的 system 翻译提示与 user 原文；服务返回模拟译文后，客户端正确解析并标记 provider=DeepSeek。正式使用时把 `deepSeekBaseUrl` 改回 `https://api.deepseek.com` 并填入真实 Key 即可。")

    heading(doc, "6.10  Windows 11 新托盘图标默认隐藏", 2)
    para(doc, "**现象：** 程序启动后托盘可见区域没有蓝色图标；这是 Windows 11 的默认行为，新加入的通知区域图标通常先被放进溢出面板。")
    para(doc, "**处理：** 点击任务栏右下角 `^`，把「划词翻译 · 运行中」拖到任务栏；或者进入 **设置 → 个性化 → 任务栏 → 其他系统托盘图标** 打开对应开关。")
    para(doc, "**注意：** 这一现象必须与 6.11 的“根本没有注册成功”区分开：6.10 在隐藏面板/设置列表中能找到图标；6.11 是两处都找不到、系统注册表中也没有该程序记录。")

    heading(doc, "6.11  托盘图标完全不显示（关键问题）", 2)
    para(doc, "**现象：** 用户首次运行正式版 exe 后，进程管理器能看到 `SystemTranslator.exe` 正在运行且响应正常，但任务栏可见区域没有蓝色「译」图标；打开隐藏图标面板 `^` 也找不到；在「其他系统托盘图标」列表中也没有“划词翻译”。此时翻译功能本身可能已经生效，但无法通过托盘菜单退出/暂停。")
    para(doc, "**初步排查：** 进程 PID 存在且没有主窗口符合托盘常驻特征；进程的 WinForms 隐藏消息窗口存在；进程与资源管理器（`Shell_TrayWnd`）都在 Session 2 的 `Default` 桌面。说明程序已经启动，不是漏写 `Application.Run` 或崩溃退出。")
    para(doc, "**定位过程：** ① 尝试用直接 Win32 `Shell_NotifyIcon(NIM_ADD, ...)` 添加传统图标与 GUID 图标，两者都返回 `False`，`GetLastError() = 5`（`ERROR_ACCESS_DENIED`），`Shell_NotifyIconGetRect` 返回 `E_FAIL`；② 检查资源管理器完整性为 High（0x3000）；③ 用 `icacls` 查看工作区目录与 exe，发现继承的标签是 `Mandatory Label\\Low Mandatory Level:(I)(NW)`。")
    para(doc, "**根因：** DSH 的 `workspace-write` 沙箱会把工作区及其中生成的文件打上 Low 完整性标签。从高完整性资源管理器双击这种 exe 时，进程以低完整性启动；Windows UIPI 阻止低完整性进程向高完整性任务栏进程注册通知图标，`Shell_NotifyIcon` 因此返回访问被拒绝。图标从未进入系统托盘列表，所以隐藏面板和设置里都不会出现它。")
    para(doc, "**处理：** 把 `dist` 目录及其中文件设为 High 完整性标签，并在 `build.ps1` 中固化此步骤：")
    add_code(doc, r'''icacls "D:\AI\deepseek\translator\dist" /setintegritylevel "(OI)(CI)High"
icacls "D:\AI\deepseek\translator\dist\SystemTranslator.exe" /setintegritylevel High
# 检查：icacls 输出应包含 High Mandatory Level''')
    para(doc, "**验证（修复前/后对照）：** 修复前直接调用 `NIM_ADD`：`False, err=5`；把诊断 exe 与目录设为 High 后：`classic NIM_ADD=True err=0`、`NIM_SETVERSION(4)=True`、`GUID NIM_ADD=True err=0`，`Shell_NotifyIconGetRect` 返回成功并给出图标矩形；`NotifyIconSettings` 中出现该 exe 的条目。最终正式 exe 重新构建并以高完整性启动后，系统中出现 `ExecutablePath=D:\\AI\\deepseek\\translator\\dist\\SystemTranslator.exe`、提示为“划词翻译 · 运行中”的托盘图标记录。")
    add_callout(doc, "重要提醒",
                "① 如果以后重新编译时使用 DSH 沙箱内低权限终端，`icacls` 可能被拒绝，请在普通 PowerShell 运行 `build.ps1`，或手动对 exe 执行 `/setintegritylevel High` 后再运行。② 修复注册后，Windows 11 仍可能按 6.10 的默认行为把新图标放进隐藏区，届时在 `^` 面板中把它拖到任务栏，或在“其他系统托盘图标”里打开即可。")

    heading(doc, "6.12  高 DPI 与坐标缩放一致性", 2)
    para(doc, "**风险：** 如果程序是 DPI 无感知的，Windows 会对窗口坐标进行虚拟化，而全局鼠标钩子与 UI Automation 使用物理像素，可能出现悬浮按钮位置偏移、取词位置不准。")
    para(doc, "**处理：** 应用清单设置 `dpiAware=true`；`Theme` 在启动时读取系统 DPI，计算 `Scale = max(1, DpiX/96)`，按比例缩放字体、间距与窗口宽高；UI 坐标统一使用物理像素。")
    para(doc, "**验证：** 测试环境 100% 缩放下按钮为 44×40、卡片宽 448；代码对非 100% DPI 通过同一 Scale 统一缩放。多显示器混合 DPI 的自动重排未单独做端到端测试，列入已知边界。")

    heading(doc, "6.13  MyMemory 单请求长度与每日免费额度", 2)
    para(doc, "**风险：** MyMemory 匿名免费额度约 5,000 字符/天，单次请求也有长度限制；如果长文本一次性发送可能失败，重复查询会浪费额度。")
    para(doc, "**处理：** `SplitText` 将长文本按句末标点、换行、空白切为不超过约 480 字符的片段分别请求后拼接；以“引擎 + 源语言 + 目标语言 + 文本”为键做本地缓存，分块级与整段级均缓存；遇到额度/长度/语言组合错误给出中文提示并建议填写 `myMemoryEmail` 或改用 DeepSeek。MyMemory 自动源语言参数使用 `Autodetect`，已实测可识别英文、法文并译成中文。")
    para(doc, "**验证：** 长文本（约 220 字符）一次成功并返回完整中文；重复请求命中文缓存（`cached=True`）；中文→英文、法文→中文均通过真实网络测试。")

    # ------------------------------------------------------------------ 7
    heading(doc, "7  测试与验收记录", 1)
    heading(doc, "7.1  测试方法", 2)
    bullet(doc, "**组件级探针：** 用独立的 C# 探针通过反射调用 `TextExtractor`、`TranslationService` 与 `CreateTrayIcon`，在不启动完整 UI 的情况下验证具体函数。")
    bullet(doc, "**UIA 文本夹具：** 创建一个包含多行 TextBox 与 RichTextBox 的测试窗口，模拟普通文本控件与富文本控件；真实调用 `ExtractAt` 与 `GetSelectedText`。")
    bullet(doc, "**UI 演示：** 用反射构造 `TranslationForm`，在桌面上展示真实卡片，检查三档范围切换、复制、关闭和自适应高度。")
    bullet(doc, "**端到端系统输入：** 在真实桌面会话中用系统鼠标移动、拖选、点击、右键与键盘事件驱动测试窗口和程序，检查按钮、卡片、快捷键与日志。")
    bullet(doc, "**真实网络与本地模拟：** MyMemory 使用真实 HTTPS 接口；DeepSeek 使用本地 TcpListener 模拟 `/chat/completions`，检查请求头、请求体、响应解析与缓存。")
    bullet(doc, "**托盘注册验证：** 直接调用 `Shell_NotifyIcon` 并检查返回值、`Shell_NotifyIconGetRect` 以及 `HKCU\\Control Panel\\NotifyIconSettings` 记录；修复后运行正式 exe 复核。")

    heading(doc, "7.2  测试结果矩阵", 2)
    add_table(doc,
              ["测试项", "方法 / 输入", "预期", "实际结果"],
              [
                  ["构建", "build.ps1（csc 14.8.10001.0）", "无错误生成 x64 GUI exe", "通过；输出 88,576 字节；无警告；图标嵌入成功"],
                  ["MyMemory 基础", "hello / 英文句子 / 法文", "返回中文译文", "hello→您好；英文句子→中文；法文→中文"],
                  ["中译英", "你好，世界", "返回英文", "Hello world"],
                  ["分块与缓存", "约 220 字符长文本；重复 hello", "完整译文；第二次命中缓存", "通过；`cached=True`"],
                  ["UIA 夹具取词", "TextBox / RichTextBox 上悬停点", "返回 Word/Line/Paragraph", "RichTextBox 命中 intelligence 及对应行/段；TextBox 返回行/段并回退"],
                  ["UIA 选区", "夹具中选中文字", "返回选中字符串", "TextBox 返回 The quick brown fox；RichTextBox 返回已选片段"],
                  ["UI 卡片", "UiDemo 弹窗", "标签切换、译文、复制、关闭", "quick→快速；复制写剪贴板；窗口按内容自适应高度；× 正常关闭"],
                  ["悬停→按钮→卡片", "真实系统鼠标事件", "按钮出现、点击后弹窗", "日志记录按钮显示与弹窗打开；截图确认卡片译文"],
                  ["划词流程", "拖选文字后点击按钮", "出现选区按钮并翻译选中文字", "成功捕获选区（如 day.→天。）；剪贴板哨兵保持不变"],
                  ["右键与 Alt+T", "右键选中文字；Alt+T；Esc", "右键菜单保留且出现按钮；快捷键与关闭有效", "日志确认 right=True、Alt+T 捕获；Esc 关闭卡片"],
                  ["DeepSeek 路径", "本地模拟 /chat/completions", "请求格式正确、解析响应、缓存", "通过；Authorization、Body、译文解析与缓存均符合预期"],
                  ["托盘图标（修复前）", "诊断程序直接调用 Shell_NotifyIcon", "图标注册成功", "失败：NIM_ADD=False, err=5（Access Denied）"],
                  ["托盘图标（修复后）", "完整性标签改为 High 后重新运行", "NIM_ADD 成功且出现在系统设置", "NIM_ADD=True, err=0；GetRect 成功；正式 exe 产生 NotifyIconSettings 记录"],
                  ["Edge / Word 最终悬停", "用户实际使用确认", "浏览器、Word 基本功能可用", "用户反馈“已实现基本功能”；建议继续按实际页面确认个别 UIA 限制"],
              ],
              widths=[3.2, 5.3, 4.0, 4.1], font_size=8.4, header_size=8.8, first_col_bold=True)

    heading(doc, "7.3  验收结论", 2)
    para(doc, "最终交付的 `SystemTranslator.exe` 可以在 Windows 11 专业版 26H2 上独立启动并注册托盘图标；MyMemory 免费翻译、悬停/划词/右键/快捷键、范围切换、复制、缓存、托盘菜单与可选 DeepSeek 路径均已实现并通过对应层级测试。用户已确认基本功能可用。仍需注意的边界是：悬停取词依赖目标程序暴露 UI Automation 文本，个别页面/控件可能只能使用划线取词或快捷键；MyMemory 为第三方免费服务，其质量与额度会变化。")

    # ------------------------------------------------------------------ 8
    heading(doc, "8  已知限制与后续优化", 1)
    add_table(doc,
              ["类别", "当前限制", "后续可选优化"],
              [
                  ["悬停取词覆盖", "仅支持向 UI Automation 暴露 TextPattern 的程序；图片、扫描 PDF、游戏画面、部分自绘/聊天界面不会触发悬停。", "增加 Windows OCR 兜底（截图识别光标附近文字）；增加更多程序适配。"],
                  ["浏览器/Office 差异", "Chromium 的 RangeFromPoint 已做词框校验规避；个别复杂页面、缩放/滚动状态仍可能取词失败。", "收集失败样本继续调校；对特定浏览器提供可选扩展方案。"],
                  ["MyMemory 质量与额度", "免费机器翻译，译文较生硬；匿名约 5,000 字符/天，可能限流。", "填写 myMemoryEmail、接入百度/DeepL 免费额度，或更多引擎路由。"],
                  ["DeepSeek 使用方式", "默认关闭；Key 以明文保存在配置；只支持手动点击「AI 精译」，不会自动回退。", "可加密存储 Key；增加预算上限与更多手动触发入口。"],
                  ["系统集成", "未包含开机自启、图形设置界面、自定义快捷键、自动更新、代码签名。", "增加托盘自启开关、Win11 设置页、安装器与签名。"],
                  ["分发", "未签名 exe 可能触发 SmartScreen 提示；从 DSH 沙箱工作区直接复制可能带上 Low 标签导致托盘不可见。", "使用正式代码签名证书；发行包内附 icacls 说明或安装器自动设置 High 标签。"],
                  ["多显示器 DPI", "已处理主显示器 DPI 缩放；混合 DPI 多屏的跨屏重排未做完整验证。", "按窗口所在显示器动态重算 Scale 与字体。"],
              ],
              widths=[2.6, 7.4, 6.6], font_size=8.6, header_size=9.0, first_col_bold=True)
    para(doc, "隐私与安全方面：默认翻译会把所取文本发送给 MyMemory；点击「AI 精译」会把当前范围文本发送给 DeepSeek。API Key 只存在本机 `translator.config.json`；`debug` 默认关闭，不写包含取词内容的日志；程序没有遥测或额外上传逻辑。")

    # ------------------------------------------------------------------ 9
    heading(doc, "9  附录", 1)
    heading(doc, "附录 A  默认配置 translator.config.json", 2)
    add_code(doc, r'''{
  "hoverDelayMs": 550,
  "hoverEnabled": true,
  "selectionPillEnabled": true,
  "rightClickPillEnabled": true,
  "myMemoryEmail": "",
  "deepSeekEnabled": false,
  "deepSeekApiKey": "",
  "deepSeekBaseUrl": "https://api.deepseek.com",
  "deepSeekModel": "deepseek-chat",
  "debug": false
}''')
    heading(doc, "附录 B  重新编译与验证命令速查", 2)
    add_code(doc, r'''# 1. 退出正在运行的 SystemTranslator（托盘右键退出，或任务管理器结束）
# 2. 在普通 PowerShell 中构建（不要在低权限沙箱中执行 icacls）
powershell -NoProfile -ExecutionPolicy Bypass -File D:\AI\deepseek\translator\build.ps1

# 3. 检查输出与完整性标签
Get-Item D:\AI\deepseek\translator\dist\SystemTranslator.exe |
  Select-Object FullName, Length, LastWriteTime
icacls D:\AI\deepseek\translator\dist\SystemTranslator.exe |
  Select-String "Mandatory Label"
# 期望：Mandatory Label\High Mandatory Level:(NW)

# 4. 重新启动并检查托盘注册（可选）
Start-Process D:\AI\deepseek\translator\dist\SystemTranslator.exe
Get-ChildItem 'HKCU:\Control Panel\NotifyIconSettings' | ForEach-Object {
  $p = Get-ItemProperty $_.PSPath
  if ($p.ExecutablePath -like '*SystemTranslator*') {
    $p | Select-Object ExecutablePath, InitialTooltip, IsPromoted
  }
}''')
    heading(doc, "附录 C  运行时文件与常见路径", 2)
    add_table(doc,
              ["路径", "何时产生", "用途 / 备注"],
              [
                  ["dist\\SystemTranslator.exe", "构建产物", "正式程序；88,576 字节；High 完整性标签；已嵌入「译」图标。"],
                  ["dist\\translator.config.json", "交付附带 / 首次运行自动生成", "全部可调参数与 DeepSeek Key（如启用）。"],
                  ["dist\\translator.cache.json", "首次翻译成功后", "本地翻译缓存，最多约 800 条；可安全删除，删除后下次会重新请求。"],
                  ["dist\\translator.log", "仅 debug=true 时", "调试日志，可能含被翻译文本；排障后建议关闭 debug 或删除。"],
                  ["dist\\app.manifest", "构建时复制", "与 src\\app.manifest 相同，仅作参考；运行不读取。"],
              ],
              widths=[4.5, 4.5, 7.6], font_size=8.8, header_size=9.0, first_col_bold=True)
    heading(doc, "附录 D  术语表", 2)
    add_table(doc,
              ["术语", "含义"],
              [
                  ["UI Automation（UIA）", "Windows 的无障碍自动化接口；本程序用 TextPattern 读取光标处或选区的文本。"],
                  ["TextPattern / TextPatternRange", "UIA 的文本模式与文本范围；可扩展为词、行、段落，并获取选区或包围盒。"],
                  ["RangeFromPoint / RangeFromChild", "TextPattern 的两个取范围方法：按屏幕坐标取最近范围、按子元素取对应文本切片。"],
                  ["WH_MOUSE_LL / WH_KEYBOARD_LL", "Windows 低级鼠标/键盘钩子，可在全局范围感知输入事件。"],
                  ["WS_EX_NOACTIVATE", "窗口扩展样式：显示窗口时不激活、不抢键盘焦点。"],
                  ["UIPI", "User Interface Privilege Isolation；阻止低完整性进程向高完整性进程发送窗口消息。"],
                  ["Low / High 完整性标签", "Windows 对文件/进程的强制完整性级别（Mandatory Label）；Low 文件启动的进程无法与 High 进程正常进行 UIPI 通信。"],
                  ["Shell_NotifyIcon", "向资源管理器通知区域添加/修改/删除托盘图标的 Win32 API；失败时返回 False 与 GetLastError。"],
                  ["NIM_ADD / NIM_DELETE / NIM_SETVERSION", "Shell_NotifyIcon 的添加、删除与设置回调版本消息。"],
                  ["NotifyIconSettings", "Windows 11 保存各程序托盘图标显示/隐藏配置的注册表位置（HKCU\\Control Panel\\NotifyIconSettings）。"],
                  ["csc.exe", "Windows 自带的 C# 命令行编译器；本项目位于 .NET Framework 4.0 目录下，版本 14.8.10001.0。"],
              ],
              widths=[4.6, 12.0], font_size=8.7, header_size=9.0, first_col_bold=True)
    heading(doc, "附录 E  参考链接", 2)
    for text in [
        "MyMemory 使用限额：https://mymemory.translated.net/doc/usagelimits.php",
        "MyMemory API 规范：https://mymemory.translated.net/doc/spec.php",
        "DeepL/MCP 等翻译方案对比资料（前期调研）：https://developers.deepl.com/docs/mcp",
        "Microsoft UI Automation TextPattern 文档：https://learn.microsoft.com/windows/win32/winauto/uiauto-textpattern-interface",
        "Microsoft Shell_NotifyIcon 文档：https://learn.microsoft.com/windows/win32/api/shellapi/nf-shellapi-shell_notifyiconw",
        "DSH 关于 workspace-write Low Integrity 与 Shell_NotifyIcon 的讨论：https://github.com/deepseek-ai/deepseek-harness/discussions/10428",
        "Chromium RangeFromPoint 偏差的公开修复参考：https://github.com/kakuyo1/lens/pull/49",
    ]:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Cm(0.55)
        p.paragraph_format.first_line_indent = Cm(-0.35)
        p.paragraph_format.space_after = Pt(2.5)
        p.paragraph_format.line_spacing = 1.25
        r = p.add_run("• ")
        set_run_font(r, size=9.2, bold=True, color=MIDBLUE)
        add_rich(p, text, size=9.2, color=DARK)
    heading(doc, "附录 F  文档修订记录", 2)
    add_table(doc,
              ["版本", "日期", "修改内容", "作者"],
              [
                  ["v1.1", "2026-12-30", "嵌入与托盘一致的蓝底白字「译」程序图标；更新 exe 大小与分发说明。", "DeepSeek Harness"],
                  ["v1.0", "2026-12-29", "初版：整理可执行文件制作过程、源码与构建说明、13 项问题记录、测试结果与限制。", "DeepSeek Harness"],
              ],
              widths=[1.6, 2.8, 10.0, 2.2], font_size=9.0, header_size=9.2, align_center_cols=[0,1,3])

    # Final spacer / sign-off
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(20)
    r = p.add_run("— 完 —")
    set_run_font(r, size=9, color=LIGHTGRAY)

    doc.save(OUTPUT)
    print("saved:", OUTPUT)


if __name__ == "__main__":
    build()
