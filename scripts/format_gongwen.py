#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""公文排版器（按《公文格式》全国统一标准）。

用法：
    python format_gongwen.py 输入.docx [输出.docx] [--strict-fonts] [--title-font 字体]

默认行为：
  * 自动识别标题、正文、一级/二级/三级/四级标题、附件说明、发文机关署名、成文日期、
    以及可选的版头（份号、密级、紧急程度、签发人、发文字号）；
  * 按规范设置页面（A4、上3.7/下3.5/左2.8/右2.6cm）、固定行距（正文28磅、标题35磅）、
    字体字号、首行缩进、页码（－1－，单页居右、双页居左）；
  * 自动检测本机字体：规范字体缺失时替换为等效字体并在报告中说明；
  * 使用 --strict-fonts 时严格写入规范字体名（适合发给已装字体的单位）。

输出：默认生成「原名_公文格式.docx」，并打印排版报告。
"""

from __future__ import annotations

import argparse
import json
import os
import re
import sys

try:
    from docx import Document
    from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING, WD_TAB_ALIGNMENT
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Cm, Pt, RGBColor
    from docx.text.paragraph import Paragraph
except ImportError:  # pragma: no cover
    sys.stderr.write("缺少 python-docx，请先安装：pip install python-docx\n")
    raise

# --------------------------------------------------------------------------
# 规范参数
# --------------------------------------------------------------------------
SIZE_TITLE = Pt(22)     # 二号
SIZE_BODY = Pt(16)      # 三号
SIZE_PAGE = Pt(14)      # 四号（页码）
LINE_TITLE = 35         # 标题固定行距 33~36 磅，取中间值
LINE_BODY = 28          # 正文固定行距 28 磅
CHAR_TWIPS = 320        # 一个三号字的宽度（16pt = 320 twips）
CHAR_SPACING = -5       # 字符间距紧缩 0.25 磅，使每行正好排 28 个字

FONT_TITLE = "方正小标宋简体"
FONT_BODY = "仿宋_GB2312"
FONT_H1 = "黑体"
FONT_H2 = "楷体_GB2312"
FONT_PAGE = "宋体"
FONT_LATIN = "Times New Roman"

# 各字体在本机的候选识别关键词（小写，包含匹配）
FONT_CANDIDATES = {
    "方正小标宋简体": ["方正小标宋", "fzxiaobiaosong", "fzxbs", "小标宋"],
    "仿宋_GB2312": ["仿宋_gb2312", "fangsong_gb2312", "fzfsk", "fzfs"],
    "仿宋": ["仿宋", "fangsong"],
    "楷体_GB2312": ["楷体_gb2312", "kaiti_gb2312", "fzktk", "fzkt"],
    "楷体": ["楷体", "kaiti"],
    "黑体": ["黑体", "simhei"],
    "宋体": ["宋体", "simsun"],
}

# rPr 中排在 w:spacing 之后的元素（用于把字符间距插到正确位置）
_AFTER_RPR_SPACING = (
    "w:w", "w:kern", "w:position", "w:sz", "w:szCs", "w:highlight", "w:u",
    "w:effect", "w:bdr", "w:shd", "w:fitText", "w:vertAlign", "w:rtl",
    "w:cs", "w:em", "w:lang", "w:eastAsianLayout", "w:specVanish", "w:oMath",
)
# pPr 中排在 w:ind 之后的元素
_AFTER_PPR_IND = (
    "w:contextualSpacing", "w:mirrorIndents", "w:suppressOverlap", "w:jc",
    "w:textDirection", "w:textAlignment", "w:textboxTightWrap", "w:outlineLvl",
    "w:divId", "w:cnfStyle", "w:rPr", "w:sectPr", "w:pPrChange",
)

# --------------------------------------------------------------------------
# 识别用正则
# --------------------------------------------------------------------------
RE_COPYNUM = re.compile(r"^\d{6}$")
RE_SECRET = re.compile(r"^(绝密|机密|秘密)(\s*★\s*\d+\s*年?)?$")
RE_URGENT = re.compile(r"^(特急|加急|平急)$")
RE_SIGNER = re.compile(r"^签\s*发\s*人\s*[：:]\s*(.+)$")
RE_DOCNUM = re.compile(r"[〔\[［]\s*\d{4}\s*[〕\]］]\s*\d+\s*号\s*$")
RE_DATE = re.compile(
    r"^(?:\d{4}|[〇○零一二三四五六七八九]{4})\s*年\s*"
    r"(?:\d{1,2}|[一二三四五六七八九十]{1,3})\s*月\s*"
    r"(?:\d{1,2}|[一二三四五六七八九十]{1,3})\s*日$"
)
RE_ATTACH = re.compile(r"^附\s*件\s*[0-9]*\s*[：:]")
RE_BANJI = re.compile(r"^(抄\s*送\s*[：:]|印\s*发)")
RE_H1 = re.compile(r"^[一二三四五六七八九十百]+\s*、")
RE_H2 = re.compile(r"^[（(]\s*[一二三四五六七八九十百]+\s*[）)]")
RE_H3 = re.compile(r"^\d{1,2}\s*[.．、]\s*[^\d\s]")
RE_H4 = re.compile(r"^[（(]\s*\d{1,2}\s*[）)]")

BANTOU_KINDS = {"copynum", "secret", "urgent", "signer", "docnum", "redhead", "redhead_plain"}


# --------------------------------------------------------------------------
# 字体检测
# --------------------------------------------------------------------------
def installed_font_tokens():
    """返回本机已安装字体的可识别标记集合（小写）。"""
    tokens = set()
    if os.name == "nt":
        try:
            import winreg

            key = winreg.OpenKey(
                winreg.HKEY_LOCAL_MACHINE,
                r"SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts",
            )
            i = 0
            while True:
                try:
                    name, value, _ = winreg.EnumValue(key, i)
                except OSError:
                    break
                tokens.add(str(name).lower())
                tokens.add(str(value).lower())
                i += 1
        except Exception:
            pass
        fonts_dir = os.path.join(os.environ.get("WINDIR", r"C:\Windows"), "Fonts")
        try:
            for fname in os.listdir(fonts_dir):
                tokens.add(fname.lower())
        except Exception:
            pass
    return tokens


def resolve_fonts(strict: bool, title_override: str | None):
    """返回 (字体映射, 替换说明列表)。"""
    if strict:
        return {
            "title": (title_override or FONT_TITLE, False),
            "body": FONT_BODY,
            "h1": FONT_H1,
            "h2": FONT_H2,
            "page": FONT_PAGE,
        }, []

    tokens = installed_font_tokens()

    def has(name: str) -> bool:
        for kw in FONT_CANDIDATES.get(name, [name.lower()]):
            if any(kw in tok for tok in tokens):
                return True
        return False

    def pick(name: str, fallbacks=()):
        if has(name):
            return name
        for fb in fallbacks:
            if has(fb):
                return fb
        return "宋体"

    report = []
    # 标题：方正小标宋 → 宋体加粗
    if title_override:
        title_font, title_bold = title_override, False
    elif has(FONT_TITLE):
        title_font, title_bold = FONT_TITLE, False
    else:
        title_font, title_bold = "宋体", True
        report.append("标题：方正小标宋简体 → 宋体（加粗）")
    # 正文：仿宋_GB2312 → 仿宋 → 宋体
    body_font = pick(FONT_BODY, ("仿宋",))
    if body_font != FONT_BODY:
        report.append(f"正文：{FONT_BODY} → {body_font}")
    # 二级标题：楷体_GB2312 → 楷体 → 宋体
    h2_font = pick(FONT_H2, ("楷体",))
    if h2_font != FONT_H2:
        report.append(f"二级标题：{FONT_H2} → {h2_font}")
    # 一级标题黑体、页码宋体一般都在
    h1_font = pick(FONT_H1)
    page_font = pick(FONT_PAGE)
    return {
        "title": (title_font, title_bold),
        "body": body_font,
        "h1": h1_font,
        "h2": h2_font,
        "page": page_font,
    }, report


# --------------------------------------------------------------------------
# 底层 XML 工具
# --------------------------------------------------------------------------
def set_run_font(run, cn_font: str, size, bold=None, latin=FONT_LATIN,
                 char_twips=CHAR_SPACING, color=RGBColor(0, 0, 0)):
    """设置一个 run 的中西文字体、字号、加粗、字符间距与颜色（默认黑色）。"""
    run.font.size = size
    run.font.name = latin
    rPr = run._r.get_or_add_rPr()
    rFonts = rPr.get_or_add_rFonts()
    rFonts.set(qn("w:eastAsia"), cn_font)
    rFonts.set(qn("w:cs"), latin)
    if bold is not None:
        run.font.bold = bold
    if color is not None:
        run.font.color.rgb = color
    if char_twips:
        sp = rPr.find(qn("w:spacing"))
        if sp is None:
            sp = OxmlElement("w:spacing")
            rPr.insert_element_before(sp, *_AFTER_RPR_SPACING)
        sp.set(qn("w:val"), str(char_twips))


def set_line(p, line_pt: float):
    pf = p.paragraph_format
    pf.line_spacing = Pt(line_pt)
    pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    # 关闭段落样式的“自动段前/段后间距”（Normal (Web) 等样式会带 beforeAutospacing）
    pPr = p._p.pPr
    if pPr is not None:
        sp = pPr.find(qn("w:spacing"))
        if sp is not None:
            sp.set(qn("w:beforeAutospacing"), "0")
            sp.set(qn("w:afterAutospacing"), "0")


def set_indent(p, first=None, left=None, right=None, hanging=None):
    """按“字”设置缩进（1 字 = 三号 16pt = 320 twips）。None 表示清除该项。"""
    pPr = p._p.get_or_add_pPr()
    ind = pPr.find(qn("w:ind"))
    if ind is None:
        ind = OxmlElement("w:ind")
        pPr.insert_element_before(ind, *_AFTER_PPR_IND)
    for chars_attr, twips_attr, value in (
        ("w:firstLineChars", "w:firstLine", first),
        ("w:leftChars", "w:left", left),
        ("w:rightChars", "w:right", right),
        ("w:hangingChars", "w:hanging", hanging),
    ):
        if value is None:
            for attr in (chars_attr, twips_attr):
                if ind.get(qn(attr)) is not None:
                    del ind.attrib[qn(attr)]
        else:
            ind.set(qn(chars_attr), str(int(value * 100)))
            ind.set(qn(twips_attr), str(int(value * CHAR_TWIPS)))


def set_alignment(p, align):
    p.alignment = align


def is_red_head(p) -> bool:
    """判断是否为红色大字（发文机关标志/红头）。"""
    for run in p.runs:
        try:
            size = run.font.size
            color = run.font.color
            if size is None or size < Pt(24):
                continue
            rgb = color.rgb
            if rgb is None:
                continue
            r, g, b = rgb[0], rgb[1], rgb[2]
            if r > 170 and g < 110 and b < 110:
                return True
        except Exception:
            continue
    return False


def classify(text: str) -> str:
    if RE_COPYNUM.match(text):
        return "copynum"
    if RE_SECRET.match(text):
        return "secret"
    if RE_URGENT.match(text):
        return "urgent"
    if RE_SIGNER.match(text):
        return "signer"
    if RE_DOCNUM.search(text):
        return "docnum"
    if RE_DATE.match(text):
        return "date"
    if RE_ATTACH.match(text):
        return "attach"
    if RE_BANJI.match(text):
        return "banji"
    if RE_H1.match(text):
        return "h1"
    if RE_H2.match(text):
        return "h2"
    if RE_H3.match(text):
        return "h3"
    if RE_H4.match(text):
        return "h4"
    return "body"


def clear_runs(p):
    for r in list(p.runs):
        r._r.getparent().remove(r._r)


def add_run(p, text, font, size, bold=None, latin=FONT_LATIN, color=RGBColor(0, 0, 0)):
    run = p.add_run(text)
    set_run_font(run, font, size, bold, latin, color=color)
    return run


def break_title(text: str, chars_per_line: int = 20) -> str:
    """标题过长时，在“及/和/与/暨”等连接词处换行，避免把词拆到两行中间。"""
    if len(text) <= chars_per_line:
        return text
    for conj in ("暨", "及", "和", "与"):
        idx = text.rfind(conj)
        if 12 <= idx <= chars_per_line and idx < len(text) - 4:
            return text[:idx] + "\n" + text[idx:]
    return text


def style_heading_level(p) -> int | None:
    """按段落样式名识别标题级别（Heading 1/2/3 或 标题 1/2/3）。"""
    try:
        name = (p.style.name or "").lower()
    except Exception:
        return None
    m = re.search(r"(heading|标题)\s*([1-4])", name)
    if m:
        return int(m.group(2))
    sid = (getattr(p.style, "style_id", "") or "").lower()
    m = re.search(r"(heading|标题)([1-4])", sid)
    return int(m.group(2)) if m else None


def is_list_para(p) -> bool:
    """判断是否为项目符号/编号列表段落（样式名含 List，或直接带 numPr）。"""
    try:
        name = (p.style.name or "").lower()
        if "list" in name:
            return True
    except Exception:
        pass
    pPr = p._p.pPr
    return pPr is not None and pPr.find(qn("w:numPr")) is not None


def has_drawing(p) -> bool:
    """段落里是否含图片/图形。"""
    return (
        p._p.find(".//" + qn("w:drawing")) is not None
        or p._p.find(".//" + qn("w:pict")) is not None
    )


def is_subtitle_style(p) -> bool:
    try:
        name = (p.style.name or "").lower()
    except Exception:
        return False
    return "subtitle" in name or "副标题" in name


def remove_paragraph(p):
    el = p._p
    if el.getparent() is not None:
        el.getparent().remove(el)


def insert_empty_before(p, line_pt=LINE_BODY):
    new_p = OxmlElement("w:p")
    p._p.addprevious(new_p)
    np = Paragraph(new_p, p._parent)
    set_line(np, line_pt)
    set_indent(np)
    return np


# --------------------------------------------------------------------------
# 页面与页码
# --------------------------------------------------------------------------
def set_page_setup(doc):
    # 只调整第一节（公文通常为单节；后续分节可能是横向表格等，保持原样）
    sections = doc.sections
    if not sections:
        return
    section = sections[0]
    section.page_width = Cm(21.0)
    section.page_height = Cm(29.7)
    section.top_margin = Cm(3.7)
    section.bottom_margin = Cm(3.5)
    section.left_margin = Cm(2.8)
    section.right_margin = Cm(2.6)
    section.header_distance = Cm(1.5)
    section.footer_distance = Cm(2.8)
    # 文档网格：每页 22 行（行距 28 磅）
    sectPr = section._sectPr
    for dg in sectPr.findall(qn("w:docGrid")):
        sectPr.remove(dg)
    docGrid = OxmlElement("w:docGrid")
    docGrid.set(qn("w:type"), "lines")
    docGrid.set(qn("w:linePitch"), str(int(LINE_BODY * 20)))  # 560 twips
    sectPr.append(docGrid)


def reset_footer(footer):
    footer.is_linked_to_previous = False
    paras = footer.paragraphs
    if not paras:
        para = footer.add_paragraph()
        paras = [para]
    for p in paras[1:]:
        p._p.getparent().remove(p._p)
    p = paras[0]
    for r in list(p.runs):
        r._r.getparent().remove(r._r)
    return p


def add_page_field(paragraph, font, size):
    run = paragraph.add_run()
    r = run._r
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = " PAGE "
    fld_sep = OxmlElement("w:fldChar")
    fld_sep.set(qn("w:fldCharType"), "separate")
    placeholder = OxmlElement("w:t")
    placeholder.text = "1"
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")
    for el in (fld_begin, instr, fld_sep, placeholder, fld_end):
        r.append(el)
    set_run_font(run, font, size, False, latin=font, char_twips=0)


def clear_headers(doc):
    """清空页眉（公文不使用页眉，只保留页码）。"""
    for section in doc.sections:
        for hdr in (section.header, section.even_page_header, section.first_page_header):
            try:
                hdr.is_linked_to_previous = False
                ps = hdr.paragraphs
                if not ps:
                    hdr.add_paragraph()
                    ps = hdr.paragraphs
                for p in ps[1:]:
                    p._p.getparent().remove(p._p)
                for r in list(ps[0].runs):
                    r._r.getparent().remove(r._r)
            except Exception:
                continue


def add_page_numbers(doc, font):
    settings = doc.settings
    settings.odd_and_even_pages_header_footer = True
    for section in doc.sections:
        section.different_first_page_header_footer = False
        # 单页：居右空一字
        odd = reset_footer(section.footer)
        odd.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        set_line(odd, 14)
        odd.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
        set_indent(odd, right=1)
        add_run(odd, "－", font, SIZE_PAGE, latin=font)
        add_page_field(odd, font, SIZE_PAGE)
        add_run(odd, "－", font, SIZE_PAGE, latin=font)
        # 双页：居左空一字
        even = reset_footer(section.even_page_footer)
        even.alignment = WD_ALIGN_PARAGRAPH.LEFT
        set_line(even, 14)
        even.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
        set_indent(even, left=1)
        add_run(even, "－", font, SIZE_PAGE, latin=font)
        add_page_field(even, font, SIZE_PAGE)
        add_run(even, "－", font, SIZE_PAGE, latin=font)


# --------------------------------------------------------------------------
# 正文格式化
# --------------------------------------------------------------------------
def style_body_run(p, fonts, role):
    font = fonts["body"]
    bold = None
    if role == "h1":
        font, bold = fonts["h1"], False
    elif role == "h2":
        font, bold = fonts["h2"], False
    for run in p.runs:
        if run._r.find(qn("w:drawing")) is not None or run._r.find(qn("w:pict")) is not None:
            continue
        set_run_font(run, font, SIZE_BODY, bold)


def format_paragraph(p, role, fonts, has_signer, merge_info=None):
    if role == "redhead":
        return
    if role == "redhead_plain":
        # 纯文字的发文机关标志：排成红色小标宋
        text = p.text.strip()
        font, bold = fonts["title"]
        clear_runs(p)
        add_run(p, text, font, Pt(36), bold, color=RGBColor(0xFF, 0x00, 0x00))
        set_alignment(p, WD_ALIGN_PARAGRAPH.CENTER)
        set_line(p, 44)
        set_indent(p)
        return
    if role == "subtitle":
        # 标题下的副标题（居中短句）：楷体三号居中
        text = p.text.strip()
        clear_runs(p)
        add_run(p, text, fonts["h2"], SIZE_BODY)
        set_alignment(p, WD_ALIGN_PARAGRAPH.CENTER)
        set_line(p, LINE_BODY)
        set_indent(p)
        return
    if role == "image":
        # 图片段落：居中、不压缩行距（固定行距会把图片裁掉）
        set_alignment(p, WD_ALIGN_PARAGRAPH.CENTER)
        set_indent(p)
        pf = p.paragraph_format
        pf.line_spacing = 1.0
        pf.space_before = Pt(6)
        pf.space_after = Pt(6)
        return
    if role == "caption":
        # 图注：楷体小四、居中、单倍行距
        for run in p.runs:
            set_run_font(run, fonts["h2"], Pt(12), False)
        set_alignment(p, WD_ALIGN_PARAGRAPH.CENTER)
        set_indent(p)
        pf = p.paragraph_format
        pf.line_spacing = 1.0
        pf.space_before = Pt(0)
        pf.space_after = Pt(12)
        return
    if role == "empty":
        set_line(p, LINE_BODY)
        set_indent(p)
        return
    if role == "title":
        font, bold = fonts["title"]
        text = break_title(p.text.strip())
        # 去掉标题样式自带的边框、编号等装饰，保持公文标题简洁
        pPr = p._p.pPr
        if pPr is not None:
            for tag in ("w:pStyle", "w:pBdr", "w:numPr"):
                el = pPr.find(qn(tag))
                if el is not None:
                    pPr.remove(el)
        clear_runs(p)
        add_run(p, text, font, SIZE_TITLE, bold)
        set_alignment(p, WD_ALIGN_PARAGRAPH.CENTER)
        set_line(p, LINE_TITLE)
        set_indent(p)
        return
    if role == "signer":
        text = p.text.strip()
        m = re.match(r"^(签\s*发\s*人\s*[：:]\s*)(.*)$", text)
        clear_runs(p)
        if m:
            add_run(p, m.group(1), fonts["body"], SIZE_BODY)
            add_run(p, m.group(2), fonts["h2"], SIZE_BODY)
        else:
            add_run(p, text, fonts["body"], SIZE_BODY)
        set_alignment(p, WD_ALIGN_PARAGRAPH.RIGHT)
        set_line(p, LINE_BODY)
        set_indent(p, right=1)
        return
    if role == "docnum":
        style_body_run(p, fonts, "body")
        set_line(p, LINE_BODY)
        if has_signer:
            set_alignment(p, WD_ALIGN_PARAGRAPH.LEFT)
            set_indent(p, left=1)
        else:
            set_alignment(p, WD_ALIGN_PARAGRAPH.CENTER)
            set_indent(p)
        return
    if role == "docnum_signer":
        # 上行文：发文字号在左、签发人在右，同一行
        docnum_text, signer_text = merge_info
        clear_runs(p)
        add_run(p, docnum_text, fonts["body"], SIZE_BODY)
        add_run(p, "\t", fonts["body"], SIZE_BODY)
        m = re.match(r"^(签\s*发\s*人\s*[：:]\s*)(.*)$", signer_text)
        if m:
            add_run(p, m.group(1), fonts["body"], SIZE_BODY)
            add_run(p, m.group(2), fonts["h2"], SIZE_BODY)
        else:
            add_run(p, signer_text, fonts["body"], SIZE_BODY)
        set_alignment(p, WD_ALIGN_PARAGRAPH.LEFT)
        set_line(p, LINE_BODY)
        set_indent(p, left=1, right=1)
        # 右对齐制表位（版心宽 15.6cm，右空 1 字）
        p.paragraph_format.tab_stops.add_tab_stop(
            Cm(15.04), WD_TAB_ALIGNMENT.RIGHT
        )
        return
    if role in ("copynum", "secret", "urgent"):
        for run in p.runs:
            set_run_font(run, fonts["h1"], SIZE_BODY, False)
        set_alignment(p, WD_ALIGN_PARAGRAPH.LEFT)
        set_line(p, LINE_BODY)
        set_indent(p)
        return
    if role == "attach":
        style_body_run(p, fonts, "body")
        set_alignment(p, WD_ALIGN_PARAGRAPH.LEFT)
        set_line(p, LINE_BODY)
        set_indent(p, left=2)
        return
    if role == "date":
        style_body_run(p, fonts, "body")
        set_alignment(p, WD_ALIGN_PARAGRAPH.RIGHT)
        set_line(p, LINE_BODY)
        set_indent(p, right=4)
        return
    if role == "sig":
        style_body_run(p, fonts, "body")
        set_alignment(p, WD_ALIGN_PARAGRAPH.CENTER)
        set_line(p, LINE_BODY)
        set_indent(p)
        return
    if role == "byline":
        # 标题下的作者/时间行：仿宋三号居中
        style_body_run(p, fonts, "body")
        set_alignment(p, WD_ALIGN_PARAGRAPH.CENTER)
        set_line(p, LINE_BODY)
        set_indent(p)
        return
    if role == "sig_block":
        # 说明人/日期等带前缀署名块：右对齐，右空 4 字
        style_body_run(p, fonts, "body")
        set_alignment(p, WD_ALIGN_PARAGRAPH.RIGHT)
        set_line(p, LINE_BODY)
        set_indent(p, right=4)
        return
    if role == "footer":
        style_body_run(p, fonts, "body")
        set_alignment(p, WD_ALIGN_PARAGRAPH.CENTER)
        set_line(p, LINE_BODY)
        set_indent(p)
        return
    if role == "list":
        # 列表项：左空 3 字、悬挂 1 字，项目符号在 2 字处，换行后与正文对齐
        style_body_run(p, fonts, "body")
        set_alignment(p, WD_ALIGN_PARAGRAPH.JUSTIFY)
        set_line(p, LINE_BODY)
        set_indent(p, left=3, hanging=1)
        return
    if role == "to":  # 主送机关
        style_body_run(p, fonts, "body")
        set_alignment(p, WD_ALIGN_PARAGRAPH.LEFT)
        set_line(p, LINE_BODY)
        set_indent(p)
        return
    if role == "banji":
        style_body_run(p, fonts, "body")
        set_alignment(p, WD_ALIGN_PARAGRAPH.LEFT)
        set_line(p, LINE_BODY)
        set_indent(p)
        return
    # h1/h2/h3/h4/body
    style_body_run(p, fonts, role)
    set_alignment(p, WD_ALIGN_PARAGRAPH.JUSTIFY)
    set_line(p, LINE_BODY)
    set_indent(p, first=2)


def fit_images(doc, max_width_cm=15.4):
    """把超出正文宽度的图片等比缩放到版心内，避免压到页边距。"""
    max_w = Cm(max_width_cm)
    for shape in doc.inline_shapes:
        try:
            w = int(shape.width)
            if w > max_w:
                ratio = max_w / w
                shape.width = int(w * ratio)
                shape.height = int(int(shape.height) * ratio)
        except Exception:
            continue


def format_tables(doc, fonts, size_pt=12.0, line_pt=0.0):
    """表格：默认小四号仿宋、单倍行距（比正文紧凑）；底色与文字颜色保留。

    同时设置：行内禁止跨页断行（cantSplit）、首行作为表头跨页重复（tblHeader）。
    """
    for table in doc.tables:
        rows = table.rows
        if len(rows) > 1:
            trPr = rows[0]._tr.get_or_add_trPr()
            if trPr.find(qn("w:tblHeader")) is None:
                el = OxmlElement("w:tblHeader")
                trPr.insert_element_before(el, "w:tblCellSpacing", "w:jc", "w:hidden")
        for row in rows:
            trPr = row._tr.get_or_add_trPr()
            if trPr.find(qn("w:cantSplit")) is None:
                el = OxmlElement("w:cantSplit")
                trPr.insert_element_before(
                    el, "w:trHeight", "w:tblHeader", "w:tblCellSpacing", "w:jc", "w:hidden"
                )
        for row in table.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    for run in p.runs:
                        if run._r.find(qn("w:drawing")) is not None:
                            continue
                        # 表格底色可能较深，保留原有文字颜色，避免黑字压深底看不清
                        set_run_font(run, fonts["body"], Pt(size_pt), color=None)
                    if line_pt:
                        set_line(p, line_pt)
                    else:
                        pf = p.paragraph_format
                        pf.line_spacing = 1.0
                        pf.space_before = Pt(0)
                        pf.space_after = Pt(0)
                    set_indent(p)


# --------------------------------------------------------------------------
# 结构识别
# --------------------------------------------------------------------------
def analyze_structure(paras):
    texts = [p.text.strip() for p in paras]
    kinds = []
    for p, t in zip(paras, texts):
        if not t:
            kinds.append("image" if has_drawing(p) else "empty")
        elif is_red_head(p):
            kinds.append("redhead")
        else:
            kinds.append(classify(t))

    # 发文机关标志（红头文字）：后面紧跟发文字号/签发人的短行
    for i, k in enumerate(kinds):
        if k != "body" or len(texts[i]) > 30:
            continue
        j = i + 1
        while j < len(kinds) and kinds[j] == "empty":
            j += 1
        if j < len(kinds) and kinds[j] in ("docnum", "signer"):
            kinds[i] = "redhead_plain"

    title_idx = None
    for i, k in enumerate(kinds):
        if k not in BANTOU_KINDS and k != "empty":
            title_idx = i
            break
    if title_idx is None:
        return None

    # 多行标题：紧随标题、居中、无标点、不超过 30 字的短行并入标题
    j = title_idx + 1
    while j < len(kinds) and kinds[j] != "empty":
        if kinds[j] == "body" and is_subtitle_style(paras[j]):
            kinds[j] = "subtitle"
            break
        # 姓名行（2~4 个汉字）：若其后是正文段落，按作者/署名行处理，不并入标题
        if (
            kinds[j] == "body"
            and re.fullmatch(r"[\u4e00-\u9fa5]{2,4}", texts[j])
            and paras[j].alignment == WD_ALIGN_PARAGRAPH.CENTER
        ):
            k = j + 1
            while k < len(kinds) and kinds[k] == "empty":
                k += 1
            if k < len(kinds) and kinds[k] == "body" and len(texts[k]) > 30:
                kinds[j] = "byline"
                break
        if (
            kinds[j] == "body"
            and len(texts[j]) <= 30
            and not re.search(r"[，。；：！？、,.!?;:]", texts[j])
            and not re.match(r"^[（(]", texts[j])
            and paras[j].alignment == WD_ALIGN_PARAGRAPH.CENTER
        ):
            kinds[j] = "title"
            j += 1
            continue
        break

    # 标题下的括注（如“（汇报材料）”）按副标题处理
    if (
        j < len(kinds)
        and kinds[j] == "body"
        and re.fullmatch(r"[（(].{1,12}[）)]", texts[j])
        and paras[j].alignment == WD_ALIGN_PARAGRAPH.CENTER
    ):
        kinds[j] = "subtitle"

    # 样式为 Heading 1/2/3 的段落，即使文字没有“一、”“（一）”前缀也按标题处理
    for i in range(title_idx + 1, len(kinds)):
        if kinds[i] != "body":
            continue
        lvl = style_heading_level(paras[i])
        if lvl:
            kinds[i] = f"h{lvl}"

    # 项目符号/编号列表段落
    for i in range(title_idx + 1, len(kinds)):
        if kinds[i] == "body" and is_list_para(paras[i]):
            kinds[i] = "list"

    # 图片段落：居中、不压缩行距；其后的居中短句按图注处理
    for i in range(title_idx + 1, len(kinds)):
        if kinds[i] != "image":
            continue
        k = i + 1
        while k < len(kinds) and kinds[k] == "empty":
            k += 1
        if (
            k < len(kinds)
            and kinds[k] == "body"
            and len(texts[k]) <= 30
            and paras[k].alignment == WD_ALIGN_PARAGRAPH.CENTER
            and not re.search(r"[。；！？,.;!?]$", texts[k])
        ):
            kinds[k] = "caption"

    # 副标题：标题后紧跟的居中短句（常见于产品介绍、方案类文稿）
    subtitle_idx = None
    for i in range(title_idx + 1, len(kinds)):
        if kinds[i] == "empty":
            continue
        p = paras[i]
        if (
            kinds[i] == "body"
            and p.alignment == WD_ALIGN_PARAGRAPH.CENTER
            and len(texts[i]) <= 60
            and not re.search(r"[：:]$", texts[i])
        ):
            kinds[i] = "subtitle"
            subtitle_idx = i
        break

    # 成文日期：取标题之后最后一个整行日期
    date_idx = None
    for i in range(len(kinds) - 1, title_idx, -1):
        if kinds[i] == "date":
            date_idx = i
            break

    # 附件说明：标题之后第一个“附件：”
    attach_idx = None
    for i in range(title_idx + 1, len(kinds)):
        if kinds[i] == "attach":
            attach_idx = i
            break

    # 署名：成文日期之前、连续的非空短段
    sig_idxs = []
    if date_idx is not None:
        j = date_idx - 1
        while j > title_idx:
            t = texts[j]
            if not t:
                break
            if len(t) <= 40 and not re.search(r"[。；;：:]$", t) and kinds[j] not in (
                "attach", "banji", "date", "copynum", "secret", "urgent", "signer", "docnum",
            ):
                sig_idxs.insert(0, j)
                j -= 1
            else:
                break

    # 主送机关：标题后第一段正文，以冒号结尾且不长
    to_idx = None
    for i in range(title_idx + 1, len(kinds)):
        if kinds[i] == "empty":
            continue
        t = texts[i]
        if kinds[i] == "body" and len(t) <= 80 and re.search(r"[：:]$", t):
            to_idx = i
        break

    # 标题下的作者/时间行（如“陈婧雯”“工作时间：…”）居中
    j = title_idx + 1
    while j < len(kinds) and kinds[j] == "empty":
        j += 1
    if j < len(kinds) and kinds[j] == "body":
        t = texts[j]
        k = j + 1
        while k < len(kinds) and kinds[k] == "empty":
            k += 1
        next_time = k < len(kinds) and bool(re.match(r"^(工作时间|时间|日期)\s*[：:]", texts[k]))
        if (
            (len(t) <= 15 and not re.search(r"[，。；：！？、,.!?;:]", t) and next_time)
            or re.match(r"^(姓名|作者)\s*[：:]", t)
        ):
            kinds[j] = "byline"
            if next_time:
                kinds[k] = "byline"

    # 带前缀的署名/日期（如“说明人：…”“日期：…”）：按右对齐署名块处理
    for i in range(title_idx + 1, len(kinds) - 1):
        if not re.match(r"^(说明人|申请人|承诺人|报告人|经办人|签字|署名)\s*[：:]", texts[i]):
            continue
        k = i + 1
        while k < len(kinds) and kinds[k] == "empty":
            k += 1
        if k < len(kinds) and re.match(r"^日\s*期\s*[：:]\s*\d{4}\s*年", texts[k]):
            kinds[i] = "sig_block"
            kinds[k] = "sig_block"
        break

    # 文末居中的联系信息行（如“平台地址：… 微信小程序：…”）保持居中
    for i in range(len(kinds) - 1, title_idx, -1):
        if kinds[i] == "empty":
            continue
        if (
            kinds[i] == "body"
            and paras[i].alignment == WD_ALIGN_PARAGRAPH.CENTER
            and len(texts[i]) <= 80
        ):
            kinds[i] = "footer"
        break

    return texts, kinds, title_idx, date_idx, attach_idx, sig_idxs, to_idx, subtitle_idx


# --------------------------------------------------------------------------
# 主流程
# --------------------------------------------------------------------------
def convert(input_path: str, output_path: str, strict_fonts: bool, title_override,
            keep_header=False, table_size=12.0, table_line=0.0):
    doc = Document(input_path)
    fonts, substitutions = resolve_fonts(strict_fonts, title_override)

    # 1. 页面
    set_page_setup(doc)
    if not keep_header:
        clear_headers(doc)

    # 2. 基础样式
    normal = doc.styles["Normal"]
    normal.font.name = FONT_LATIN
    normal.font.size = SIZE_BODY
    normal.element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), fonts["body"])
    normal.paragraph_format.line_spacing = Pt(LINE_BODY)
    normal.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY

    paras = list(doc.paragraphs)
    structure = analyze_structure(paras)
    if structure is None:
        # 没有可识别的段落正文（例如整篇内容都在表格里），仅处理页面、表格与页码
        format_tables(doc, fonts, table_size, table_line)
        fit_images(doc)
        add_page_numbers(doc, fonts["page"])
        doc.save(output_path)
        return {
            "output": output_path,
            "title_index": None,
            "counts": {},
            "substitutions": substitutions,
            "warning": "未识别到段落正文（可能整篇内容在表格中），仅完成页面与表格排版",
            "fonts": {
                "title": fonts["title"][0],
                "body": fonts["body"],
                "h1": fonts["h1"],
                "h2": fonts["h2"],
                "page": fonts["page"],
            },
        }
    texts, kinds, title_idx, date_idx, attach_idx, sig_idxs, to_idx, subtitle_idx = structure

    roles = dict(enumerate(kinds))
    roles[title_idx] = "title"
    if subtitle_idx is not None:
        roles[subtitle_idx] = "subtitle"
    if to_idx is not None:
        roles[to_idx] = "to"
    for i in sig_idxs:
        roles[i] = "sig"
    if date_idx is not None:
        roles[date_idx] = "date"

    # 上行文：发文字号与签发人合并为一行
    merge_info = None
    signer_all = [i for i, k in enumerate(kinds) if k == "signer"]
    docnum_all = [i for i, k in enumerate(kinds) if k == "docnum"]
    if signer_all and docnum_all:
        si, di = signer_all[0], docnum_all[0]
        if abs(si - di) == 1:
            first, second = min(si, di), max(si, di)
            merge_info = (paras[di].text.strip(), paras[si].text.strip())
            roles[first] = "docnum_signer"
            roles[second] = "removed"
            remove_paragraph(paras[second])

    # 3. 调整空行：附件前空一行；署名距正文 3 空行；署名与日期之间不空行
    last_body = title_idx
    if sig_idxs:
        end_scan = sig_idxs[0]
    elif date_idx is not None:
        end_scan = date_idx
    else:
        end_scan = len(kinds)
    for i in range(title_idx + 1, end_scan):
        if kinds[i] != "empty":
            last_body = i
    if sig_idxs:
        first_sig = paras[sig_idxs[0]]
        prev = paras[last_body]
        # 删除 prev 与 first_sig 之间的空段
        el = prev._p.getnext()
        while el is not None and el is not first_sig._p:
            nxt = el.getnext()
            if el.tag == qn("w:p") and not Paragraph(el, first_sig._parent).text.strip():
                el.getparent().remove(el)
            el = nxt
        for _ in range(3):
            insert_empty_before(first_sig)
    if attach_idx is not None:
        attach_p = paras[attach_idx]
        # 找到附件前最后一个非空段
        j = attach_idx - 1
        while j > title_idx and kinds[j] == "empty":
            j -= 1
        prev_p = paras[j]
        el = prev_p._p.getnext()
        while el is not None and el is not attach_p._p:
            nxt = el.getnext()
            if el.tag == qn("w:p") and not Paragraph(el, attach_p._parent).text.strip():
                el.getparent().remove(el)
            el = nxt
        insert_empty_before(attach_p)
    if date_idx is not None and sig_idxs:
        date_p = paras[date_idx]
        prev_p = paras[sig_idxs[-1]]
        el = prev_p._p.getnext()
        while el is not None and el is not date_p._p:
            nxt = el.getnext()
            if el.tag == qn("w:p") and not Paragraph(el, date_p._parent).text.strip():
                el.getparent().remove(el)
            el = nxt

    # 4. 逐段格式化
    for i, p in enumerate(paras):
        if p._p.getparent() is None:
            continue
        role = roles.get(i, "body")
        if role == "removed":
            continue
        format_paragraph(
            p,
            role,
            fonts,
            has_signer=bool(signer_all),
            merge_info=merge_info,
        )

    # 5. 表格与图片
    format_tables(doc, fonts, table_size, table_line)
    fit_images(doc)

    # 6. 页码
    add_page_numbers(doc, fonts["page"])

    doc.save(output_path)

    counts = {}
    for role in roles.values():
        if role == "removed":
            continue
        counts[role] = counts.get(role, 0) + 1
    return {
        "output": output_path,
        "title_index": title_idx,
        "counts": counts,
        "substitutions": substitutions,
        "fonts": {
            "title": fonts["title"][0],
            "body": fonts["body"],
            "h1": fonts["h1"],
            "h2": fonts["h2"],
            "page": fonts["page"],
        },
    }


def main(argv=None):
    parser = argparse.ArgumentParser(description="公文格式排版")
    parser.add_argument("input", help="输入 .docx 文件")
    parser.add_argument("output", nargs="?", help="输出 .docx（默认：原名_公文格式.docx）")
    parser.add_argument("--strict-fonts", action="store_true", help="严格使用规范字体名，不做替换")
    parser.add_argument("--title-font", default=None, help="覆盖标题字体名")
    parser.add_argument("--keep-header", action="store_true", help="保留原文档页眉（默认清空）")
    parser.add_argument("--table-size", type=float, default=12.0, help="表格字号（磅），默认 12（小四）")
    parser.add_argument("--table-line", type=float, default=0.0, help="表格行距（磅），默认 0 表示单倍行距")
    parser.add_argument("--json", default=None, help="将排版报告写入 JSON 文件")
    args = parser.parse_args(argv)

    inp = os.path.abspath(args.input)
    if not os.path.exists(inp):
        sys.stderr.write(f"找不到输入文件：{inp}\n")
        return 2
    if inp.lower().endswith(".doc"):
        sys.stderr.write("暂不支持 .doc，请先用 Word 另存为 .docx 再排版。\n")
        return 2
    out = args.output
    if not out:
        stem, _ = os.path.splitext(inp)
        out = stem + "_公文格式.docx"
    out = os.path.abspath(out)
    if out == inp:
        sys.stderr.write("输出文件不能覆盖输入文件。\n")
        return 2

    report = convert(inp, out, args.strict_fonts, args.title_font,
                     keep_header=args.keep_header, table_size=args.table_size,
                     table_line=args.table_line)

    print("公文排版完成：", report["output"])
    if report.get("warning"):
        print("提示：", report["warning"])
    print("识别统计：", json.dumps(report["counts"], ensure_ascii=False))
    if report["substitutions"]:
        print("字体替换：")
        for line in report["substitutions"]:
            print("  -", line)
    else:
        print("字体：严格使用规范字体")
    if args.json:
        with open(args.json, "w", encoding="utf-8") as fh:
            json.dump(report, fh, ensure_ascii=False, indent=2)
        print("排版报告：", os.path.abspath(args.json))
    return 0


if __name__ == "__main__":
    sys.exit(main())
