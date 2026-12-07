#!/usr/bin/env python3
"""生成课程论文 .docx 的工具函数：国标的硬性要求不变，字号用课程论文常用的版式。

结构、编号、插图、表格、数学式、量和单位按 GB/T 7713.2—2022 正文条款；参考文献按 GB/T 7714—2025。
字号不照搬附录 B 的期刊排印字号，改用课程论文常见的版式：正文小四宋体、1.5 倍行距，
章标题四号黑体，摘要、表格、参考文献五号，全文最小 10.5 pt。完整用法见 examples/build_sample.py，最小示例::

    from docx import Document
    import docx_helpers as h

    doc = Document()
    h.reset_counters()
    h.setup_document(doc)
    h.add_front_matter(doc, title="题名", authors=["张三"], affiliations=["某某大学 物理学院，学号 2023012345"],
                       course="课程：大学物理实验　　任课教师：王老师",
                       abstract="……", keywords=["关键词1", "关键词2", "关键词3"])   # 英文部分可选
    h.add_heading(doc, "引言")                         # 自动编号为“0　引言”
    h.add_body(doc, "……见[[fig:curve]]，由[[eq:tau]]可得……[[cite:zhang2020]]。")
    h.add_heading(doc, "实验方法")                     # “1　实验方法”
    h.add_heading(doc, "测量装置", level=2)            # “1.1　测量装置”
    h.add_equation(doc, r"\\tau = RC", key="tau")
    h.add_where(doc, [("τ", "时间常数"), ("R", "电阻"), ("C", "电容")])
    h.add_figure(doc, "curve.png", "电压随时间的变化", key="curve")
    h.add_table(doc, [["t/s", "U/V"], ["0", "0.00"]], caption="原始数据", key="raw")
    h.add_heading(doc, "结论")
    h.add_acknowledgement(doc, "感谢……。")
    h.add_references(doc, [("zhang2020", h.gbt7714("J", ["张三"], "题名", journal="刊名", year=2020,
                                                   volume=3, issue=2, pages="1-5"))])
    h.finalize(doc)
    doc.save("论文题名_姓名.docx")
"""
from __future__ import annotations

import copy
import os
import re
import shutil
import subprocess
import tempfile
import zipfile
from typing import Iterable, Sequence

from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK, WD_LINE_SPACING, WD_TAB_ALIGNMENT
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor, Twips

try:
    from PIL import Image
except ImportError:  # pragma: no cover
    Image = None

# ---------- 课程论文版式的字体字号 ----------
# 角色 -> (中文字体, 字号 pt, 西文是否加粗)。西文一律 Times New Roman；
# 中文为黑体的位置西文用 Times New Roman 加粗，中文黑体本身不加粗。
# 层级关系沿用附录 B（题名 > 章 > 节 ≥ 正文 > 摘要/图表/文献），整体放大一到两级，适合单栏 A4 阅读。
LATIN = "Times New Roman"
ROLES = {
    "title":        ("黑体", 18, True),     # 中文题名 小二黑体
    "subtitle":     ("黑体", 14, True),     # 副题名 四号黑体
    "author":       ("楷体", 12, False),    # 作者姓名 小四楷体
    "affil":        ("宋体", 10.5, False),  # 学院、专业、学号，课程信息 五号宋体
    "abs_label":    ("黑体", 10.5, True),   # “摘要：”“关键词：” 五号黑体
    "abs_text":     ("楷体", 10.5, False),  # 摘要、关键词内容 五号楷体
    "en_title":     ("黑体", 14, True),     # 英文题名 四号 Times New Roman 加粗
    "en_author":    ("宋体", 10.5, False),  # 英文作者 五号
    "en_affil":     ("宋体", 10.5, False),  # 英文单位 五号
    "en_abs_label": ("黑体", 10.5, True),   # “Abstract:”“Key words:” 五号加粗
    "en_abs_text":  ("宋体", 10.5, False),  # 英文摘要、关键词 五号
    "other":        ("宋体", 10.5, False),  # 其他项目（基金项目等）五号宋体
    "h1":           ("黑体", 14, True),     # 章编号和标题 四号黑体
    "h2":           ("黑体", 12, True),     # 节编号和标题 小四黑体（2.1、3.2.1、……各级节）
    "body":         ("宋体", 12, False),    # 正文 小四宋体
    "caption":      ("黑体", 10.5, True),   # 图题、表题 五号黑体
    "table":        ("宋体", 10.5, False),  # 表格内容、表注、图注 五号宋体
    "ack_label":    ("黑体", 14, True),     # “致谢” 四号黑体（与章标题同级，不编号）
    "ack_text":     ("楷体", 12, False),    # 致谢内容 小四楷体
    "ref_label":    ("黑体", 14, True),     # “参考文献” 四号黑体
    "ref_text":     ("宋体", 10.5, False),  # 参考文献内容 五号宋体
    "app_label":    ("黑体", 14, True),     # 附录编号、标题 四号黑体
    "app_text":     ("宋体", 12, False),    # 附录内容 小四宋体
    "code":         ("宋体", 10.5, False),  # 代码 五号，西文 Consolas
    "page":         ("宋体", 10.5, False),  # 页码 五号
}
CODE_FONT = "Consolas"
MIN_PT = 10.5                 # 全文最小五号
BODY_LINE = 1.5               # 正文 1.5 倍行距
FRONT_LINE = 1.25             # 摘要、关键词、参考文献 1.25 倍行距
IDEO_SPACE = "　"         # “空 1 个汉字的间隙”
MAX_FIG_W_CM = 15.0
MAX_FIG_H_CM = 18.0
MIN_DPI = 150

UNNUMBERED_H1 = ("致谢", "致　谢", "参考文献", "参 考 文 献")
_state: dict = {}


def reset_counters():
    """每新建一篇论文前调用一次。"""
    _state.clear()
    _state.update({"num": [], "appendix": None, "图": 0, "表": 0, "式": 0, "bm": 0, "refs": {},
                   "cite_order": [], "cite_bm": {}, "bib_done": False, "omml_cache": {}})


reset_counters()

# ---------- OOXML 子元素顺序 ----------
_ORDERS = {
    "pPr": ["pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr", "widowControl", "numPr",
            "suppressLineNumbers", "pBdr", "shd", "tabs", "suppressAutoHyphens", "kinsoku", "wordWrap",
            "overflowPunct", "topLinePunct", "autoSpaceDE", "autoSpaceDN", "bidi", "adjustRightInd",
            "snapToGrid", "spacing", "ind", "contextualSpacing", "mirrorIndents", "suppressOverlap", "jc",
            "textDirection", "textAlignment", "textboxTightWrap", "outlineLvl", "divId", "cnfStyle", "rPr",
            "sectPr", "pPrChange"],
    "tblPr": ["tblStyle", "tblpPr", "tblOverlap", "bidiVisual", "tblStyleRowBandSize", "tblStyleColBandSize",
              "tblW", "jc", "tblCellSpacing", "tblInd", "tblBorders", "shd", "tblLayout", "tblCellMar",
              "tblLook", "tblCaption", "tblDescription"],
    "tcPr": ["cnfStyle", "tcW", "gridSpan", "hMerge", "vMerge", "tcBorders", "shd", "noWrap", "tcMar",
             "textDirection", "tcFitText", "vAlign", "hideMark"],
    "trPr": ["cnfStyle", "divId", "gridBefore", "gridAfter", "wBefore", "wAfter", "cantSplit", "trHeight",
             "tblHeader", "tblCellSpacing", "jc", "hidden"],
    "tcBorders": ["top", "start", "left", "bottom", "end", "right", "insideH", "insideV", "tl2br", "tr2bl"],
}


def _local(tag: str) -> str:
    return tag.split("}", 1)[1] if "}" in tag else tag


def _place(parent, el):
    """按 schema 顺序把 el 放进 parent；同名旧元素先删掉。"""
    order = _ORDERS[_local(parent.tag)]
    for old in parent.findall(el.tag):
        parent.remove(old)
    idx = order.index(_local(el.tag))
    for child in list(parent):
        cname = _local(child.tag)
        if cname in order and order.index(cname) > idx:
            child.addprevious(el)
            return el
    parent.append(el)
    return el


# ---------- 字体 ----------

def set_run_font(run, cn: str, size_pt: float, latin: str = LATIN, bold: bool | None = None,
                 italic: bool | None = None, superscript: bool = False, subscript: bool = False):
    if size_pt < MIN_PT:
        raise ValueError(f"字号 {size_pt} pt 小于本 skill 的最小字号五号（10.5 pt）")
    run.font.name = latin
    run.font.size = Pt(size_pt)
    rpr = run._element.get_or_add_rPr()
    rf = rpr.find(qn("w:rFonts"))
    if rf is None:
        rf = OxmlElement("w:rFonts")
        rpr.insert(0, rf)
    for k in ("w:ascii", "w:hAnsi", "w:cs"):
        rf.set(qn(k), latin)
    rf.set(qn("w:eastAsia"), cn)
    run.font.bold = bool(bold)
    if italic is not None:
        run.font.italic = italic
    if superscript:
        run.font.superscript = True
    if subscript:
        run.font.subscript = True
    run.font.color.rgb = RGBColor(0, 0, 0)
    return run


_CJK_SEG = re.compile(r"[⺀-鿿　-〿＀-￯“”‘’]+|[^⺀-鿿　-〿＀-￯“”‘’]+")


def add_text(paragraph, text: str, role: str, superscript: bool = False, italic: bool | None = None):
    """按角色写入文字。中文为黑体的角色，西文、数字部分单独成 run 并加粗（中文黑体本身不加粗）。"""
    cn, size, latin_bold = ROLES[role]
    runs = []
    if not latin_bold:
        runs.append(set_run_font(paragraph.add_run(text), cn, size, italic=italic, superscript=superscript))
        return runs
    for seg in _CJK_SEG.findall(text):
        is_cjk = bool(re.match(r"[⺀-鿿　-〿＀-￯“”‘’]", seg))
        runs.append(set_run_font(paragraph.add_run(seg), cn, size, bold=not is_cjk, italic=italic,
                                 superscript=superscript))
    return runs


def _style_fonts(style, cn: str, size_pt: float, bold: bool = False):
    style.font.name = LATIN
    style.font.size = Pt(size_pt)
    style.font.bold = bold
    style.font.italic = False
    style.font.color.rgb = RGBColor(0, 0, 0)
    rpr = style.element.get_or_add_rPr()
    rf = rpr.find(qn("w:rFonts"))
    if rf is None:
        rf = OxmlElement("w:rFonts")
        rpr.insert(0, rf)
    for k in ("w:ascii", "w:hAnsi", "w:cs"):
        rf.set(qn(k), LATIN)
    rf.set(qn("w:eastAsia"), cn)
    for k in ("w:asciiTheme", "w:hAnsiTheme", "w:eastAsiaTheme", "w:cstheme"):
        if rf.get(qn(k)) is not None:
            del rf.attrib[qn(k)]


def _indent_chars(paragraph, first_chars: float = 0, hanging_twips: int | None = None,
                  size_pt: float | None = None):
    """缩进按字符写（firstLineChars），同时写等值的 firstLine 磅值：Word 认字符单位，
    WPS、预览器和部分转换工具只认 firstLine，两个都写才处处一致。"""
    ppr = paragraph._p.get_or_add_pPr()
    ind = OxmlElement("w:ind")
    if hanging_twips:
        ind.set(qn("w:left"), str(hanging_twips))
        ind.set(qn("w:leftChars"), "0")
        ind.set(qn("w:hanging"), str(hanging_twips))
        ind.set(qn("w:hangingChars"), "200")
    elif first_chars:
        size = size_pt or ROLES["body"][1]
        ind.set(qn("w:firstLine"), str(int(round(first_chars * size * 20))))
        ind.set(qn("w:firstLineChars"), str(int(first_chars * 100)))
    else:
        ind.set(qn("w:firstLine"), "0")
        ind.set(qn("w:firstLineChars"), "0")
    _place(ppr, ind)


def _para(doc, align=WD_ALIGN_PARAGRAPH.JUSTIFY, first_chars: float = 0, line=None, before=0, after=0,
          size_pt: float | None = None):
    p = doc.add_paragraph()
    p.alignment = align
    pf = p.paragraph_format
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)
    if line is None:
        pf.line_spacing_rule = WD_LINE_SPACING.SINGLE
    else:
        pf.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
        pf.line_spacing = line
    _indent_chars(p, first_chars, size_pt=size_pt)
    return p


# ---------- 文档级设置 ----------

def setup_document(doc, margins_cm: float = 2.5):
    """A4 纵向、四边 2.5 cm；Normal 为小四宋体、1.5 倍行距；章标题四号黑体，节标题小四黑体。"""
    for s in doc.sections:
        s.page_width, s.page_height = Cm(21.0), Cm(29.7)
        s.left_margin = s.right_margin = s.top_margin = s.bottom_margin = Cm(margins_cm)
        s.gutter = Cm(0)
    normal = doc.styles["Normal"]
    _style_fonts(normal, *ROLES["body"][:2])
    pf = normal.paragraph_format
    pf.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
    pf.line_spacing = BODY_LINE
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    pf.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    for level in (1, 2, 3, 4):
        try:
            st = doc.styles[f"Heading {level}"]
        except KeyError:
            continue
        role = "h1" if level == 1 else "h2"
        _style_fonts(st, *ROLES[role][:2])
        hp = st.paragraph_format
        hp.alignment = WD_ALIGN_PARAGRAPH.LEFT
        hp.keep_with_next = True
        hp.space_before = Pt(12 if level == 1 else 6)
        hp.space_after = Pt(6 if level == 1 else 3)
        hp.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
        hp.line_spacing = BODY_LINE
        hp.first_line_indent = Cm(0)
    return doc


def text_width_cm(doc) -> float:
    s = doc.sections[0]
    return (s.page_width - s.left_margin - s.right_margin) / 360000


# ---------- 前置部分（4.2） ----------

def _center_line(doc, text, role, before=0, after=0):
    p = _para(doc, WD_ALIGN_PARAGRAPH.CENTER, before=before, after=after)
    add_text(p, text, role)
    return p


def _authors_line(doc, authors, role):
    """authors: ["张三", "李四"] 或 [("张三", "1"), ("李四", "1,2")]（第二项为单位序号，排成上标）。"""
    p = _para(doc, WD_ALIGN_PARAGRAPH.CENTER, before=6, after=2)
    sep = "，" if role == "author" else ", "
    for i, a in enumerate(authors):
        if i:
            add_text(p, sep, role)
        name, mark = (a, None) if isinstance(a, str) else a
        add_text(p, name, role)
        if mark:
            add_text(p, str(mark), role, superscript=True)
    return p


def _affil_line(doc, affiliations, role):
    if len(affiliations) == 1:
        text = affiliations[0]
    else:
        joiner = "；" if role == "affil" else "; "
        text = joiner.join(f"{i}. {a}" for i, a in enumerate(affiliations, 1))
    text = f"（{text}）" if role == "affil" else f"({text})"
    return _center_line(doc, text, role, after=8)


def _label_para(doc, label, text, label_role, text_role, first_chars=2, after=0):
    p = _para(doc, WD_ALIGN_PARAGRAPH.JUSTIFY, first_chars=first_chars, after=after, size_pt=ROLES[text_role][1],
              line=FRONT_LINE)
    add_text(p, label, label_role)
    add_text(p, text, text_role)
    return p


def add_front_matter(doc, *, title: str, authors, affiliations, abstract: str, keywords: Sequence[str],
                     en_title: str | None = None, en_authors=None, en_affiliations=None,
                     en_abstract: str | None = None, en_keywords: Sequence[str] | None = None,
                     subtitle: str | None = None, en_subtitle: str | None = None,
                     fund: str | None = None, clc: str | None = None, received: str | None = None,
                     en_position: str = "front", course: str | None = None):
    """题名、作者信息、课程信息、摘要、关键词、其他项目；英文题名、作者、单位、摘要、关键词可选。

    题名一般不超过 25 字（4.2.1）；关键词 3～8 个（4.2.4）；摘要不含图、表、式、文献的编号（4.2.3）。
    affiliations 写学院、专业、学号，如“某某大学 物理学院 物理学专业，学号 2023012345”。
    course 课程信息，单独一行居中，如“课程：大学物理实验　　任课教师：王老师”。
    英文部分是标准里的“宜”，课程论文按课程要求决定：给了 en_title 才排；
    en_position="end" 时由 add_english_block 放到正文之后。
    """
    if not 3 <= len(keywords) <= 8:
        raise ValueError(f"关键词应为 3～8 个，现在是 {len(keywords)} 个")
    bad = re.findall(r"[图表]\s*\d|式\s*[（(]\d|\[\d", abstract)
    if bad:
        raise ValueError(f"摘要里不应出现图、表、式、文献的编号：{bad}")
    _center_line(doc, title, "title", after=0 if subtitle else 4)
    if subtitle:
        _center_line(doc, "——" + subtitle, "subtitle", after=4)
    _authors_line(doc, authors, "author")
    ap = _affil_line(doc, affiliations, "affil")
    if course:
        ap.paragraph_format.space_after = Pt(2)
        _center_line(doc, course.strip(), "affil", after=8)
    _label_para(doc, "摘要：", abstract.strip(), "abs_label", "abs_text")
    _label_para(doc, "关键词：", "；".join(k.strip() for k in keywords), "abs_label", "abs_text")
    others = []
    if clc:
        others.append(("中图分类号：", clc))
    if fund:
        others.append(("基金项目：", fund))
    if received:
        others.append(("收稿日期：", received))
    for label, text in others:
        p = _para(doc, WD_ALIGN_PARAGRAPH.LEFT, first_chars=2, size_pt=ROLES["other"][1])
        add_text(p, label + text, "other")
    _state["english"] = dict(title=en_title, authors=en_authors, affiliations=en_affiliations,
                             abstract=en_abstract, keywords=en_keywords, subtitle=en_subtitle)
    if en_title and en_position == "front":
        add_english_block(doc)
    gap = _para(doc, after=6)
    return gap


def add_english_block(doc):
    """英文题名、作者、单位、Abstract、Key words（4.2.3：外文摘要可置于中文摘要之后，也可置于正文部分之后）。"""
    e = _state.get("english") or {}
    if not e.get("title"):
        return None
    if e.get("keywords") and not 3 <= len(e["keywords"]) <= 8:
        raise ValueError("英文关键词应为 3～8 个，并与中文关键词对应")
    _center_line(doc, e["title"], "en_title", before=10, after=0 if e.get("subtitle") else 4)
    if e.get("subtitle"):
        _center_line(doc, "—" + e["subtitle"], "en_title", after=4)
    if e.get("authors"):
        _authors_line(doc, e["authors"], "en_author")
    if e.get("affiliations"):
        _affil_line(doc, e["affiliations"], "en_affil")
    if e.get("abstract"):
        _label_para(doc, "Abstract: ", e["abstract"].strip(), "en_abs_label", "en_abs_text", first_chars=0)
    if e.get("keywords"):
        _label_para(doc, "Key words: ", "; ".join(k.strip() for k in e["keywords"]), "en_abs_label",
                    "en_abs_text", first_chars=0)
    return True


# ---------- 章节（5.2.2） ----------

def set_outline_level(paragraph, level: int):
    ppr = paragraph._p.get_or_add_pPr()
    el = OxmlElement("w:outlineLvl")
    el.set(qn("w:val"), str(max(0, min(8, level - 1))))
    _place(ppr, el)


def add_heading(doc, title: str, level: int = 1, number: str | None = None):
    """章节标题，自动编号：引言为“0”，章为 1、2……，节为 2.1、3.2.1……；编号顶格，后空 1 个汉字接标题。

    最多 4 级（5.2.2）；标题末尾不加标点；章节标题一般不超过 15 字（check_docx 会提示）。
    “致谢”“参考文献”不编号。附录用 add_appendix。
    """
    if not 1 <= level <= 4:
        raise ValueError("章节一般不宜超过 4 级")
    title = title.strip()
    if re.search(r"[。，、；：！？.,;:!?]$", title):
        raise ValueError(f"标题末尾不加标点：{title}")
    nums = _state["num"]
    unnumbered = level == 1 and title.replace(" ", "").replace("　", "") in ("致谢", "参考文献")
    if number is None and not unnumbered:
        if level == 1:
            if title in ("引言", "前言") and not nums:
                nums[:] = [0]
            else:
                nums[:] = [(nums[0] + 1) if nums else 1]
        else:
            if len(nums) < level - 1:
                raise ValueError(f"标题跳级：{title} 前面没有第 {level - 1} 级标题")
            del nums[level:]
            if len(nums) == level:
                nums[level - 1] += 1
            else:
                nums.append(1)
        number = ".".join(str(n) for n in nums)
    elif number is not None:
        nums[:] = [int(x) for x in number.split(".")]
    p = doc.add_heading(level=level)
    p.paragraph_format.first_line_indent = Cm(0)
    _indent_chars(p, 0)
    role = "ref_label" if title.startswith("参考文献") else ("ack_label" if title.startswith("致") else
                                                          ("h1" if level == 1 else "h2"))
    text = title if unnumbered else f"{number}{IDEO_SPACE}{title}"
    add_text(p, text, role)
    set_outline_level(p, level)
    return p


def add_appendix(doc, title: str, letter: str | None = None, new_page: bool = False):
    """附录：“附录A”与附录标题各占 1 行居中（5.2.5；排法参照 GB/T 7713.1—2025 6.8）。
    附录内的图、表、式编为 图A.1、表A.1、式(A.1)。
    默认接着前文排，不另起一页（GB/T 7713.2 没有要求，另起页是学位论文的排法）；
    只有模板或用户明确要求时才传 new_page=True。"""
    letter = letter or chr(ord("A") + (ord(_state["appendix"]) - ord("A") + 1 if _state["appendix"] else 0))
    _state["appendix"] = letter
    _state["图"] = _state["表"] = _state["式"] = 0
    if new_page:
        doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)
    p = doc.add_heading(level=1)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _indent_chars(p, 0)
    add_text(p, f"附录{letter}", "app_label")
    p.add_run().add_break(WD_BREAK.LINE)
    add_text(p, title.strip(), "app_label")
    set_outline_level(p, 1)
    return p


# ---------- 正文 ----------

_MARK_RE = re.compile(r"\[\[(fig|tab|eq|cite|cite-text|var|math):(.+?)\]\](?!\])")


def add_body(doc, text: str, first_chars: float = 2):
    r"""正文段落（小四宋体，1.5 倍行距，首行缩进 2 字符）。可写交叉引用标记：
    [[fig:key]] → 图1；[[tab:key]] → 表1；[[eq:key]] → 式(1)；
    [[cite:a,b]] → 上标 [1,2]；[[cite-text:a]] → 不上标的 [1]（“文献[1]指出”）；
    [[var:z]] → 斜体的量符号 z（GB/T 3102.11：变量、量的符号排斜体）；[[var:U_0]] → U 斜体、下标 0 正体；
    [[math:LaTeX]] → 行内 Word 公式（pandoc 把 LaTeX 转成 OMML），如 [[math:\zeta = R_\Sigma / R_{\mathrm{cr}} \approx 0.79]]。
    带等号、上下标、分式、希腊字母的式子一律用 [[math:…]]，不要用普通文字拼。"""
    role = "app_text" if _state["appendix"] else "body"
    p = _para(doc, WD_ALIGN_PARAGRAPH.JUSTIFY, first_chars=first_chars, line=BODY_LINE, size_pt=ROLES[role][1])
    pos = 0
    for m in _MARK_RE.finditer(text):
        if m.start() > pos:
            add_text(p, text[pos:m.start()], role)
        kind, val = m.group(1), m.group(2).strip()
        if kind == "math":
            p._p.append(latex_to_omml(m.group(2).strip()))
        elif kind == "var":
            main, _, sub = m.group(2).partition("_")
            add_text(p, main, role, italic=True)
            if sub:
                set_run_font(p.add_run(sub), ROLES[role][0], ROLES[role][1], italic=False, subscript=True)
        elif kind in ("fig", "tab"):
            add_ref(p, kind, val)
        elif kind == "eq":
            add_text(p, "式", role)
            add_ref(p, "eq", val)
        else:
            add_cite(p, [k.strip() for k in re.split(r"[,，]", val) if k.strip()], superscript=(kind == "cite"))
        pos = m.end()
    if pos < len(text):
        add_text(p, text[pos:], role)
    return p


def add_items(doc, items: Sequence[str], style: str = "1)"):
    """列项说明（5.2.3）：编号 1) 2)、(1) (2) 或 a) b)。公式已用 (1) 编号时不要用 (1) 形式。"""
    out = []
    for i, it in enumerate(items, 1):
        mark = {"1)": f"{i})", "(1)": f"({i})", "a)": f"{chr(96 + i)})", "(a)": f"({chr(96 + i)})"}[style]
        out.append(add_body(doc, f"{mark} {it}"))
    return out


# ---------- 域、书签、题注与交叉引用（5.2.4） ----------

def _append_field(paragraph, instr: str, result: str, role: str, superscript: bool = False, bold=None):
    cn, size, latin_bold = ROLES[role]
    b = latin_bold if bold is None else bold

    def run():
        return set_run_font(paragraph.add_run(), cn, size, bold=b, superscript=superscript)

    r = run()
    fc = OxmlElement("w:fldChar")
    fc.set(qn("w:fldCharType"), "begin")
    r._element.append(fc)
    r = run()
    it = OxmlElement("w:instrText")
    it.set(qn("xml:space"), "preserve")
    it.text = instr
    r._element.append(it)
    r = run()
    fc = OxmlElement("w:fldChar")
    fc.set(qn("w:fldCharType"), "separate")
    r._element.append(fc)
    res = run()
    res.text = result
    r = run()
    fc = OxmlElement("w:fldChar")
    fc.set(qn("w:fldCharType"), "end")
    r._element.append(fc)
    return res


def _bookmark_start(paragraph, name: str) -> int:
    _state["bm"] += 1
    el = OxmlElement("w:bookmarkStart")
    el.set(qn("w:id"), str(_state["bm"]))
    el.set(qn("w:name"), name)
    paragraph._p.append(el)
    return _state["bm"]


def _bookmark_end(paragraph, bm_id: int):
    el = OxmlElement("w:bookmarkEnd")
    el.set(qn("w:id"), str(bm_id))
    paragraph._p.append(el)


def _new_bm_name() -> str:
    return "_Ref%09d" % (100000000 + _state["bm"] + len(_state["refs"]) + 1)


def add_caption(doc, kind: str, text: str, key: str | None = None):
    """图题/表题：“图1　图题”，编号与题名空 1 个汉字，五号黑体居中。编号为 SEQ 域，全文连续；
    附录内为“图A.1”。“图1”包在书签里，正文用 REF 域引用。"""
    text = text.strip().rstrip("。.")
    _state[kind] += 1
    n = _state[kind]
    app = _state["appendix"]
    label = f"{kind}{app}.{n}" if app else f"{kind}{n}"
    p = _para(doc, WD_ALIGN_PARAGRAPH.CENTER, before=3 if kind == "图" else 6, after=6 if kind == "图" else 3)
    bm = _new_bm_name()
    bid = _bookmark_start(p, bm)
    add_text(p, kind, "caption")
    if app:
        add_text(p, f"{app}.", "caption")
        _append_field(p, f" SEQ {kind}{app} \\* ARABIC ", str(n), "caption")
    else:
        _append_field(p, f" SEQ {kind} \\* ARABIC ", str(n), "caption")
    _bookmark_end(p, bid)
    add_text(p, IDEO_SPACE + text, "caption")
    _state["refs"][f"{'fig' if kind == '图' else 'tab'}:{key or bm}"] = (bm, label)
    return p, label


def add_ref(paragraph, kind: str, key: str):
    """对图、表、式的交叉引用（REF 域）。kind：fig / tab / eq。"""
    role = "app_text" if _state["appendix"] else "body"
    k = f"{kind}:{key}"
    bm, label = _state["refs"].get(k, (f"__pending__{k}", f"[[{k}]]"))
    return _append_field(paragraph, f" REF {bm} \\h ", label, role, bold=False)


# ---------- 插图（5.4） ----------

def image_pixels(path: str):
    if Image is None:
        return None
    try:
        with Image.open(path) as im:
            return im.size
    except Exception:
        return None


def fit_size(px_w, px_h, max_w_cm=MAX_FIG_W_CM, max_h_cm=MAX_FIG_H_CM, min_dpi=MIN_DPI, target_w_cm=None):
    ratio = px_h / px_w
    w = min(target_w_cm or max_w_cm, max_w_cm)
    dpi_cap = px_w / min_dpi * 2.54 if min_dpi else w
    if dpi_cap < w:
        w = dpi_cap
    h = w * ratio
    if h > max_h_cm:
        h, w = max_h_cm, max_h_cm / ratio
    return round(w, 2), round(h, 2)


def add_figure(doc, image_path: str, caption: str, width_cm: float | None = None, key: str | None = None,
               note: str | None = None):
    """插图居中，图编号与图题居中置于图下方（5.4.3）；note 为图注（五号宋体，自动加“注：”，末尾加“。”）。
    插图宜紧置于首次提及该图编号的正文之后（5.4.5）。"""
    px = image_pixels(image_path)
    w, h = fit_size(px[0], px[1], target_w_cm=width_cm) if px else (min(width_cm or MAX_FIG_W_CM, MAX_FIG_W_CM), None)
    p = _para(doc, WD_ALIGN_PARAGRAPH.CENTER, before=6)
    p.paragraph_format.keep_with_next = True
    run = p.add_run()
    run.add_picture(image_path, width=Cm(w), height=Cm(h) if h else None)
    cap, label = add_caption(doc, "图", caption, key=key)
    if note:
        cap.paragraph_format.keep_with_next = True
        cap.paragraph_format.space_after = Pt(0)
        _note(doc, note if note.startswith("注") else "注：" + note, after=6)
    return p, label


def add_subfigures(doc, image_paths: Sequence[str], sub_titles: Sequence[str], caption: str,
                   total_w_cm: float = 15.0, key: str | None = None):
    """分图：无边框排版表，每格一张图，下方“(a) 分图题”；整体共用一个图编号和图题。"""
    n = len(image_paths)
    each = (total_w_cm - 0.3 * (n - 1)) / n
    table = doc.add_table(rows=2, cols=n)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    _plain_table_style(doc, table)
    _set_tbl_borders(table, top=0, bottom=0)
    for edge in ("top", "bottom"):
        table._tbl.tblPr.find(qn("w:tblBorders")).find(qn(f"w:{edge}")).set(qn("w:val"), "nil")
    for i, path in enumerate(image_paths):
        cell_p = table.cell(0, i).paragraphs[0]
        cell_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        px = image_pixels(path)
        w, h = fit_size(px[0], px[1], each, target_w_cm=each) if px else (each, None)
        cell_p.add_run().add_picture(path, width=Cm(w), height=Cm(h) if h else None)
        lab = table.cell(1, i).paragraphs[0]
        lab.alignment = WD_ALIGN_PARAGRAPH.CENTER
        add_text(lab, f"({chr(97 + i)}) {sub_titles[i]}" if i < len(sub_titles) else f"({chr(97 + i)})", "table")
    return table, add_caption(doc, "图", caption, key=key)[1]


def _note(doc, text: str, after: float = 6):
    text = text.strip()
    if not text.endswith("。"):
        text += "。"
    p = _para(doc, WD_ALIGN_PARAGRAPH.LEFT, first_chars=0, after=after)
    add_text(p, text, "table")
    return p


# ---------- 表格（5.5，三线表） ----------

RULE_THICK, RULE_MID, RULE_THIN = 12, 6, 4      # 1.5 / 0.75 / 0.5 磅
CHAR_CM = 0.37                                  # 五号汉字约 0.37 cm
CELL_PAD_LR_CM, CELL_PAD_TB_CM = 0.19, 0.08
MIN_COL_CM = 1.6
LONG_TEXT_CHARS = 12
FORBIDDEN_CELL = {"同上", "同左", "〃", "同前"}


def _display_len(text: str) -> float:
    return sum(1.0 if ord(c) > 0x2E80 else 0.55 for c in text)


def _border_el(tag, val="single", sz=0):
    el = OxmlElement(tag)
    el.set(qn("w:val"), val)
    if val not in ("nil", "none"):
        el.set(qn("w:sz"), str(sz))
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), "000000")
    return el


def _plain_table_style(doc, table):
    """“普通表格”样式、关闭条件格式、无单元格间距，避免模板默认表格样式加线成双线。"""
    tblpr = table._tbl.tblPr
    try:
        table.style = doc.styles["Normal Table"]
    except KeyError:
        for old in tblpr.findall(qn("w:tblStyle")):
            tblpr.remove(old)
    look = OxmlElement("w:tblLook")
    look.set(qn("w:val"), "0000")
    for k in ("firstRow", "lastRow", "firstColumn", "lastColumn"):
        look.set(qn(f"w:{k}"), "0")
    look.set(qn("w:noHBand"), "1")
    look.set(qn("w:noVBand"), "1")
    _place(tblpr, look)
    for cs in tblpr.findall(qn("w:tblCellSpacing")):
        tblpr.remove(cs)


def _set_tbl_borders(table, top=RULE_THICK, bottom=RULE_THICK):
    b = OxmlElement("w:tblBorders")
    b.append(_border_el("w:top", "single", top))
    b.append(_border_el("w:left", "nil"))
    b.append(_border_el("w:bottom", "single", bottom))
    b.append(_border_el("w:right", "nil"))
    b.append(_border_el("w:insideH", "nil"))
    b.append(_border_el("w:insideV", "nil"))
    _place(table._tbl.tblPr, b)


def _set_cell_border(cell, edge, sz):
    tcpr = cell._tc.get_or_add_tcPr()
    borders = tcpr.find(qn("w:tcBorders"))
    if borders is None:
        borders = _place(tcpr, OxmlElement("w:tcBorders"))
    _place(borders, _border_el(f"w:{edge}", "single", sz))


def _set_cell_margins(table):
    mar = OxmlElement("w:tblCellMar")
    for edge, cm in (("top", CELL_PAD_TB_CM), ("left", CELL_PAD_LR_CM), ("bottom", CELL_PAD_TB_CM),
                     ("right", CELL_PAD_LR_CM)):
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:w"), str(int(round(cm * 567))))
        el.set(qn("w:type"), "dxa")
        mar.append(el)
    _place(table._tbl.tblPr, mar)


def _set_table_width(table, widths_cm):
    tblpr = table._tbl.tblPr
    tw = OxmlElement("w:tblW")
    tw.set(qn("w:w"), str(int(round(sum(widths_cm) * 567))))
    tw.set(qn("w:type"), "dxa")
    _place(tblpr, tw)
    lay = OxmlElement("w:tblLayout")
    lay.set(qn("w:type"), "fixed")
    _place(tblpr, lay)
    for gc, w in zip(table._tbl.tblGrid.findall(qn("w:gridCol")), widths_cm):
        gc.set(qn("w:w"), str(int(round(w * 567))))
    for row in table.rows:
        for j, cell in enumerate(row.cells):
            if j < len(widths_cm):
                cell.width = Cm(widths_cm[j])


def auto_col_widths(rows, text_w_cm, n_cols):
    """按每列最长内容分配列宽；总宽在正文宽 60%～100% 之间。"""
    longest = [0.0] * n_cols
    for row in rows:
        for j in range(n_cols):
            longest[j] = max(longest[j], _display_len(str(row[j]) if j < len(row) else ""))
    raw = [min(max(x, 2.0), 22.0) * CHAR_CM + 2 * CELL_PAD_LR_CM + 0.3 for x in longest]
    natural = sum(raw)
    target = text_w_cm if (n_cols >= 5 or max(longest) > 22) else min(max(natural, 0.6 * text_w_cm), text_w_cm)
    widths = [w * target / natural for w in raw]
    for _ in range(5):
        short = [i for i, w in enumerate(widths) if w < MIN_COL_CM]
        if not short:
            break
        deficit = sum(MIN_COL_CM - widths[i] for i in short)
        for i in short:
            widths[i] = MIN_COL_CM
        donors = [i for i, w in enumerate(widths) if w > MIN_COL_CM and i not in short]
        pool = sum(widths[i] - MIN_COL_CM for i in donors)
        if pool <= 0:
            break
        for i in donors:
            widths[i] -= deficit * (widths[i] - MIN_COL_CM) / pool
    return [round(w, 2) for w in widths]


def _looks_numeric(text: str) -> bool:
    t = text.replace(",", "").replace("%", "").replace("−", "-").replace(" ", "").strip()
    try:
        float(t)
        return True
    except ValueError:
        return False


def _fill_cell(cell, text, align):
    from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT
    cell.text = ""
    para = cell.paragraphs[0]
    if text:
        add_text(para, text, "table")
    pf = para.paragraph_format
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    pf.line_spacing_rule = WD_LINE_SPACING.SINGLE
    _indent_chars(para, 0)
    para.alignment = align
    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER


def add_table(doc, rows: Sequence[Sequence[str]], caption: str, key: str | None = None,
              unit: str | None = None, note: str | None = None, group_header=None, total_row: bool = False,
              col_widths_cm=None, center_cols: Iterable[int] | None = None, left_cols: Iterable[int] | None = None):
    """三线表（5.5）。表编号与表题置于顶线上方居中（五号黑体）；表内容、表注五号宋体。

    rows 第一行为表头，栏目写成“量的符号或名称/单位符号”，如“t/s”“质量定压热容/[J/(kg·K)]”。
    unit       全表单位相同时，标在表格右上方：“单位：mm”。
    note       表注，置于表下，末尾自动加“。”。
    空单元格保持空白：空白=无此项或未测量，“—”=测量过而未发现，“0”=实测结果为零（5.5.4），不要混用。
    不允许“同上”“同左”；表头不用斜线。
    """
    for r in rows:
        for c in r:
            if str(c).strip() in FORBIDDEN_CELL:
                raise ValueError(f"表格中不应用“{c}”代替重复内容，应重复写出或用通栏（5.5.4）")
    cap, label = add_caption(doc, "表", caption, key=key)
    cap.paragraph_format.keep_with_next = True
    if unit:
        up = _para(doc, WD_ALIGN_PARAGRAPH.RIGHT)
        up.paragraph_format.keep_with_next = True
        add_text(up, f"单位：{unit}", "table")
    n_cols = max(len(r) for r in rows)
    if group_header and sum(s for _, s in group_header) != n_cols:
        raise ValueError("group_header 的跨列数之和必须等于列数")
    n_head = 2 if group_header else 1
    n_rows = len(rows) + (1 if group_header else 0)
    table = doc.add_table(rows=n_rows, cols=n_cols)
    _plain_table_style(doc, table)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    widths = list(col_widths_cm) if col_widths_cm else auto_col_widths(rows, text_width_cm(doc), n_cols)
    center_cols, left_cols = set(center_cols or []), set(left_cols or [])
    long_cols = {j for j in range(n_cols)
                 if any(_display_len(str(r[j]) if j < len(r) else "") > LONG_TEXT_CHARS for r in rows[1:])}
    off = 1 if group_header else 0
    for i, row in enumerate(rows):
        for j in range(n_cols):
            text = str(row[j]).strip() if j < len(row) else ""
            if i == 0 or j in center_cols:
                align = WD_ALIGN_PARAGRAPH.CENTER
            elif j in left_cols or (j in long_cols and not _looks_numeric(text)):
                align = WD_ALIGN_PARAGRAPH.LEFT
            else:
                align = WD_ALIGN_PARAGRAPH.CENTER
            _fill_cell(table.cell(i + off, j), text, align)
    if group_header:
        j = 0
        for label_g, span in group_header:
            top = table.cell(0, j)
            if label_g:
                merged = top.merge(table.cell(0, j + span - 1)) if span > 1 else top
                _fill_cell(merged, label_g, WD_ALIGN_PARAGRAPH.CENTER)
                for k in range(j, j + span):
                    _set_cell_border(table.cell(0, k), "bottom", RULE_THIN)
            else:
                merged = top.merge(table.cell(1, j))
                _fill_cell(merged, str(rows[0][j]), WD_ALIGN_PARAGRAPH.CENTER)
            j += span
    _set_tbl_borders(table)
    for j in range(n_cols):
        _set_cell_border(table.cell(n_head - 1, j), "bottom", RULE_MID)
    if total_row and len(rows) >= 3:
        for j in range(n_cols):
            _set_cell_border(table.cell(n_rows - 1, j), "top", RULE_THIN)
    _set_cell_margins(table)
    _set_table_width(table, widths)
    for ri, row in enumerate(table.rows):
        trpr = row._tr.get_or_add_trPr()
        cs = OxmlElement("w:cantSplit")
        cs.set(qn("w:val"), "true")
        _place(trpr, cs)
        if ri < n_head:
            th = OxmlElement("w:tblHeader")
            th.set(qn("w:val"), "true")
            _place(trpr, th)
        # 整表不拆、表注跟着表：放不下时由 finalize 的分页处理拆成“表×（续）”或挪正文填空
        if ri < n_rows - 1 or note:
            for c in row.cells:
                for para in c.paragraphs:
                    para.paragraph_format.keep_with_next = True
    if note:
        _note(doc, note if note.startswith("注") else "注：" + note, after=6)
    else:
        sp = _para(doc)
        sp.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
        sp.paragraph_format.line_spacing = Pt(6)
    return table, label


# ---------- 数学式（5.7） ----------

M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"


def latex_to_omml(latex: str):
    """用 pandoc 把 LaTeX 转成 Word 可编辑公式（OMML）。需要本机装有 pandoc。"""
    bad = [c for c in latex if c in "\t\a\b\f\v\r" or ord(c) < 32 and c != "\n"]
    if bad:
        raise ValueError("LaTeX 里有控制字符 %r，多半是 Python 字符串没加 r 前缀（\\tau 变成了制表符、"
                         "\\approx 变成了响铃符）。写成 r\"…\"：%r" % (bad, latex))
    cache = _state["omml_cache"]
    if latex in cache:
        return copy.deepcopy(cache[latex])
    if not shutil.which("pandoc"):
        raise RuntimeError("没有找到 pandoc，无法生成可编辑公式；请安装 pandoc（brew install pandoc）")
    with tempfile.TemporaryDirectory() as d:
        src, out = os.path.join(d, "eq.md"), os.path.join(d, "eq.docx")
        with open(src, "w", encoding="utf-8") as f:
            f.write(f"$${latex}$$\n")
        subprocess.run(["pandoc", src, "-o", out], check=True, capture_output=True)
        with zipfile.ZipFile(out) as z:
            xml = z.read("word/document.xml")
    root = parse_xml(xml)
    om = root.find(f".//{{{M_NS}}}oMath")
    if om is None:
        raise ValueError(f"pandoc 没能把公式转成 OMML：{latex}")
    cache[latex] = om
    return copy.deepcopy(om)


def add_equation(doc, latex: str, key: str | None = None, numbered: bool = True):
    """居中排的数学式，式编号“(1)”标注于该行最右端（5.7.4）。全文连续编号，附录内为 (A.1)。
    正文用 [[eq:key]] 引用，显示为“式(1)”。"""
    width = text_width_cm(doc)
    p = _para(doc, WD_ALIGN_PARAGRAPH.LEFT, before=3, after=3)
    tabs = p.paragraph_format.tab_stops
    tabs.add_tab_stop(Cm(width / 2), WD_TAB_ALIGNMENT.CENTER)
    tabs.add_tab_stop(Cm(width), WD_TAB_ALIGNMENT.RIGHT)
    add_text(p, "\t", "body")
    p._p.append(latex_to_omml(latex))
    if numbered:
        add_text(p, "\t", "body")
        _state["式"] += 1
        n = _state["式"]
        app = _state["appendix"]
        label = f"({app}.{n})" if app else f"({n})"
        bm = _new_bm_name()
        bid = _bookmark_start(p, bm)
        add_text(p, "(", "body")
        if app:
            add_text(p, f"{app}.", "body")
            _append_field(p, f" SEQ 式{app} \\* ARABIC ", str(n), "body")
        else:
            _append_field(p, " SEQ 式 \\* ARABIC ", str(n), "body")
        add_text(p, ")", "body")
        _bookmark_end(p, bid)
        _state["refs"][f"eq:{key or bm}"] = (bm, label)
        return p, label
    return p, None


def _symbol_latex(sym: str) -> str:
    r"""“U_0”“R_in”“τ'” → LaTeX：主符号照写（排斜体），下标排正体（\mathrm）。已是 LaTeX（含 \ 或 {）的原样返回。"""
    if "\\" in sym or "{" in sym:
        return sym
    main, _, sub = sym.partition("_")
    return f"{main}_{{\\mathrm{{{sub}}}}}" if sub else main


def add_where(doc, symbols: Sequence[tuple[str, str]]):
    """数学式下方的符号说明（5.7.2）：“式中：v 为……，l 为……。”
    符号用 Word 公式（与式子里的字体一致）：主符号斜体，“v_0”“R_in”的下标正体；也可以直接给 LaTeX，如 r"\bar{v}"。"""
    p = _para(doc, WD_ALIGN_PARAGRAPH.JUSTIFY, first_chars=2, line=BODY_LINE)
    add_text(p, "式中：", "body")
    for i, (sym, desc) in enumerate(symbols):
        if i:
            add_text(p, "，", "body")
        p._p.append(latex_to_omml(_symbol_latex(sym.strip())))
        add_text(p, f" 为{desc.rstrip('。；，')}", "body")
    add_text(p, "。", "body")
    return p


# ---------- 代码 ----------

def add_code(doc, code: str, max_line: int = 96):
    """代码块：Consolas 五号、浅灰底纹、保留缩进。"""
    out = []
    lines = []
    for raw in code.rstrip("\n").split("\n"):
        line = raw.replace("\t", "    ")
        while len(line) > max_line:
            lines.append(line[:max_line] + " ↩")
            line = "    " + line[max_line:]
        lines.append(line)
    for line in lines:
        p = _para(doc, WD_ALIGN_PARAGRAPH.LEFT)
        set_run_font(p.add_run(line or " "), ROLES["code"][0], ROLES["code"][1], latin=CODE_FONT)
        p.paragraph_format.keep_with_next = True
        shd = OxmlElement("w:shd")
        shd.set(qn("w:val"), "clear")
        shd.set(qn("w:color"), "auto")
        shd.set(qn("w:fill"), "F5F5F5")
        _place(p._p.get_or_add_pPr(), shd)
        out.append(p)
    if out:
        out[-1].paragraph_format.keep_with_next = False
        out[-1].paragraph_format.space_after = Pt(6)
    return out


# ---------- 注释（5.8） ----------

def add_footnote_text(paragraph, marker: str):
    """注释宜用文中编号加脚注（5.8）。python-docx 不支持真脚注，这里只插入上标圈码；
    脚注内容请在 Word 里用“引用 → 插入脚注”补全，或改写进正文。"""
    return add_text(paragraph, marker, "body", superscript=True)


# ---------- 致谢、参考文献 ----------

def add_acknowledgement(doc, text: str):
    """致谢：“致谢”四号黑体，内容小四楷体，排在结论之后，不编章编号（4.3.5）。"""
    add_heading(doc, "致谢")
    p = _para(doc, WD_ALIGN_PARAGRAPH.JUSTIFY, first_chars=2, line=BODY_LINE, size_pt=ROLES["ack_text"][1])
    add_text(p, text.strip(), "ack_text")
    return p


GBT_TYPES = {"M", "J", "N", "C", "D", "R", "S", "P", "EB", "A", "CM", "DS", "PP", "G", "CP", "DB", "Z"}
GBT_CARRIERS = {"OL", "CD", "DK", "MT", "MM"}
_CJK = re.compile(r"[一-鿿]")


def _dash(pages):
    return re.sub(r"\s*[–—~～－]\s*", "-", str(pages)) if pages is not None else None


def gbt7714(kind: str, authors=None, title: str = "", *, subtitle=None, journal=None, year=None,
            volume=None, issue=None, pages=None, edition=None, place=None, publisher=None, school=None,
            conference=None, report_no=None, date=None, std_no=None, patent_no=None, newspaper=None,
            version=None, platform=None, updated=None, accessed=None, url=None, pid=None,
            host_authors=None, host_title=None, online=None, lang=None) -> str:
    """按 GB/T 7714—2025 生成一条著录文本（不含 [n] 序号）。

    kind: J 期刊 | M 图书 | M// 图书析出 | D 学位论文 | C 会议录析出 | R 报告 | S 标准 | P 专利
          | N 报纸 | EB 网页 | DS 数据集 | PP 预印本
    authors 超过 3 个自动写“前 3 个,等”/“, et al.”；西文名写“Smith J A”（姓只首字母大写）。
    accessed 引用日期只用于网络资源（EB/DS/PP 必填）。pid 为永久标识符（DOI、CSTR），已在 url 里就不重复。
    缺必备项直接抛 ValueError。
    """
    kind = kind.upper()
    zh = (lang == "zh") if lang else bool(_CJK.search(title or "") or _CJK.search(str(journal or "")))
    sp = "" if zh else " "

    def need(**kw):
        miss = [k for k, v in kw.items() if v in (None, "", [])]
        if miss:
            raise ValueError(f"[{kind}] 缺必备项：{', '.join(miss)}（题名：{title}）")

    def names(lst):
        lst = [str(a).strip() for a in (lst or [])]
        if len(lst) > 3:
            lst = lst[:3] + (["等"] if zh else ["et al."])
        return ("," if zh else ", ").join(lst)

    is_online = online if online is not None else bool(url) or kind in ("EB", "DS", "PP")
    tag = "M" if kind == "M//" else kind
    code = f"[{tag}/OL]" if is_online else f"[{tag}]"
    title = re.sub(r"\s*：\s*", ":" + sp, title.strip())
    full_title = f"{title}:{sp}{subtitle}" if subtitle else title
    head = f"{names(authors)}.{sp}" if authors else ""
    p = _dash(pages)
    tail = "".join(f"{sp}{e}." for e in (url, pid) if e)
    if kind == "J":
        need(title=title, journal=journal, year=year)
        vi = f"{volume}({issue})" if volume and issue else (str(volume) if volume else (f"({issue})" if issue else ""))
        body = f"{journal},{sp}{year}" + (f",{sp}{vi}" if volume else vi)
        body += f":{sp}{p}" if p else ""
        acc = f"[{accessed}]" if accessed and is_online else ""
        return f"{head}{full_title}{code}.{sp}{body}{acc}." + tail
    if kind in ("M", "M//"):
        need(title=title, publisher=publisher, year=year)
        ed = f"{edition}.{sp}" if edition else ""
        pub = (f"{place}:{sp}" if place else "") + f"{publisher},{sp}{year}" + (f":{sp}{p}" if p else "")
        if kind == "M//":
            need(host_title=host_title)
            host = (f"{names(host_authors)}.{sp}" if host_authors else "") + host_title
            return f"{head}{full_title}{code}//{host}.{sp}{ed}{pub}." + tail
        return f"{head}{full_title}{code}.{sp}{ed}{pub}." + tail
    if kind == "D":
        need(authors=authors, title=title, place=place, school=school, year=year)
        return f"{head}{full_title}{code}.{sp}{place}:{sp}{school},{sp}{year}" + (f":{sp}{p}" if p else "") + "." + tail
    if kind == "C":
        need(authors=authors, title=title, conference=conference, year=year)
        return f"{head}{full_title}{code}//{conference},{sp}{year}" + (f":{sp}{p}" if p else "") + "." + tail
    if kind == "R":
        need(title=title, date=date)
        t = f"{full_title}:{sp}{report_no}" if report_no else full_title
        return f"{head}{t}{code}.{sp}{date}" + (f":{sp}{p}" if p else "") + "." + tail
    if kind == "S":
        need(std_no=std_no, title=title)
        no = re.sub(r"(\d)\s*[-–－]\s*(\d{4})$", r"\1—\2", std_no.strip())
        return f"{no} {full_title}{code}." + tail
    if kind == "P":
        need(authors=authors, title=title, patent_no=patent_no, date=date)
        acc = f"[{accessed}]" if accessed and is_online else ""
        return f"{head}{full_title}:{sp}{patent_no}{code}.{sp}{date}{acc}." + tail
    if kind == "N":
        need(title=title, newspaper=newspaper, date=date)
        return f"{head}{full_title}{code}.{sp}{newspaper},{sp}{date}" + (f"({pages})" if pages else "") + "." + tail
    if kind == "EB":
        need(title=title, accessed=accessed, url=url)
        upd = f"({updated})" if updated else ""
        return f"{head}{full_title}{code}.{sp}{upd}[{accessed}].{sp}{url}." + (f"{sp}{pid}." if pid else "")
    if kind in ("DS", "PP"):
        need(authors=authors, title=title, platform=platform, accessed=accessed, url=url)
        ver = f"{version}.{sp}" if version else ""
        upd = f"({updated})" if updated else ""
        return f"{head}{full_title}{code}.{sp}{ver}{platform}{upd}[{accessed}].{sp}{url}." + (f"{sp}{pid}." if pid else "")
    raise ValueError(f"不支持的文献类型：{kind}")


def _cite_info(key: str):
    if key not in _state["cite_order"]:
        _state["cite_order"].append(key)
    n = _state["cite_order"].index(key) + 1
    bm = _state["cite_bm"].setdefault(key, "Cite%03d_%s" % (n, re.sub(r"[^A-Za-z0-9]", "", key)[:24]))
    return n, bm


def add_cite(paragraph, keys: Sequence[str], superscript: bool = True):
    """顺序编码制引用：上标 [1]、[1,3]、连续 3 篇以上 [2-4]；序号按首次引用分配，REF 域指向文献序号。"""
    role = "app_text" if _state["appendix"] else "body"
    items = sorted({_cite_info(k) for k in keys})
    groups, cur = [], [items[0]]
    for it in items[1:]:
        if it[0] == cur[-1][0] + 1:
            cur.append(it)
        else:
            groups.append(cur)
            cur = [it]
    groups.append(cur)
    add_text(paragraph, "[", role, superscript=superscript)
    for gi, g in enumerate(groups):
        if gi:
            add_text(paragraph, ",", role, superscript=superscript)
        seq = [g[0], None, g[-1]] if len(g) >= 3 else [x for pair in zip(g, ["sep"] * len(g)) for x in pair][:-1]
        for it in seq:
            if it is None:
                add_text(paragraph, "-", role, superscript=superscript)
            elif it == "sep":
                add_text(paragraph, ",", role, superscript=superscript)
            else:
                _append_field(paragraph, f" REF {it[1]} \\h \\* MERGEFORMAT ", str(it[0]), role,
                              superscript=superscript, bold=False)
    add_text(paragraph, "]", role, superscript=superscript)


def add_references(doc, entries, allow_uncited: bool = False):
    """参考文献表（4.3.6，GB/T 7714—2025 顺序编码制）：“参考文献”四号黑体，内容五号宋体、1.25 倍行距；
    按首次引用排序；序号顶格，悬挂缩进 2 字符，续行与文字对齐。"""
    items = list(entries.items()) if isinstance(entries, dict) else list(entries)
    texts = dict(items)
    missing = [k for k in _state["cite_order"] if k not in texts]
    if missing:
        raise KeyError(f"正文引用了参考文献表里没有的条目：{missing}")
    uncited = [k for k, _ in items if k not in _state["cite_order"]]
    if uncited and not allow_uncited:
        raise ValueError(f"这些文献正文没有引用：{uncited}")
    for k in uncited:
        _cite_info(k)
    add_heading(doc, "参考文献")
    size = ROLES["ref_text"][1]
    hang = int(round((2 if len(_state["cite_order"]) < 100 else 2.5) * size * 20))
    for key in list(_state["cite_order"]):
        n, bm = _cite_info(key)
        p = _para(doc, WD_ALIGN_PARAGRAPH.JUSTIFY, line=FRONT_LINE)
        _indent_chars(p, hanging_twips=hang)
        p.paragraph_format.tab_stops.add_tab_stop(Twips(hang))
        add_text(p, "[", "ref_text")
        bid = _bookmark_start(p, bm)
        _append_field(p, " SEQ 参考文献 \\* ARABIC ", str(n), "ref_text")
        _bookmark_end(p, bid)
        add_text(p, "]\t" + texts[key].strip(), "ref_text")
    _state["bib_done"] = True
    return list(_state["cite_order"])


# ---------- 页码与收尾 ----------

def _page_field(p):
    """在段落 p 里写一个 PAGE 域（页码字体字号按 ROLES["page"]）。"""
    run = set_run_font(p.add_run(), *ROLES["page"][:2])
    for tag, text in (("begin", None), (None, "PAGE"), ("end", None)):
        el = OxmlElement("w:fldChar" if tag else "w:instrText")
        if tag:
            el.set(qn("w:fldCharType"), tag)
        else:
            el.set(qn("xml:space"), "preserve")
            el.text = text
        run._element.append(el)


def add_page_number_footer(doc):
    """页脚居中页码（PAGE 域），五号。"""
    for s in doc.sections:
        p = s.footer.paragraphs[0] if s.footer.paragraphs else s.footer.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _page_field(p)


# ---------- 封面、目录、页码起始（见 front_matter.py） ----------

def _fm():
    import sys
    here = os.path.dirname(os.path.abspath(__file__))
    if here not in sys.path:
        sys.path.insert(0, here)
    import front_matter
    return front_matter


def _no_content_yet(doc, what):
    if any(p.text.strip() for p in doc.paragraphs) and not _fm().has_front_matter(doc):
        raise ValueError(f"{what}要放在文档最前面：setup_document 之后先调用它，再写正文")


def add_cover(doc, title: str, fields=(), *, school: str | None = None, doc_type: str | None = None,
              date: str | None = None):
    """封面（单独一页）：学校名、文档类别（如“实验报告”“课程论文”）、题目、信息栏、日期，都可选，题目必填。
    fields 如 [("课程名称", "大学物理实验"), ("姓名", "张三"), ("学号", "2023012345")]，没有的项不写，
    不写“待填写”。要不要封面先问用户；用户给了模板就按模板。"""
    _no_content_yet(doc, "封面")
    _fm().add_cover(doc, title, fields, school=school, doc_type=doc_type, date=date)


def add_toc(doc, title: str = "目录", levels: int = 3):
    """Word 自动目录（单独一页），条目在 finalize 时按正文标题填好；Word 打开时提示更新域，选“是”后页码准确。
    要不要目录先问用户。"""
    _no_content_yet(doc, "目录")
    _fm().add_toc(doc, title=title, levels=levels, entry_pt=12)


def page_numbers_from(doc, where: str = "body"):
    """页码从哪页开始编（问用户）：body 正文第一页为 1（封面、目录不显示页码，默认）；
    toc 从目录页起编；cover 从封面起编。"""
    _fm().page_numbers_from(doc, where)


def has_page_numbers(doc) -> bool:
    for s in doc.sections:
        for part in (s.footer, s.header):
            for it in part._element.iter(qn("w:instrText")):
                if (it.text or "").strip().upper().startswith("PAGE"):
                    return True
            for fs in part._element.iter(qn("w:fldSimple")):
                if (fs.get(qn("w:instr")) or "").strip().upper().startswith("PAGE"):
                    return True
    return False


def finalize(doc, page_numbers: bool = True, fix_gaps: bool = True):
    """回填先于图、表、式出现的交叉引用；引用不存在会报错；有文献引用却没有文献表也报错。
    页码：文档还没有页码时自动在页脚居中加上（五号）。
    fix_gaps：估算分页，图表放不下时不让上一页留大块空白（缩图、挪正文、拆续表，见 pagination.py）。
    改动记在 layout_log() 里并打印出来，交付时要告诉用户。"""
    has_fm = _fm().has_front_matter(doc)
    if page_numbers and not has_fm and not has_page_numbers(doc):
        add_page_number_footer(doc)
    _state["layout_log"] = []
    if fix_gaps:
        import sys
        here = os.path.dirname(os.path.abspath(__file__))
        if here not in sys.path:
            sys.path.insert(0, here)
        import pagination
        _state["layout_log"] = pagination.reduce_float_gaps(doc)
        for line in _state["layout_log"]:
            print("[分页]", line)
    if has_fm:
        _fm().finish(doc, _page_field if page_numbers else None)
    missing = []
    for it in doc.element.body.iter(qn("w:instrText")):
        txt = it.text or ""
        if "__pending__" not in txt:
            continue
        k = txt.split("__pending__", 1)[1].split()[0]
        if k not in _state["refs"]:
            missing.append(k)
            continue
        bm, label = _state["refs"][k]
        it.text = f" REF {bm} \\h "
        sib = it.getparent().getnext()
        while sib is not None:
            fc = sib.find(qn("w:fldChar"))
            if fc is not None and fc.get(qn("w:fldCharType")) == "separate":
                t = sib.getnext().find(qn("w:t"))
                if t is not None:
                    t.text = label
                break
            sib = sib.getnext()
    if missing:
        raise KeyError(f"交叉引用找不到对应的图、表、式：{sorted(set(missing))}")
    if _state["cite_order"] and not _state["bib_done"]:
        raise RuntimeError("正文有文献引用，但还没有调用 add_references")
    return doc


def layout_log() -> list:
    """最近一次 finalize 对分页做的改动（中文说明）。"""
    return list(_state.get("layout_log", []))
