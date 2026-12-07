#!/usr/bin/env python3
"""封面、目录与页码起始位置。

封面和目录是否需要、页码从哪一页开始编，由用户决定：
- 用户给了模板：模板有封面、目录就照模板做，不用这个模块另造；
- 没给模板：开工前问用户要不要封面、要不要目录、页码从哪一页开始（见 SKILL.md）。

封面、目录各自单独成一节（分节符另起一页），正文另起一节，所以能做到“封面、目录不显示页码，正文第一页为 1”。
目录是 Word 自动目录（TOC 域）。生成时按估算页码先填好条目；文档设置了“打开时更新域”，
Word 打开时会询问是否更新，选“是”后页码以 Word 实际排版为准。

用法（docx_helpers 已封装成 add_cover / add_toc / page_numbers_from，一般不直接调用本模块）::

    fm.add_cover(doc, "RC 电路时间常数的测量", [("课程名称", "大学物理实验"), ("姓　　名", "张三")],
                 school="某某大学", doc_type="实验报告", date="2026 年 12 月")
    fm.add_toc(doc)
    fm.page_numbers_from(doc, "body")       # body：正文第一页为 1；toc：从目录页起编；cover：从封面起编
    ……写正文……
    fm.finish(doc, add_page_field)          # finalize 里调用：填目录条目、按设定加页码
"""
from __future__ import annotations

from docx.enum.section import WD_SECTION
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING, WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

LATIN = "Times New Roman"
START_CHOICES = ("body", "toc", "cover")
_SETTINGS_AFTER_UPDATE = ("hdrShapeDefaults", "footnotePr", "endnotePr", "compat", "docVars", "rsids", "mathPr",
                          "attachedSchema", "themeFontLang", "clrSchemeMapping", "doNotIncludeSubdocsInStats",
                          "doNotAutoCompressPictures", "forceUpgrade", "captions", "readModeInkLockDown",
                          "smartTagType", "schemaLibrary", "shapeDefaults", "doNotEmbedSmartTags", "decimalSymbol",
                          "listSeparator")


def _state(doc) -> dict:
    if not hasattr(doc, "_front_matter"):
        doc._front_matter = {"sections": [], "start": "body", "toc": None}
    return doc._front_matter


def has_front_matter(doc) -> bool:
    return bool(getattr(doc, "_front_matter", {}).get("sections"))


def _font(run, cn: str, size_pt: float, bold: bool = False, underline: bool = False):
    run.font.name = LATIN
    run.font.size = Pt(size_pt)
    run.font.bold = bold
    run.font.underline = underline
    run.font.color.rgb = RGBColor(0, 0, 0)
    rpr = run._element.get_or_add_rPr()
    rf = rpr.find(qn("w:rFonts"))
    if rf is None:
        rf = OxmlElement("w:rFonts")
        rpr.insert(0, rf)
    for k in ("w:ascii", "w:hAnsi", "w:cs"):
        rf.set(qn(k), LATIN)
    rf.set(qn("w:eastAsia"), cn)
    return run


def _para(doc, align=WD_ALIGN_PARAGRAPH.CENTER, before=0.0, after=0.0, line=1.0):
    p = doc.add_paragraph()
    p.alignment = align
    pf = p.paragraph_format
    pf.space_before, pf.space_after = Pt(before), Pt(after)
    pf.first_line_indent = Cm(0)
    pf.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
    pf.line_spacing = line
    ind = p._p.get_or_add_pPr().find(qn("w:ind"))
    if ind is not None:
        for k in ("w:firstLineChars", "w:firstLine"):
            if ind.get(qn(k)) is not None:
                del ind.attrib[qn(k)]
    return p


def _text_width_cm(doc) -> float:
    s = doc.sections[-1]
    return (s.page_width - s.left_margin - s.right_margin) / 360000


def _end_section(doc, kind: str):
    """当前内容到此为一节，后面另起一页开新节。"""
    st = _state(doc)
    st["sections"].append(kind)
    doc.add_section(WD_SECTION.NEW_PAGE)


def _width(text: str) -> float:
    """显示宽度（以汉字为 1）：汉字、全角符号 1，西文字母、数字约 0.5，半角空格约 0.25。"""
    return sum(1.0 if ord(c) > 0x2E80 else (0.25 if c == " " else 0.5) for c in text)


def _pad(value: str, width: float) -> str:
    """把 value 两边补空白到 width 个字宽，让每一行的下划线一样长。全角空格补整字，半角空格补四分之一字。"""
    gap = max(0.0, width - _width(value))
    left = gap / 2

    def fill(w):
        return "　" * int(w) + " " * round((w - int(w)) / 0.25)
    return fill(left) + value + fill(gap - left)


def _spread(label: str, width: int) -> str:
    """把标签拉成 width 个字宽：“姓名”→“姓　　名”，与“课程名称”等长对齐。"""
    label = label.replace("　", "").replace(" ", "")
    gap = width - len(label)
    if gap <= 0 or len(label) < 2:
        return label + "　" * max(gap, 0)
    slots = len(label) - 1
    out = ""
    for i, ch in enumerate(label):
        out += ch
        if i < slots:
            out += "　" * (gap // slots + (1 if i < gap % slots else 0))
    return out


def add_cover(doc, title: str, fields=(), *, school: str | None = None, doc_type: str | None = None,
              date: str | None = None, title_cn: str = "黑体", body_cn: str = "宋体"):
    """封面：学校名（可选）、文档类别（可选，如“实验报告”“课程论文”）、题目、信息栏、日期，单独占一页。

    fields 是 [(标签, 内容), …]，如 [("课程名称", "大学物理实验"), ("姓名", "张三"), ("学号", "2023012345")]。
    标签自动拉成等宽并对齐，内容带下划线、等长。没有的项不要写，也不要写“待填写”。"""
    if not title.strip():
        raise ValueError("封面题目不能为空")
    first = True

    def line(text, cn, pt, before, after=0):
        nonlocal first
        p = _para(doc, before=before if not first else max(before, 36), after=after)
        _font(p.add_run(text), cn, pt)
        first = False
        return p

    if school:
        line(school.strip(), title_cn, 24, 36, 6)
    if doc_type:
        line(doc_type.strip(), title_cn, 36, 18 if school else 48, 12)
    line(title.strip(), title_cn, 22 if doc_type else 26, 36 if (school or doc_type) else 120, 0)

    fields = [(str(a).strip(), str(b).strip()) for a, b in fields if str(b).strip()]
    if fields:
        size = 16
        lw = max(len(a.replace("　", "").replace(" ", "")) for a, _ in fields)
        vw = max(10.0, max(_width(b) for _, b in fields) + 2)
        block_cm = (lw + 1 + vw) * size / 72 * 2.54
        left = max(0.0, (_text_width_cm(doc) - block_cm) / 2)
        for k, (label, value) in enumerate(fields):
            p = _para(doc, WD_ALIGN_PARAGRAPH.LEFT, before=72 if k == 0 else 0, after=10, line=1.2)
            p.paragraph_format.left_indent = Cm(left)
            _font(p.add_run(_spread(label, lw) + "："), body_cn, size)
            _font(p.add_run(_pad(value, vw)), body_cn, size, underline=True)
    if date:
        line(date.strip(), body_cn, 16, 96 if fields else 160)
    _end_section(doc, "cover")


def _toc_styles(doc, levels: int, cn: str, size_pt: float, width_cm: float):
    for lvl in range(1, levels + 1):
        name = f"toc {lvl}"
        try:
            st = doc.styles[name]
        except KeyError:
            st = doc.styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
        st.base_style = doc.styles["Normal"]
        f = st.font
        f.name, f.size, f.bold = LATIN, Pt(size_pt), False
        rpr = st.element.get_or_add_rPr()
        rf = rpr.find(qn("w:rFonts"))
        if rf is None:
            rf = OxmlElement("w:rFonts")
            rpr.insert(0, rf)
        for k in ("w:ascii", "w:hAnsi", "w:cs"):
            rf.set(qn(k), LATIN)
        rf.set(qn("w:eastAsia"), "黑体" if lvl == 1 else cn)
        pf = st.paragraph_format
        pf.left_indent = Pt(size_pt * 2 * (lvl - 1))
        pf.first_line_indent = Pt(0)
        pf.space_before, pf.space_after = Pt(0), Pt(0)
        pf.line_spacing_rule, pf.line_spacing = WD_LINE_SPACING.MULTIPLE, 1.5
        pf.tab_stops.add_tab_stop(Cm(width_cm), WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.DOTS)
        ind = st.element.get_or_add_pPr().find(qn("w:ind"))
        if ind is not None:
            for k in ("w:firstLineChars",):
                if ind.get(qn(k)) is not None:
                    del ind.attrib[qn(k)]


def _set_update_fields(doc):
    """settings.xml 加 <w:updateFields w:val="true"/>：Word 打开文档时询问是否更新域（目录、交叉引用）。"""
    settings = doc.settings.element
    if settings.find(qn("w:updateFields")) is not None:
        return
    el = OxmlElement("w:updateFields")
    el.set(qn("w:val"), "true")
    for child in settings:
        if child.tag.split("}")[-1] in _SETTINGS_AFTER_UPDATE:
            child.addprevious(el)
            return
    settings.append(el)


def add_toc(doc, title: str = "目录", levels: int = 3, *, title_cn: str = "黑体", title_pt: float = 16,
            entry_cn: str = "宋体", entry_pt: float = 12):
    """Word 自动目录，单独占一节（另起一页）。条目在 finish() 里按正文标题填好，页码为估算值，
    Word 打开时更新域后以实际排版为准。目录标题不进目录。"""
    st = _state(doc)
    p = _para(doc, before=0, after=12)
    _font(p.add_run(title), title_cn, title_pt)
    holder = _para(doc, WD_ALIGN_PARAGRAPH.LEFT)
    st["toc"] = {"holder": holder._p, "levels": levels, "cn": entry_cn, "pt": entry_pt}
    _toc_styles(doc, levels, entry_cn, entry_pt, _text_width_cm(doc))
    _set_update_fields(doc)
    _end_section(doc, "toc")


def page_numbers_from(doc, where: str = "body"):
    """页码从哪一页开始编：body（默认）封面、目录不显示页码，正文第一页为 1；
    toc 封面不显示页码，目录第一页为 1，正文接着编；cover 从封面起连续编号。"""
    if where not in START_CHOICES:
        raise ValueError(f"页码起始只能是 {START_CHOICES}")
    _state(doc)["start"] = where


# ---------- 收尾：目录条目、页码 ----------

def _fld(run, kind=None, instr=None):
    if kind:
        el = OxmlElement("w:fldChar")
        el.set(qn("w:fldCharType"), kind)
        if kind == "begin":
            el.set(qn("w:dirty"), "true")
    else:
        el = OxmlElement("w:instrText")
        el.set(qn("xml:space"), "preserve")
        el.text = instr
    run._element.append(el)


def _outline(p_el) -> int | None:
    ppr = p_el.find(qn("w:pPr"))
    ol = ppr.find(qn("w:outlineLvl")) if ppr is not None else None
    if ol is None:
        return None
    v = int(ol.get(qn("w:val")))
    return v if v < 9 else None


def _first_numbered_section(st) -> int:
    secs = st["sections"]
    if st["start"] == "cover":
        return 0
    if st["start"] == "toc" and "toc" in secs:
        return secs.index("toc")
    return len(secs)


def _fill_toc(doc, st):
    """按正文里带大纲级别的标题填目录条目（标题 + 制表符 + 估算页码），整体包在一个 TOC 域里。"""
    from docx.text.paragraph import Paragraph
    toc = st["toc"]
    holder = toc["holder"]
    body = doc.element.body
    heads, after = [], False
    for el in body:
        if el is holder:
            after = True
            continue
        if after and el.tag == qn("w:p"):
            lvl = _outline(el)
            text = "".join(t.text or "" for t in el.iter(qn("w:t"))).strip()
            if lvl is not None and lvl < toc["levels"] and text:
                heads.append((el, lvl, text))
    entries = []
    anchor = holder
    for k, (el, lvl, text) in enumerate(heads or [(None, 0, "")]):
        p = holder if k == 0 else OxmlElement("w:p")
        if k:
            anchor.addnext(p)
        anchor = p
        para = Paragraph(p, doc._body)
        para.style = doc.styles[f"toc {lvl + 1}"]
        if k == 0:
            r = para.add_run()
            _fld(r, "begin")
            _fld(para.add_run(), instr=f' TOC \\o "1-{toc["levels"]}" \\h \\z \\u ')
            _fld(para.add_run(), "separate")
        _font(para.add_run(text), "黑体" if lvl == 0 else toc["cn"], toc["pt"])
        num_run = _font(para.add_run("\t"), toc["cn"], toc["pt"])
        entries.append((el, num_run))
    _fld(Paragraph(anchor, doc._body).add_run(), "end")
    return entries


def _fill_toc_pages(doc, st, entries):
    import pagination
    pages = pagination.estimate_pages(doc)
    first_num = _first_numbered_section(st)
    # 第 first_num 个分节符之后的第一个块，是编号为 1 的那一页
    breaks, offset = 0, 0
    for el, pg in pages:
        if breaks == first_num:
            offset = pg - 1
            break
        ppr = el.find(qn("w:pPr"))
        if ppr is not None and ppr.find(qn("w:sectPr")) is not None:
            breaks += 1
    page_of = {}
    for el, pg in pages:
        page_of[id(el)] = pg
    for el, run in entries:
        if el is None:
            continue
        pg = page_of.get(id(el))
        if pg is not None:
            run.text = "\t" + str(max(1, pg - offset))


def apply_page_numbers(doc, add_page_field):
    """按 page_numbers_from 的设定加页码。add_page_field(paragraph) 由调用方提供（决定页码字体字号）。"""
    st = _state(doc)
    first_num = _first_numbered_section(st)
    for i, sec in enumerate(doc.sections):
        sec.footer.is_linked_to_previous = False
        footer = sec.footer
        for p in footer.paragraphs[1:]:
            p._p.getparent().remove(p._p)
        p = footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
        for r in list(p.runs):
            r._element.getparent().remove(r._element)
        if i < first_num:
            continue
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        add_page_field(p)
        if i == first_num and first_num > 0:
            pg = sec._sectPr.find(qn("w:pgNumType"))
            if pg is None:
                pg = OxmlElement("w:pgNumType")
                sec._sectPr.append(pg)
                # pgNumType 在 sectPr 里须排在 pgMar/pgSz 之后、cols 之前
                cols = sec._sectPr.find(qn("w:cols"))
                if cols is not None:
                    cols.addprevious(pg)
            pg.set(qn("w:start"), "1")


def finish(doc, add_page_field=None):
    """finalize 里调用：填目录条目和估算页码；给了 add_page_field 就按设定加页码。"""
    st = _state(doc)
    entries = _fill_toc(doc, st) if st.get("toc") else []
    if add_page_field is not None:
        apply_page_numbers(doc, add_page_field)
    if entries:
        _fill_toc_pages(doc, st, entries)
