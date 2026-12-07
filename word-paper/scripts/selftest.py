#!/usr/bin/env python3
"""word-paper（课程论文版）自测。

1. 示例论文（examples/build_sample.py）检查结果必须是“未发现问题”；
2. 直接读 XML 断言：课程论文版式的字体字号、编号、三线表、公式为 OMML、交叉引用、斜体量符号、页码；
3. 两份违规论文必须查出每一类问题；
4. 改坏示例论文的字体，FONT_SPEC 必须报出；
5. docx_helpers 的防呆检查必须生效。

    python3 scripts/selftest.py [工作目录]
"""
from __future__ import annotations

import os
import subprocess
import sys
import tempfile

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
sys.path.insert(0, HERE)
sys.path.insert(0, os.path.join(ROOT, "examples"))

from docx import Document  # noqa: E402
from docx.oxml.ns import qn  # noqa: E402
from docx.shared import Pt  # noqa: E402

import build_sample  # noqa: E402
import docx_helpers as h  # noqa: E402

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
M = "{http://schemas.openxmlformats.org/officeDocument/2006/math}"


def check(path, *extra):
    p = subprocess.run([sys.executable, os.path.join(HERE, "check_docx.py"), path, *extra],
                       capture_output=True, text=True)
    return p.returncode, p.stdout + p.stderr


def run_font(run):
    rf = run._element.rPr.find(qn("w:rFonts")) if run._element.rPr is not None else None
    return (rf.get(qn("w:eastAsia")) if rf is not None else None), (run.font.size.pt if run.font.size else None)


def xml_checks(path):
    errs = []
    d = Document(path)
    paras = d.paragraphs
    texts = [p.text for p in paras]

    def first(pred):
        return next(p for p in paras if pred(p.text))

    want = [
        (lambda t: t.startswith("本科生课外阅读时间"), "黑体", 18),
        (lambda t: t == "张三", "楷体", 12),
        (lambda t: t.startswith("（某某大学"), "宋体", 10.5),
        (lambda t: t.startswith("课程："), "宋体", 10.5),
        (lambda t: t.startswith("0　引言"), "黑体", 14),
        (lambda t: t.startswith("1.1　"), "黑体", 12),
        (lambda t: t.startswith("图1　"), "黑体", 10.5),
        (lambda t: t.startswith("表1　"), "黑体", 10.5),
        (lambda t: t.startswith("注：比例为"), "宋体", 10.5),
        (lambda t: t.startswith("课外阅读是大学生"), "宋体", 12),
        (lambda t: t.startswith("感谢"), "楷体", 12),
        (lambda t: t == "致谢", "黑体", 14),
        (lambda t: t == "参考文献", "黑体", 14),
    ]
    for pred, font, size in want:
        try:
            p = first(pred)
        except StopIteration:
            errs.append(f"示例论文里找不到预期段落（{pred}）")
            continue
        for r in p.runs:
            if not r.text.strip():
                continue
            f, s = run_font(r)
            if (font and f != font) or s != size:
                errs.append(f"“{p.text[:10]}”字体字号 {f} {s}，应为 {font} {size}")
                break
    abs_p = first(lambda t: t.startswith("摘要："))
    lab, txt = abs_p.runs[0], abs_p.runs[1]
    if run_font(lab) != ("黑体", 10.5) or run_font(txt) != ("楷体", 10.5):
        errs.append(f"摘要 引题/内容 字体字号不对：{run_font(lab)} / {run_font(txt)}")
    bib = [p for p in paras if p.text.startswith("[") and "\t" in p.text]
    if not bib or any(run_font(r)[1] != 10.5 for p in bib for r in p.runs if r.text.strip()):
        errs.append("参考文献内容应为五号")
    if any(r.font.size and r.font.size.pt < 10.5 for p in paras for r in p.runs if r.text.strip()):
        errs.append("有小于五号的字")
    body_p = first(lambda t: t.startswith("课外阅读是大学生"))
    if body_p.paragraph_format.line_spacing != 1.5:
        errs.append(f"正文行距应为 1.5 倍：{body_p.paragraph_format.line_spacing}")
    ind = body_p._p.pPr.find(qn("w:ind"))
    if ind is None or ind.get(qn("w:firstLine")) != "480" or ind.get(qn("w:firstLineChars")) != "200":
        errs.append("正文首行缩进应同时写 firstLine=480（2×12 pt）和 firstLineChars=200")
    heads = [t for t in texts if any(t.startswith(x) for x in ("0　", "1　", "1.1　", "1.2　", "2　", "2.1　", "2.2　", "3　"))]
    if heads != ["0　引言", "1　调查方法", "1.1　问卷与样本量", "1.2　数据处理", "2　结果与分析",
                 "2.1　阅读时间的分布", "2.2　年级之间的差别", "3　结论"]:
        errs.append(f"章节编号不对：{heads}")
    if any(t.startswith(("Abstract", "Key words")) for t in texts):
        errs.append("示例没有给英文部分，却排出了英文段落")
    caps = [t.split("　")[0] for t in texts if t[:1] in "图表" and "　" in t[:6]]
    if caps != ["表1", "图1"]:
        errs.append(f"图表编号不对：{caps}")
    eq_nums = [t.strip().split("\t")[-1] for t in texts if t.strip().endswith(")") and "\t" in t]
    if eq_nums != ["(1)"]:
        errs.append(f"公式编号不对：{eq_nums}")
    if len(list(d.element.body.iter(M + "oMath"))) != 1 + 4 + 4:     # 1 个独立公式 + 4 个行内 + 式中 4 个符号
        errs.append("公式不是 OMML 可编辑公式")
    body_txt = "\n".join(texts)
    for frag in ("样本量按式(1)估算", "由式(1)得", "分布见表1", "逐年升高（图1）"):
        if frag not in body_txt:
            errs.append(f"交叉引用显示不对，缺“{frag}”")
    math_p = first(lambda t: t.startswith("取") and "由式(1)得" in t)
    if len(math_p._p.findall(M + "oMath")) != 4:
        errs.append("“取 z=1.96……”里的 4 个式子应是行内 Word 公式（[[math:…]]）")
    if any(ch in math_p.text for ch in "=≈"):
        errs.append("行内式子漏成了普通文字")
    where = first(lambda t: t.startswith("式中：") and "样本量" in t)
    if "为样本量" not in where.text or len(where._p.findall(M + "oMath")) != 4:
        errs.append("“式中：”说明格式不对：4 个符号应是 Word 公式")
    if not h.has_page_numbers(d):
        errs.append("没有页码")
    for tbl in d.element.body.iter(W + "tbl"):
        if tbl.find(f".//{{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}}inline") is not None:
            continue
        b = tbl.find(f"{W}tblPr/{W}tblBorders")
        if b.find(W + "top").get(W + "sz") != "12" or b.find(W + "insideV").get(W + "val") != "nil":
            errs.append("表格不是三线表")
        for tc in tbl.iter(W + "tc"):
            if "".join(x.text or "" for x in tc.iter(W + "t")).strip() == "—":
                errs.append("空单元格被填成了“—”（5.5.4：空白与“—”含义不同）")
                break
    return errs


def build_bad1(path):
    """各类违规：题名过长、摘要带编号、关键词 2 个且用逗号、英文部分不完整、标题格式、断号、结论无编号、
    表题在表下、同上、表注无句号、单位无空格、3千5百、~、半角标点、公式1、网格表、无页码、无参考文献、字体不对。"""
    d = Document()
    d.add_paragraph("一种基于改进型深度卷积神经网络与多尺度特征融合的复杂场景目标检测方法研究")
    d.add_paragraph("张三")
    d.add_paragraph("摘要：本文提出一种方法，如图1所示，效果优于文献[2]。")
    d.add_paragraph("关键词：目标检测，方法")
    d.add_paragraph("Abstract: A method is proposed.")
    d.add_heading("1 引言", 1)
    d.add_paragraph("实验温度为25℃，转速3000rpm，耗时3千5百秒，长度10~20 mm,误差较小;详见公式1。")
    d.add_paragraph("注：本报告严格按照用户要求生成。本文缺少了数据。")
    mp = d.add_paragraph("由此得 ζ = R")
    sub = mp.add_run("Σ")
    sub.font.subscript = True
    mp.add_run(" ≈ 0.79，代入 $\\tau=RC$ 可得。")
    d.add_paragraph("既有研究多从制度视角阐释其兴起机制，较少聚焦个体的决策逻辑。")
    d.add_heading("一、实验方法", 1)
    d.add_heading("3　结果与分析。", 1)
    d.add_heading("3.2　测量结果", 2)
    t = d.add_table(rows=3, cols=2)
    t.style = "Table Grid"
    for i, row in enumerate([["组别", "结果"], ["1", "10"], ["2", "同上"]]):
        for j, v in enumerate(row):
            t.cell(i, j).text = v
    d.add_paragraph("表1 测量结果。")
    d.add_paragraph("注：数据为平均值")
    d.add_heading("结论", 1)
    for p in d.paragraphs:
        for r in p.runs:
            r.font.size = Pt(10.5)
    d.save(path)


def build_bad2(path):
    """结构问题：缺摘要和作者信息，参考文献排在结论之前。"""
    d = Document()
    d.add_paragraph("短题名")
    d.add_paragraph("关键词：甲；乙；丙")
    d.add_heading("1　引言", 1)
    d.add_paragraph("正文。")
    d.add_heading("参考文献", 1)
    d.add_paragraph("[1]\t张三.题名[J].刊名,2020,1(1):1-2.")
    d.add_heading("2　结论", 1)
    d.save(path)


def guard_checks():
    errs = []
    from docx import Document as D

    def must_raise(fn, what):
        try:
            fn()
            errs.append(f"防呆没生效：{what}")
        except (ValueError, KeyError, RuntimeError):
            pass

    h.reset_counters()
    d = D()
    h.setup_document(d)
    base = dict(title="题名", authors=["张三"], affiliations=["某大学"], abstract="摘要内容。")
    must_raise(lambda: h.add_front_matter(d, keywords=["甲", "乙"], **base), "关键词只有 2 个")
    must_raise(lambda: h.add_front_matter(d, keywords=["甲", "乙", "丙"], **{**base, "abstract": "如图1所示。"}),
               "摘要里有图号")
    must_raise(lambda: h.add_heading(d, "结果与分析。"), "标题末尾带句号")
    must_raise(lambda: h.add_heading(d, "某节", level=5), "5 级标题")
    must_raise(lambda: h.add_table(d, [["a", "b"], ["1", "同上"]], caption="x"), "表格里写“同上”")
    must_raise(lambda: h.set_run_font(d.add_paragraph().add_run("x"), "宋体", 9), "9 pt（小五）字号")
    must_raise(lambda: h.gbt7714("EB", None, "网页", url="https://x.cn"), "网页缺引用日期")
    h.reset_counters()
    d2 = D()
    h.setup_document(d2)
    h.add_body(d2, "见[[fig:none]]。")
    must_raise(lambda: h.finalize(d2), "引用不存在的图")
    return errs


def pagination_checks(work):
    """图表在页底放不下：插图要靠挪正文或缩图消掉大块空白；长表拆成“表×（续）”并重复表头。"""
    import pagination
    from PIL import Image
    errs = []
    png = os.path.join(work, "blank.png")
    Image.new("RGB", (1500, 1000), "white").save(png, dpi=(300, 300))
    line = "单行正文用于调整插图位置。"

    def build(n, kind, follow="text", rows=70):
        h.reset_counters()
        d = Document()
        h.setup_document(d)
        h.add_heading(d, "测试")
        for _ in range(n):
            h.add_body(d, line)
        if kind == "fig":
            h.add_body(d, "见[[fig:a]]。")
            h.add_figure(d, png, "测试插图", width_cm=14, key="a")
        else:
            h.add_body(d, "见[[tab:a]]。")
            h.add_table(d, [["序号", "x/mm"]] + [[str(i), f"{i}.00"] for i in range(1, rows + 1)],
                        caption="测试表格", key="a", note="测试表注")
        if follow == "heading":
            h.add_heading(d, "下一章")
        for _ in range(6):
            h.add_body(d, "后文。" + line * 6)
        h.finalize(d, fix_gaps=False)
        return d

    def big_gaps(d):
        lay = pagination._Layout(d)
        return [e for e in lay.simulate(lay.blocks()) if e[2] > pagination.GAP_RATIO * lay.page_h]

    moved = shrunk = 0
    for follow in ("text", "heading"):
        for n in range(4, 40):
            d = build(n, "fig", follow)
            before = big_gaps(d)
            log = pagination.reduce_float_gaps(d)
            if before and not log:
                errs.append(f"{follow} n={n}：有大块留白却没有任何处理或说明")
            if big_gaps(d) and not any("未自动处理" in x for x in log):
                errs.append(f"{follow} n={n}：留白没消掉，也没记进日志：{log}")
            if follow == "heading" and any("移到" in x for x in log):
                errs.append(f"n={n}：后面紧接标题时不应挪正文（会挪进下一章）")
            moved += any("移到" in x for x in log)
            shrunk += any("缩小到" in x for x in log)
    if not moved or not shrunk:
        errs.append(f"分页用例没有覆盖挪正文（{moved}）和缩图（{shrunk}）两种处理")
    d = build(10, "tab")
    log = pagination.reduce_float_gaps(d)
    texts = [p.text for p in d.paragraphs]
    tables = d.tables
    if "表1（续）" not in texts or len(tables) < 2:
        errs.append(f"长表没有拆成续表：{log}")
    else:
        heads = [t.rows[0].cells[1].text for t in tables]
        if any(x != "x/mm" for x in heads):
            errs.append(f"续表没有重复表头：{heads}")
        nums = [int(r.cells[0].text) for t in tables for r in t.rows[1:]]
        if nums != list(range(1, 71)):
            errs.append("拆表后数据行丢失或重复")
        if "注：测试表注。" not in texts or texts.index("注：测试表注。") < texts.index("表1（续）"):
            errs.append("表注没有跟在最后一段续表后面")
    out = os.path.join(work, "pagination.docx")
    d.save(out)
    Document(out)
    return errs


def figure_style_checks(work):
    """作图样式：三种配色、四套色板都能出图；mono 只有黑白灰，accent 只有一组主色；
    任何方案都不出现深蓝（藏青、海军蓝、#0072B2、#1f77b4）；柱子低饱和，曲线比柱子深。"""
    import colorsys
    import figure_style as fs
    errs = []

    def hsv(c):
        if c in ("black", "white"):
            return (0, 0, 0 if c == "black" else 1)
        return colorsys.rgb_to_hsv(*fs._rgb(c))

    def deep_blue(c):
        h, s, v = hsv(c)
        return 0.53 <= h <= 0.70 and s >= 0.45 and v <= 0.75

    for c in ("#0072B2", "#1F77B4", "#3B5B7A", "#1F3A5F"):
        if not deep_blue(c):
            errs.append(f"深蓝判定漏掉了 {c}")
    for scheme in fs.SCHEMES:
        for pal in (fs.PALETTES if scheme != "mono" else ["mist"]):
            fs.use(text_pt=10.5, scheme=scheme, palette=pal)
            ls, bs = fs.line_styles(3), fs.bar_styles(3)
            lc, bc = [s["color"] for s in ls], [s["facecolor"] for s in bs]
            tag = f"{scheme}/{pal}"
            if any(deep_blue(c) for c in lc + bc):
                errs.append(f"{tag} 出现了深蓝：{lc + bc}")
            if scheme == "mono" and any(hsv(c)[1] > 0.01 for c in lc + bc):
                errs.append(f"mono 方案出现了彩色：{lc + bc}")
            if scheme == "accent" and (sum(hsv(c)[1] > 0.1 for c in lc) != 1 or sum(hsv(c)[1] > 0.1 for c in bc) != 1):
                errs.append(f"{tag} 应只有一组主色：{lc} / {bc}")
            if scheme != "mono" and any(hsv(c)[1] > 0.55 for c in bc):
                errs.append(f"{tag} 柱子饱和度太高：{bc}")
            if scheme == "color" and not all(hsv(l)[2] < hsv(b)[2] for l, b in zip(lc, bc)):
                errs.append(f"{tag} 曲线应比柱子深：{lc} / {bc}")
            if len({s["marker"] for s in ls}) != 3:
                errs.append(f"{tag} 曲线没有用不同符号区分")
        fig, ax = fs.figure(width_cm=8)
        for st in fs.line_styles(3):
            ax.plot([0, 1, 2], [0, 1, 4], **st)
        fs.axis_labels(ax, "$t$/s", "$U$/V")
        out = fs.save(fig, os.path.join(work, f"fig_{scheme}.png"))
        if not os.path.getsize(out):
            errs.append(f"{scheme} 方案没有导出图片")
    for bad in (dict(scheme="rainbow"), dict(palette="tab10")):
        try:
            fs.use(**bad)
            errs.append(f"不存在的参数 {bad} 没有报错")
        except ValueError:
            pass
    fs.use()
    return ["作图样式：" + e for e in errs]

def front_matter_checks(work):
    """封面、目录、页码起始：分节正确，封面目录不显示页码、正文从 1 起，目录条目带页码，打开时更新域。"""
    from docx.oxml.ns import qn as _qn
    errs = []
    expect = {"body": (True, True, ["-", "-", "P@1"]), "toc": (True, True, ["-", "P@1", "P"]),
              "cover": (True, False, ["P", "P"])}
    for mode, (cover, toc, want) in expect.items():
        h.reset_counters()
        d = Document()
        h.setup_document(d)
        if cover:
            h.add_cover(d, "测试题目", [("课程名称", "测试课程"), ("姓名", "张三"), ("学号", "2023012345")],
                        school="某某大学", doc_type="实验报告", date="2026 年 12 月")
        if toc:
            h.add_toc(d)
        h.page_numbers_from(d, mode)
        for k in range(3):
            h.add_heading(d, ["引言", "调查方法", "结论"][k], 1)
            h.add_body(d, "正文段落。" * 40)
        h.finalize(d)
        out = os.path.join(work, f"front_{mode}.docx")
        d.save(out)
        d = Document(out)
        got = []
        for s in d.sections:
            instr = "".join(x.text or "" for x in s.footer._element.iter(_qn("w:instrText")))
            pg = s._sectPr.find(_qn("w:pgNumType"))
            got.append(("P" if "PAGE" in instr else "-") + ("" if pg is None else "@" + pg.get(_qn("w:start"))))
        if got != want:
            errs.append(f"{mode}：各节页码 {got}，应为 {want}")
        if toc:
            entries = [p.text for p in d.paragraphs if p.style.name.startswith("toc")]
            if len(entries) != 3 or not all(e.split("\t")[-1].isdigit() for e in entries):
                errs.append(f"{mode}：目录条目不对：{entries}")
            if d.settings.element.find(_qn("w:updateFields")) is None:
                errs.append(f"{mode}：没有设置打开时更新域")
            instr = "".join(x.text or "" for x in d.element.body.iter(_qn("w:instrText")))
            if "TOC \\o" not in instr:
                errs.append(f"{mode}：目录不是 TOC 域")
    h.reset_counters()
    d = Document()
    h.setup_document(d)
    h.add_body(d, "先写了正文。")
    try:
        h.add_cover(d, "题目")
        errs.append("正文之后加封面没有报错")
    except ValueError:
        pass
    return ["封面目录：" + e for e in errs]


def page_break_checks(work):
    """强制换页：多余的分页报 PAGE_BREAK，封面后、目录前后、横向页不报；有模板时降为 WARN，空白页仍是 ERROR。"""
    from docx.enum.section import WD_ORIENT, WD_SECTION
    from docx.enum.text import WD_BREAK
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn as _qn

    checker = os.path.join(os.path.dirname(os.path.abspath(__file__)), "check_docx.py")

    def check_pb(path, *extra):
        p = subprocess.run([sys.executable, checker, path, *extra], capture_output=True, text=True)
        return [ln for ln in (p.stdout + p.stderr).splitlines() if "[PAGE_BREAK]" in ln]

    def page_break(d):
        d.add_paragraph().add_run().add_break(WD_BREAK.PAGE)

    errs = []
    # 1. 多余的分页：样式段前分页（每章另起页）、参考文献前的分页符、文末分页符
    d = Document()
    ppr = d.styles["Heading 1"].element.get_or_add_pPr()
    ppr.append(OxmlElement("w:pageBreakBefore"))
    d.add_paragraph("测试题目")
    d.add_heading("1　引言", 1)
    d.add_paragraph("正文。" * 30)
    d.add_heading("2　方法", 1)
    d.add_paragraph("正文。" * 30)
    page_break(d)
    d.add_paragraph("参考文献")
    d.add_paragraph("[1] 张三. 测试文献[J]. 测试学报, 2024, 1(1): 1-2.")
    page_break(d)
    bad = os.path.join(work, "pagebreak_bad.docx")
    d.save(bad)
    lines = check_pb(bad)
    if not any("[ERROR]" in ln and "非必要的强制换页 3 处" in ln for ln in lines):
        errs.append(f"每章另起页、参考文献前分页没有报 ERROR（应为 3 处）：{lines}")
    if not any("[ERROR]" in ln and "文末" in ln for ln in lines):
        errs.append(f"文末分页符没有报空白页：{lines}")
    lines = check_pb(bad, "--template")
    if not any("[WARN]" in ln and "非必要的强制换页" in ln for ln in lines) \
            or any("[ERROR]" in ln and "非必要" in ln for ln in lines):
        errs.append(f"--template 时多余分页应降为 WARN：{lines}")
    if not any("[ERROR]" in ln and "文末" in ln for ln in lines):
        errs.append(f"--template 时空白页仍应是 ERROR：{lines}")

    # 2. 必要的分页：封面后、目录前后（分页符和分节符两种写法）、横向页
    d = Document()
    for t in ("某某大学", "课程论文", "测试题目", "姓名：张三", "学号：2023012345"):
        d.add_paragraph(t)
    page_break(d)
    d.add_paragraph("目录")
    fp = d.add_paragraph()
    r = fp.add_run()
    fc = OxmlElement("w:fldChar")
    fc.set(_qn("w:fldCharType"), "begin")
    r._r.append(fc)
    it = OxmlElement("w:instrText")
    it.text = 'TOC \\o "1-3" \\h \\z \\u'
    fp.add_run()._r.append(it)
    fc2 = OxmlElement("w:fldChar")
    fc2.set(_qn("w:fldCharType"), "end")
    fp.add_run()._r.append(fc2)
    d.add_section(WD_SECTION.NEW_PAGE)
    d.add_heading("1　引言", 1)
    d.add_paragraph("正文。" * 30)
    s = d.add_section(WD_SECTION.NEW_PAGE)
    s.orientation = WD_ORIENT.LANDSCAPE
    s.page_width, s.page_height = s.page_height, s.page_width
    d.add_paragraph("宽表所在的横向页。")
    s = d.add_section(WD_SECTION.NEW_PAGE)
    s.orientation = WD_ORIENT.PORTRAIT
    s.page_width, s.page_height = s.page_height, s.page_width
    d.add_heading("2　结论", 1)
    d.add_paragraph("正文。" * 30)
    good = os.path.join(work, "pagebreak_good.docx")
    d.save(good)
    lines = check_pb(good)
    if lines:
        errs.append(f"封面后、目录前后、横向页的分页被误报：{lines}")
    return ["强制换页：" + e for e in errs]


def main():
    work = sys.argv[1] if len(sys.argv) > 1 else tempfile.mkdtemp(prefix="word-paper-selftest-")
    os.makedirs(work, exist_ok=True)
    failures = []

    sample = build_sample.build(work)
    code, out = check(sample)
    print("---- 示例论文 ----\n" + out)
    if "未发现问题" not in out:
        failures.append("示例论文没有通过检查（应为“未发现问题”）")
    failures += ["示例论文：" + e for e in xml_checks(sample)]

    bad1 = os.path.join(work, "bad1.docx")
    build_bad1(bad1)
    code, out = check(bad1)
    print("---- 违规论文 1 ----\n" + out)
    for c in ("TITLE_LEN", "ABSTRACT", "KEYWORDS", "ENGLISH", "HEADING_FORMAT", "HEADING_SEQ", "FONT_SPEC",
              "CAPTION_FORMAT", "TABLE_CAPTION_POS", "TABLE_CELL", "NOTE_END", "UNIT", "NUMBER", "PUNCT",
              "EQ_REF", "TABLE_NOT_3LINE", "PAGE_NUMBER", "STRUCTURE", "MATH_TEXT", "META_NOTE", "STIFF_STYLE"):
        if f"[{c}]" not in out:
            failures.append(f"违规论文 1 没查出 {c}")
    for frag in ("摘要中不应含有", "关键词 2 个", "用“；”分隔", "编号后应空 1 个汉字", "阿拉伯数字分级",
                 "标题末尾不加标点", "“结论”应编章编号", "表题放在了表格下方", "“同上”", "缺参考文献",
                 "25℃", "rpm", "3千5百", "～", "式(1)", "页码"):
        if frag not in out:
            failures.append(f"违规论文 1 的报告里缺少：{frag}")

    bad2 = os.path.join(work, "bad2.docx")
    build_bad2(bad2)
    code, out = check(bad2)
    print("---- 违规论文 2 ----\n" + out)
    for frag in ("缺中文摘要", "没有作者信息", "结论应排在参考文献之前"):
        if frag not in out:
            failures.append(f"违规论文 2 的报告里缺少：{frag}")

    # 改坏示例论文的字体：摘要内容改成宋体、正文改成黑体
    d = Document(sample)
    for p in d.paragraphs:
        if p.text.startswith("摘要："):
            for r in p.runs[1:]:
                r._element.rPr.find(qn("w:rFonts")).set(qn("w:eastAsia"), "宋体")
                r.font.size = Pt(10.5)
        if p.text.startswith("课外阅读是大学生"):
            for r in p.runs:
                if r._element.rPr is not None and r._element.rPr.find(qn("w:rFonts")) is not None:
                    r._element.rPr.find(qn("w:rFonts")).set(qn("w:eastAsia"), "黑体")
    mutated = os.path.join(work, "mutated.docx")
    d.save(mutated)
    code, out = check(mutated)
    print("---- 改坏字体的示例论文 ----\n" + out)
    for frag in ("摘要、关键词内容 五号楷体", "正文 小四宋体"):
        if frag not in out:
            failures.append(f"字体改坏后 FONT_SPEC 没报出：{frag}")

    failures += guard_checks()
    failures += ["分页：" + e for e in pagination_checks(work)]
    failures += figure_style_checks(work)
    failures += page_break_checks(work)
    failures += front_matter_checks(work)

    print("工作目录：", work)
    if failures:
        print("SELFTEST FAIL")
        for f in failures:
            print(" -", f)
        return 1
    print("SELFTEST PASS")
    return 0


if __name__ == "__main__":
    sys.exit(main())
