# Word 排版规范

## 总体原则

1. 最终文件必须为 `.docx` 格式。
2. 不要只给排版建议，必须实际生成 Word 文件。
3. 如果是根据已有的文档进行排版，则不要改变原文的核心内容、段落逻辑和表达语气。
4. 不要在正文中加入“根据用户要求”“AI 生成”“以下是整理后的内容”“这里插入图片”等过程性文字。
5. 文档最前面一律有全文标题（见“全文标题”一节）。
6. 如果原文已经有完整标题结构，应保留其结构并统一格式。
7. 如果原文开头有明显的总标题，把它设为全文标题；没有就按内容拟一个，交付时说明。
8. 如果用户提供了学校模板、课程模板或老师要求，应优先遵守模板。

---

## 页面设置

### 纸张

- 纸张大小：A4
- 页面方向：默认纵向

### 页边距

四边页边距必须等宽：

- 上：2.5 cm
- 下：2.5 cm
- 左：2.5 cm
- 右：2.5 cm

不设置装订线。

### 页眉页脚

1. 默认不添加页眉。
2. **一律在页脚居中插入页码**，不论篇幅长短：阿拉伯数字，五号，宋体 / Times New Roman。
   用 python-docx 生成时，保存前调用下面的 `add_page_number(doc)`（已有页码的节会跳过）：

```python
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt


def add_page_number(doc, size_pt=10.5):
    """每一节的页脚居中插入页码（PAGE 域），五号宋体 / Times New Roman。已有页码的节跳过。"""
    for section in doc.sections:
        footer = section.footer
        if any((it.text or "").strip().upper().startswith("PAGE")
               for it in footer._element.iter(qn("w:instrText"))):
            continue
        p = footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run()
        run.font.size = Pt(size_pt)
        run.font.name = "Times New Roman"
        rpr = run._element.get_or_add_rPr()
        rfonts = rpr.find(qn("w:rFonts"))
        if rfonts is None:
            rfonts = OxmlElement("w:rFonts")
            rpr.insert(0, rfonts)
        rfonts.set(qn("w:eastAsia"), "宋体")
        for kind, text in (("begin", None), (None, " PAGE "), ("separate", None), (None, "1"), ("end", None)):
            if kind:
                el = OxmlElement("w:fldChar")
                el.set(qn("w:fldCharType"), kind)
            elif text.strip() == "PAGE":
                el = OxmlElement("w:instrText")
                el.set(qn("xml:space"), "preserve")
                el.text = text
            else:
                el = OxmlElement("w:t")
                el.text = text
            run._element.append(el)
```

3. 封面如存在，不显示页码。
4. 不要因为页码导致正文、图片或表格错位。

---

## 全文标题

文档最前面一律有全文标题。

| 项目 | 格式 |
|---|---|
| 标题 | 黑体，小二（18 pt），居中，不加粗，不编号，段后 12 磅 |
| 副标题（可选） | 另起一行，前加破折号“——”，黑体四号（14 pt），居中 |
| 信息行（可选） | 姓名、学号、班级、课程、日期等，楷体小四（12 pt），居中，放在标题下 |

- 原文开头已有总标题：保留原文字，按上表设成全文标题。
- 原文没有标题：用户给了题目就用原题目；没给就按内容拟一个不超过 25 字的题目，交付时说明是拟的。
- 全文标题不设大纲级别、不进目录，一级标题仍从“一、”开始。
- 有封面或模板时按模板，标题不重复出现。

python-docx 生成：

```python
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Pt

def add_title(doc, title, info=None):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_after = Pt(4 if info else 12)
    r = p.add_run(title)
    r.font.name = "Times New Roman"; r.font.size = Pt(18); r.font.bold = False
    r._element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), "黑体")
    if info:
        ip = doc.add_paragraph(); ip.alignment = WD_ALIGN_PARAGRAPH.CENTER
        ip.paragraph_format.space_after = Pt(12)
        r = ip.add_run(info); r.font.size = Pt(12)
        r._element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), "楷体")
```

---

## 字体与字号

### 正文

中文正文格式：

- 字体：宋体
- 字号：五号

英文、数字、变量、单位格式：

- 字体：Times New Roman
- 字号：与所在中文内容保持一致

### 一级标题

一级标题格式：

- 字体：宋体
- 字号：小三
- 加粗
- 建议左对齐
- 全文保持统一

一级标题示例：

```text
一、实验目的
二、实验原理
三、数据记录与处理
```

### 二级标题

二级标题格式：

- 字体：黑体
- 字号：小四
- 不加粗
- 左对齐
- 全文保持统一

二级标题示例：

```text
（一）实验仪器
（二）实验步骤
（三）误差来源
```

### 三级及以下标题

如果原文存在三级及以下标题，可按以下方式处理：

- 字体：黑体
- 字号：五号
- 不加粗
- 必须全文统一

建议格式：

```text
1. 数据测量
2. 数据计算
3. 结果分析
```

---

## 段落格式

正文段落要求：

1. 首行缩进 2 个中文字符。
2. 两端对齐。
3. 行距使用 1.5 倍，全文统一。
4. 段前、段后间距保持一致。
5. 不要出现连续多个空行。
6. 不要使用大量空格进行手动对齐。
7. 不要使用回车制造分页效果。
8. 不加非必要的分页符（见“分页与版面控制”）。
9. 标题不能单独出现在页面最后一行。
10. 标题与正文之间保持适当间距，不要过密或过空。

---

## 标题编号规则

默认采用中文层级编号：

一级标题：

```text
一、二、三、四……
```

二级标题：

```text
（一）（二）（三）……
```

三级标题：

```text
1. 2. 3. ……
```

四级标题：

```text
（1）（2）（3）……
```

如果原文已经使用了完整编号体系，例如：

```text
1
1.1
1.1.1
```

则可以保留原编号体系，但必须保证全文统一。

---

## 重点内容标注

### 标注方式

重点内容使用浅蓝色标注。

可以使用以下两种方式之一：

1. 浅蓝色文字颜色
2. 浅蓝色底纹

优先推荐使用浅蓝色颜色，因为更适合突出重点。

### 标注要求

1. 重点内容不需要加粗。
2. 不要使用红色、黄色、绿色等其他颜色替代浅蓝色。
3. 不要同时使用浅蓝色和加粗。
4. 重点标注内容不得超过全文总内容的 20%。
5. 不要整段、整页、整表大面积标注。
6. 只标注真正重要的关键词、关键结论、核心概念、关键数据或重要句子。
7. 标注后必须检查视觉效果，确保整体清爽、统一、不花哨。

### 可标注内容类型

适合浅蓝色标注的内容包括：

- 核心结论
- 重要定义
- 关键数据
- 实验结果
- 公式中的关键结果
- 报告中的主要观点
- 需要老师重点看到的内容

不适合标注的内容包括：

- 整个自然段
- 大段背景介绍
- 普通叙述性文字
- 表格中的全部内容
- 图片说明全文

---

## 表格格式

所有表格必须使用 Word 原生表格，不得使用截图，并且一律排成**三线表**。用户或模板规定了别的表格样式时按模板。只用来排版的无边框表（比如并排放两张图）不受本节约束。

### 三线表的线

| 线 | 位置 | 粗细 |
|---|---|---|
| 顶线 | 表格最上沿 | 1.5 磅 |
| 栏目线 | 表头与表身之间 | 0.75 磅 |
| 底线 | 表格最下沿 | 1.5 磅 |
| 分组线 | 二级表头里，上层合并格的下沿，只跨它管的那几列 | 0.5 磅 |
| 合计线 | “合计 / 平均”行的上沿，可选 | 0.5 磅 |

1. 除上面几条以外，没有竖线，没有其他横线。
2. 不加底纹、隔行色、彩色字、斜线表头。
3. 线全部用**黑色单实线**。
4. **所有表格都是三线表，没有例外。**数据表、参数表、对比表、测试用例表、附录里的表都算。

### 禁止：所有“看起来像双线”的做法

| 做法 | 为什么不行 |
|---|---|
| 线型设成双线（double）、粗细线组合、虚线、点线 | 直接画出双线或花线 |
| 设置单元格间距 | 每个单元格各画一圈，所有线都变成两条 |
| 套用内置表格样式（网格型、浅色列表、网格表、清单表等） | 首行、末行、镶边行的条件格式会自动加线、加底纹 |
| 不指定样式，沿用文档默认表格样式 | 模板的默认表格样式经常带线 |
| 在单元格段落上加段落边框补线 | 和表格线叠成双线 |
| 只有顶线和底线，没有栏目线 | 那是“双线”，不是三线表 |

### 用 python-docx 生成时

建表后一律调用下面的函数。它会套用“普通表格”样式、关闭条件格式、去掉单元格间距、底纹和段落边框，再画三条单实线：

```python
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt
from docx.enum.table import WD_TABLE_ALIGNMENT


def _border(tag, val="nil", sz=0):
    el = OxmlElement(tag)
    el.set(qn("w:val"), val)
    if val == "single":
        el.set(qn("w:sz"), str(sz))
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), "000000")
    return el


def make_three_line(doc, table, header_rows=1):
    """把 python-docx 表格改成三线表：普通表格样式、关闭条件格式、无单元格间距，
    顶底线 1.5 磅、栏目线 0.75 磅，全部单实线，其余线全部去掉。"""
    tblPr = table._tbl.tblPr
    table.style = doc.styles["Normal Table"]          # 不继承模板默认表格样式
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    order = ["tblStyle", "tblpPr", "tblOverlap", "bidiVisual", "tblStyleRowBandSize", "tblStyleColBandSize",
             "tblW", "jc", "tblCellSpacing", "tblInd", "tblBorders", "shd", "tblLayout", "tblCellMar", "tblLook"]

    def put(el):                                       # 按 schema 顺序放入 tblPr
        for old in tblPr.findall(el.tag):
            tblPr.remove(old)
        idx = order.index(el.tag.split("}")[1])
        for child in tblPr:
            name = child.tag.split("}")[1]
            if name in order and order.index(name) > idx:
                child.addprevious(el)
                return
        tblPr.append(el)

    for cs in tblPr.findall(qn("w:tblCellSpacing")):  # 单元格间距会造成双线
        tblPr.remove(cs)
    borders = OxmlElement("w:tblBorders")
    for tag, val, sz in (("top", "single", 12), ("left", "nil", 0), ("bottom", "single", 12),
                         ("right", "nil", 0), ("insideH", "nil", 0), ("insideV", "nil", 0)):
        borders.append(_border(f"w:{tag}", val, sz))
    put(borders)
    look = OxmlElement("w:tblLook")                    # 关闭首行/末行/镶边等条件格式
    look.set(qn("w:val"), "0000")
    for k, v in (("firstRow", "0"), ("lastRow", "0"), ("firstColumn", "0"), ("lastColumn", "0"),
                 ("noHBand", "1"), ("noVBand", "1")):
        look.set(qn(f"w:{k}"), v)
    put(look)
    tc_order = ["cnfStyle", "tcW", "gridSpan", "hMerge", "vMerge", "tcBorders", "shd", "noWrap", "tcMar",
                "textDirection", "tcFitText", "vAlign", "hideMark"]
    for ri, row in enumerate(table.rows):
        for cell in row.cells:
            tcPr = cell._tc.get_or_add_tcPr()
            for old in tcPr.findall(qn("w:tcBorders")) + tcPr.findall(qn("w:shd")):
                tcPr.remove(old)
            if ri == header_rows - 1:                  # 栏目线
                tcb = OxmlElement("w:tcBorders")
                tcb.append(_border("w:bottom", "single", 6))
                idx = tc_order.index("tcBorders")
                nxt = next((c for c in tcPr if c.tag.split("}")[1] in tc_order
                            and tc_order.index(c.tag.split("}")[1]) > idx), None)
                nxt.addprevious(tcb) if nxt is not None else tcPr.append(tcb)
            for p in cell.paragraphs:                  # 段前段后 0，去掉段落边框
                p.paragraph_format.space_before = Pt(0)
                p.paragraph_format.space_after = Pt(0)
                pPr = p._p.pPr
                if pPr is not None:
                    for b in pPr.findall(qn("w:pBdr")):
                        pPr.remove(b)
```

用法：`t = doc.add_table(rows=..., cols=...)`，填好内容后 `make_three_line(doc, t, header_rows=1)`。有二级表头时 `header_rows=2`，并在上层合并格下沿另加 0.5 磅（sz=4）的分组线。

### 表格整体

1. 表格居中，不超过正文区域，不超出页边距。
2. 总宽按内容定，介于正文区宽的 60% 和 100% 之间（A4、2.5 cm 边距时为 9.6～16 cm）。列数 ≥5 或有长文字列时占满正文宽。两三列的短表不要拉满。
3. 列宽按每列最长内容的长度比例分配（汉字算 1，西文和数字算 0.55）。每列不窄于 1.8 cm，表头不能被挤成一字一行。
4. 表格内容不得重叠、遮挡或溢出。
5. 行不允许跨页断开；表格跨页时表头行在每页重复。半页以内的短表整张不跨页。
6. 表太宽时依次处理：缩短表头，拆表，把该页设为横向。

### 表格文字

表格中文字格式：

- 中文：宋体
- 英文和数字：Times New Roman
- 字号：五号；行多列多时可用小五号
- 行距：单倍
- 段前、段后：均为 0
- 单元格内边距：上下 0.1 cm，左右 0.19 cm
- 垂直对齐：居中

不要在表格文字后面加段后间距，否则每一行文字下面都会多出一截空白。用 python-docx 生成文档时，默认模板会给每个段落加 10 磅段后间距，单元格里的段落会继承它，必须显式设为 0（同时把 Normal 样式的段前段后设为 0）。

### 对齐与内容

1. 数字列、短标识列（6 字以内）居中，同一列小数位数一致。
2. 长文字列（说明、结论、备注）左对齐。
3. 空单元格填“—”，不留白。
4. 一个单元格只放一件事，超过两行的说明移到表注或正文。

### 表头

1. 表头居中，不加粗（三线表靠线区分层级，加粗显得重）。
2. 单位尽量写入表头，表身只放数字。
3. 需要分组时用二级表头：上层合并单元格写组名，下沿加 0.5 磅分组线，只跨本组的列；不分组的列在两层表头间纵向合并。

示例：

```text
时间/s
电压/V
长度/cm
平均值
相对误差/%
```

### 表题与表注

表题放在表格上方，用 Word 题注插入（见“题注与交叉引用”），格式为：

```text
表 1 实验原始数据记录
表 2.1 数据处理结果（按章编号时）
```

表题格式：

- 居中
- 楷体
- 五号
- 段前 6 磅、段后 3 磅，与下段同页

表注放在表格下方，以“注：”开头，宋体小五或五号，左对齐，不缩进。表格和后面正文之间留约 6 磅，用段落间距实现，不用空行。

---

## 图片格式

所有图片应清晰、居中、比例正确。

### 图片要求

1. 图片居中。
2. 图片不得超过正文区域宽度。
3. 图片必须保持原始比例，不得拉伸变形。
4. 图片不得遮挡文字。
5. 图片不得漂浮到错误位置。
6. 图片不应过度放大导致模糊。
7. 图片环绕方式建议使用“嵌入型”或“上下型”。

### 图题

图题放在图片下方，用 Word 题注插入（见“题注与交叉引用”），格式为：

```text
图 1 实验装置示意图
图 3.2 数据变化曲线（按章编号时）
```

图题格式：

- 居中
- 楷体
- 五号

### 自己画的图：像人做的图，不像 AI 模板

自己用 matplotlib、Excel 等画的统计图、框图、流程图，按下面做。参考依据：CY/T 171—2019《学术出版规范 插图》、Nature 作图指南，以及中文期刊的图件要求。

| AI 模板的样子 | 应该的样子 |
|---|---|
| 砖红配藏青等“设计感”配色，每组、每个框换一种颜色 | 用户选定的配色方案（见下），颜色只用来分组；曲线带不同符号（■●▲），黑白打印也分得清 |
| 数值标签、注释文字跟柱子同色 | 图中文字一律黑色 |
| 图上方加粗标题“(a) ××对比” | 图里不写标题；图号图题用题注放在图下，分图题“(a) ××”放在分图下方 |
| 彩色“−28.6%”箭头注释、图底一段灰色说明 | 变化幅度写进正文，说明写进图注 |
| 圆角框、浅色底、彩色边框、阴影、彩色箭头 | 直角框，0.75 磅黑线，白底黑字，黑色实心箭头；强调用加粗边框或虚线框 |
| 只留左下两条轴，配点状网格线 | 四边封闭坐标框，刻度朝内，不画网格线 |
| 图例带边框、底色 | 图例无边框，放在图内空白处 |
| 纵轴写“数值”，两种单位共用一根轴 | 标目写“量的符号/单位”，如“$U$/V”，量符号斜体；单位不同就分成两幅分图 |

其他要求：

- 按印到纸上的宽度作图（单幅 8～12 cm），图中文字与表格内容同字号（五号），中文宋体，西文 Times New Roman。
- 曲线 1 磅，坐标轴和框线 0.75 磅。
- **配色由用户选**，作图前问一次，整篇文档统一：
  - 黑白灰：黑线白底，柱子用白、浅灰、深灰、斜线填充，曲线靠线型区分。打印最清楚。
  - 灰色加一种主色：要突出的那组用雾蓝 #6FA0CC，其余柱子用由浅到深的灰，其余曲线用黑色。
  - 彩色：低饱和的“雾蓝杏橙”色板 #6FA0CC、#F0A472、#82BE9E、#E6C661、#A895CF、#E58D8B、#86C4D4。曲线可用原色或略深一点；柱子、面积再往白色调淡，保持柔和。
  - 用户说过或模板有规定就不问；没法问时用黑白灰，交付时说明。
  - 不管哪种：文字黑色，曲线带不同符号；不用深蓝（藏青、海军蓝、#0072B2、matplotlib 默认 #1f77b4），不用 Excel 默认配色、彩虹色、大面积高饱和红绿；一张图不超过 5 种颜色。
- 不用 3D、渐变、装饰图标、饼图。

matplotlib 可以直接用这组设置：

```python
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib import rcParams

rcParams.update({
    "font.family": ["Times New Roman", "Songti SC"],   # Windows 上第二项换成 "SimSun"
    "mathtext.fontset": "stix", "font.size": 10.5,
    "axes.linewidth": 0.75, "axes.grid": False,
    "axes.spines.top": True, "axes.spines.right": True,
    "xtick.direction": "in", "ytick.direction": "in", "xtick.top": True, "ytick.right": True,
    "lines.linewidth": 1.0, "lines.markersize": 4,
    "axes.prop_cycle": matplotlib.cycler(color=["black"] * 4, linestyle=["-", "--", "-.", ":"]),
    "patch.edgecolor": "black", "patch.force_edgecolor": True,
    "legend.frameon": False,
    "savefig.dpi": 600, "figure.constrained_layout.use": True,
})
fig, ax = plt.subplots(figsize=(12 / 2.54, 7.4 / 2.54))   # 宽 12 cm，插入 Word 时也设 12 cm
ax.plot(t, u, marker="s", label="测量值")
ax.set_xlabel("$t$/ms"); ax.set_ylabel("$U$/V"); ax.legend()
fig.savefig("curve.png")
```

---

## 题注与交叉引用

图号、表号以及正文里的“如图 3.2 所示”，一律用 Word 的题注和交叉引用生成，不手打。删掉或插入一张图以后，全选按 F9 更新域，后面所有编号和正文引用会一起改过来，避免数错、引错图。

### 编号方式

| 文档 | 编号 | 例子 |
|---|---|---|
| 毕业论文、课程论文、文献综述、开题/结题报告，以及任何 ≥10 页的文档 | 按章编号 | 图 3.16、表 4.2 |
| 实验报告、作业、10 页以内的短文档 | 全文连续编号 | 图 1、表 2 |

图和表各自独立编号。“摘要”“目录”“参考文献”“致谢”“附录”不占章号。

### 操作

1. **题注**：引用 → 插入题注，标签选“图”或“表”；按章编号时在“编号”里勾选“包含章节号”。前提是一级标题使用“标题 1”样式。
2. **手写编号的一级标题**（如“一、引言”）：Word 的“包含章节号”取不到数字，改用域代码。每个一级标题里放隐藏的 `{SEQ 章 \h}`，题注写成 `图 {SEQ 章 \c}.{SEQ 图 \s 1}`。
3. **交叉引用**：引用 → 交叉引用，引用类型选“图”或“表”，引用内容选“只有标签和编号”。
4. **python-docx 生成**：题注写成 SEQ 域，“标签 + 编号”包在 `_Ref` 书签里；正文写 `REF _Ref… \h` 域。缓存结果要填成正确编号，这样不更新域也能正确显示。
5. **交付前**：全选按 F9 更新域，确认没有“错误！未找到引用源”。

---

## 参考文献与引用

参考文献按 GB/T 7714—2025《信息与文献 参考文献著录规则》的顺序编码制著录。该标准 2025-12-02 发布，2026-07-01 起实施，全部代替 2015 版；学校或期刊模板明确要求 2015 版时按模板。正文引用一律用交叉引用，不手打 [1]，这样调整顺序、增删文献后，全选按 F9 即可重排。

### 正文引用

1. 引用放在所指内容后、句末标点前，方括号和数字一起设为上标。
2. 同一处引多篇用逗号隔开，如 [1,3]；连续 3 篇及以上写成范围，如 [2-4]。
3. 作句子成分时不上标，如“见文献[3]”。
4. 序号按正文首次引用的先后分配。

### 交叉引用的做法

1. 文献序号用 SEQ 域，书签只包住数字。正文引用为 `{REF 书签 \h}`，方括号作为普通文字写在正文里。不用 Word 编号列表的原因是：编号列表交叉引用只能取到带括号的“[1]”，多篇合并会变成“[1][3]”，不符合国标。
2. 在 Word 里手工添加：
   - 在文献表的数字上用“插入 → 书签”加书签。
   - 在正文用“引用 → 交叉引用”，引用类型选“书签”，引用内容选“书签文字”。
   - 把插入的结果连同方括号设为上标。
3. 交付前全选按 F9，确认没有“错误！未找到引用源”。

### 参考文献表格式

- 标题为“参考文献”，格式同一级标题，不编号；接着前文排，不另起一页（模板要求时除外）。
- 序号 [1] [2] [3]……顶格，与正文首次引用顺序一致。
- **不首行缩进，悬挂缩进 2 字符**（100 条以上用 2.5 字符），左缩进等于悬挂量。
- 序号后用一个制表符，制表位设在悬挂缩进处，各条文字左端对齐，续行与第一行文字对齐。
- 中文宋体、西文 Times New Roman，五号，两端对齐，段前段后 0。
- 著录规则见下一节。
- 只列真实存在、正文确实引用了的文献。

最常见的错误：文献条目继承了正文的“首行缩进 2 字符”，序号被缩进去，续行顶到最左边。

### GB/T 7714—2025 著录要点

与 2015 版相比必须改掉的写法：

| 项目 | 2015（不要再用） | 2025 |
|---|---|---|
| 西文作者姓 | 全大写 EINSTEIN A | 只首字母大写 Einstein A |
| 文献类型标识 | 任选 | 必备，只有标准可省 |
| 引用日期 | 各类电子资源都写 | 只有网络资源写 |
| DOI | 数字对象唯一标识符 | 永久标识符（DOI、CSTR 等），放在最后、网址之后；网址已含 DOI 不重复 |
| [EB] | 电子公告 | 网站、网页 |
| 标准 | 责任者. 标准名: 标准号[S]. | 标准编号 标准名称[S].（类型标识可省） |
| 会议论文 | 析出于论文集 | 作者.题名[C]//会议名称,会议年份:页码. |
| 引文页码 | 多为任选 | 引用了具体页时有则必备 |

文献类型代码：图书 M，期刊 J，报纸 N，会议录 C，学位论文 D，报告 R，标准 S，专利 P，网站/网页 EB，档案 A，地图 CM，数据集 DS，预印本 PP（新增），汇编 G，计算机程序 CP，数据库 DB，其他 Z。载体代码：OL、CD、DK、MT、MM（缩微资料，新增）。网上获取的写成 [J/OL]、[EB/OL] 等。

其他规则：

- 责任者 3 个以内全写，超过 3 个写前 3 个加“,等”或“, et al.”。
- 西文名写成“姓 名缩写”，缩写不加点，如 Smith J A。
- 汉语拼音人名姓全大写、名可缩写，如 LI J N。
- 著录用符号一律半角。中文条目符号后不加空格，西文条目加一个空格，全表一致。

常用格式：

```text
期刊      作者.题名[J].刊名,年,卷(期):起止页码.
图书      作者.书名[M].版本.出版地:出版者,出版年:引文页码.
学位论文  作者.题名[D].学位授予单位所在地:学位授予单位,学位授予年:引文页码.
会议录    作者.题名[C]//会议名称,会议年份:引文页码.
报告      作者.题名:报告编号[R].发布日期:引文页码.
标准      标准编号 标准名称[S].
网页      作者.题名[EB/OL].(创建或修改日期)[引用日期].获取和访问路径.
数据集    作者.题名[DS/OL].版本.发布平台(发布或修改日期)[引用日期].获取和访问路径.永久标识符.
预印本    作者.题名[PP/OL].版本.出版平台(创建或修改日期)[引用日期].获取和访问路径.永久标识符.
```

示例（内容虚构，只看格式）：

```text
[1] 张三,李四,王五,等.阶跃响应法测量RC电路时间常数[J].大学物理,2020,39(2):45-48.
[2] Smith J A, Lee K. Time-constant estimation in first-order circuits[J/OL]. Measurement, 2021, 172: 108-115. https://doi.org/10.1016/j.example.2021.108.
[3] 赵六.电子测量误差分析[M].2版.北京:科学出版社,2019:33-40.
[4] GB/T 2900.1—2008 电工术语 基本术语[S].
[5] 某某大学物理实验中心.RC电路实验指导[EB/OL].(2024-03-01)[2026-10-08].https://example.edu.cn/rc.html.
```

---

## 公式格式

所有公式必须为 Word 可编辑公式，不能是图片，也不能用普通文字拼。**一律用 LaTeX 写，转成 Word 公式（OMML）。**

### 公式要求

1. 单独成行的公式居中；正文里夹着的式子（如“其中 ζ = R_Σ/R_cr ≈ 0.79”）也要是 Word 公式，不能用普通文字加字体下标拼，否则 Word 会画波浪线，字体、上下标位置都不对。
2. 带等号、上下标、分式、根号、希腊字母的式子，哪怕很短（z = 1.96），都按公式处理。
3. 公式中的变量、字母、数字使用 Times New Roman 或 Word 公式默认字体。
4. 上标、下标、分式、根号、希腊字母等必须显示正确。
5. 不得出现乱码、错位或符号缺失。
6. 公式与正文之间保持适当间距。

### 公式编号

如果需要编号，公式编号放在右侧，格式为：

```text
（1）
（2）
（3）
```

正文引用公式时，使用：

```text
由式（1）可得……
```

### 用 LaTeX 生成 Word 公式

pandoc 能把 LaTeX 转成 Word 公式（OMML），python-docx 再把它插进段落。单独成行的公式和正文里的行内式子用同一个函数：

```python
import copy, os, subprocess, tempfile, zipfile
from docx.oxml import parse_xml

M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"

def latex_to_omml(latex):
    with tempfile.TemporaryDirectory() as d:
        src, out = os.path.join(d, "eq.md"), os.path.join(d, "eq.docx")
        open(src, "w", encoding="utf-8").write(f"$${latex}$$\n")
        subprocess.run(["pandoc", src, "-o", out], check=True)
        xml = zipfile.ZipFile(out).read("word/document.xml")
    return parse_xml(xml).find(f".//{{{M_NS}}}oMath")

p = doc.add_paragraph()
p.add_run("其中")
p._p.append(latex_to_omml(r"\zeta = R_\Sigma / R_{\mathrm{cr}} \approx 0.79"))   # 行内公式
p.add_run("。")
```

- 写 LaTeX 的 Python 字符串一律加 r 前缀，否则 `\tau`、`\approx` 会变成制表符、响铃符。
- 描述性下标排正体：`R_{\mathrm{cr}}`、`U_{\mathrm{in}}`；变量下标（`x_i`）排斜体。
- 单独成行的公式：段落设居中制表位和右对齐制表位，写成“\t公式\t（1）”，编号就在最右端。
- 手头没有 pandoc 时，在 Word 里用“插入 → 公式 → LaTeX”输入，再切换成“专业型”。

---

## 目录要求

**要不要封面、目录，页码从哪页开始，先问用户**；用户给了模板就按模板（模板有封面、目录就保留）。没法问时：不加封面，10 页以上加目录，正文第一页为 1。

目录要求：

1. 使用 Word 自动目录（TOC 域），不手打。
2. 目录最多显示到三级标题。
3. 目录标题为“目录”，居中；条目带点线，页码右对齐。
4. 生成后必须更新域；用 python-docx 生成时在 settings.xml 加 `<w:updateFields w:val="true"/>`，Word 打开时会提示更新。

封面：学校名、文档类别（如“实验报告”）、题目、信息栏（课程、姓名、学号、指导教师……）、日期；没有的项不写，不写“待填写”。

封面、目录、正文分节，页码按用户选的起点编：

- 正文第一页为 1（默认）：封面、目录所在节的页脚不放页码，正文节页脚放 PAGE 域，并在正文节的 sectPr 里加 `<w:pgNumType w:start="1"/>`。
- 从目录页起编：封面节不放页码，目录节从 1 起，正文接着编。
- 从封面起编：各节连续编号。

python-docx 分节和重新起编：

```python
from docx.enum.section import WD_SECTION
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

# 写完封面（或目录）后另起一节
doc.add_section(WD_SECTION.NEW_PAGE)

# 全部写完后：前面几节不显示页码，正文节从 1 起
body = doc.sections[-1]
for sec in doc.sections:
    sec.footer.is_linked_to_previous = False
pg = OxmlElement("w:pgNumType"); pg.set(qn("w:start"), "1")
body._sectPr.find(qn("w:cols")).addprevious(pg)
```

---

## 实验报告类文档要求

如果用户提供的是实验报告，应优先整理为以下结构：

```text
一、实验目的
二、实验仪器
三、实验原理
四、实验内容与步骤
五、数据记录与处理
六、误差分析
七、思考题
八、实验总结
```

### 实验原理

1. 原理表述应逻辑清晰。
2. 公式必须可编辑。
3. 如有原理图，应插入图片并添加图题。
4. 不要把实验原理写成口语化说明。

### 数据记录与处理

1. 必须保留原始数据表。
2. 数据表格必须排版清楚。
3. 小数位数应统一。
4. 单位必须清楚。
5. 计算过程中的公式、代入数据、计算结果应分层呈现。

### 误差分析

误差分析不能只写一句“存在人为误差”。

应从以下角度展开：

1. 仪器误差
2. 读数误差
3. 环境误差
4. 操作误差
5. 理论模型近似带来的误差
6. 数据处理方法造成的误差

### 思考题

1. 思考题题目应保持原题原意。
2. 不要擅自改写题目。
3. 答案应完整、清晰、有逻辑。
4. 不要出现“这个问题可以这样回答”等提示性语言。

---

## 代码内容格式

如果文档中包含代码，应按以下格式处理：

1. 使用等宽字体，例如 Consolas。
2. 字号可设为小五号。
3. 保持原代码缩进。
4. 不要自动替换代码中的英文标点。
5. 不要让代码行超出页面边界。
6. 如代码较长，可使用浅灰色底纹或边框。
7. 不要改变代码逻辑。

---

## 分页与版面控制

1. 不要使用连续回车制造空白。
2. 一级标题接着前文排，不另起一页（模板要求时除外）。
3. 删除多余空白页。
4. 避免标题单独留在页末。
5. 避免表格被不合理拆分。
6. 避免图片和图题分离。
7. 避免表题和表格分离。

### 强制换页：非必要不用

强制换页指手动分页符、段落或样式上的“段前分页”、另起一页的分节符。它们会在上一页底部留下空白，内容一改，空白的位置也跟着乱，所以默认一律不用，让内容自然往下排。

可以另起一页的只有这些：

1. 封面之后（用分节符，方便封面不显示页码、正文从 1 起编）。
2. 目录前后（目录单独一页）。
3. 横向页前后：宽表必须用横向页时，前后各一个分节符。
4. 模板或用户明确要求的分页，例如学校模板要求每章另起一页。

下面这些都不许：

- 每章、每个一级标题另起一页，或者给标题样式设“段前分页”；
- 摘要、参考文献、致谢、附录另起一页；
- 为了把图表或标题挪到下一页插分页符：标题设“与下段同页”，图表放不下交给分页处理（略缩图、把后文挪上来、长表跨页拆开）；
- 用连续回车把内容顶到下一页；
- 文末的分页符、连续两个分页，它们会多出空白页。

整理现成文档时：不新增上面不许的分页；原文里造成空白页的分页（文末分页、连续分页、回车凑页）删掉；原文作者有意设的其他分页保留，交付时告诉用户哪些分页可以去掉。
8. 如果表格过宽，优先调整列宽和字号；仍然无法容纳时，可将该页设置为横向。
9. 保证整篇文档视觉整洁、清爽、统一。

---

## 最终检查清单

生成 `.docx` 文件后，必须检查以下项目：

1. 页面是否为 A4。
2. 四边页边距是否均为 2.5 cm。
3. 中文正文是否为宋体五号。
4. 一级标题是否为宋体小三加粗。
5. 二级标题是否为黑体小四不加粗。
6. 最前面是否有全文标题（黑体小二居中）。
6a. 正文里的式子是否都是 Word 公式，没有手打的式子和 LaTeX 残留（$…$、\frac）。
7. 重点内容是否使用浅蓝色。
8. 重点内容是否未加粗。
9. 重点标注是否不超过全文 20%。
10. 表格是否为 Word 原生三线表（顶底线 1.5 磅、栏目线 0.75 磅、无竖线、无底纹）。
11. 表格是否居中、宽度合适且未超出页边距，表格内文字的段前段后是否为 0。
11a. 图表编号是否为题注、正文引用是否为交叉引用，论文和长文档是否按章编号，更新域后是否没有“错误！未找到引用源”。
11b. 文献引用是否为指向文献序号的交叉引用（上标、[1,3]/[2-4] 合并），参考文献是否悬挂缩进 2 字符、不首行缩进、序号顶格，是否每条都被引用，著录是否符合 GB/T 7714—2025。
12. 图片是否居中、清晰、未变形。
13. 公式是否可编辑且显示正常。
14. 标题编号是否统一。
15. 是否有页码（页脚居中），页码是否正常。
16. 是否没有多余空白页。
17. 是否没有 AI 生成痕迹、任务说明或过程说明。
18. 整体版面是否适合直接提交。

---

## 交付要求

最终必须交付：

```text
排版完成的 .docx 文件
```

文件命名应清晰，例如：

```text
排版完成版.docx
课程名_文档标题_姓名.docx
实验报告_排版完成版.docx
```

如果用户要求同时导出 PDF，则同时生成：

```text
排版完成版.docx
排版完成版.pdf
```

---

## 禁止行为

不得执行以下操作：

1. 不得只提供排版建议而不生成文件。
2. 不得擅自改写正文内容。
3. 不得删除用户原有重要内容。
4. 不得缺少全文标题（见“全文标题”一节）。
5. 不得将公式截图化。
6. 不得将表格截图化。
7. 不得大面积使用浅蓝色标注。
8. 不得让重点标注超过全文 20%。
9. 不得在最终文档中出现 AI 痕迹。
10. 不得留下调试信息、代码注释、任务说明或提示词。
11. **严禁小字注释、备注、声明**：“注：本报告严格按照用户要求生成”“本报告缺少了数据”“（以上为模拟数据）”“本文仅供参考”这类交代生成过程、缺什么的句子，正文、图表下、页脚、文末都不许有。缺的东西在交付时告诉用户，不写进文档。
12. **不得添加非必要的强制换页**：每章、摘要、参考文献、致谢、附录不另起一页，不为挪图表插分页符，不留空白页；只有封面后、目录前后、横向页和模板或用户要求时才分页（见“强制换页：非必要不用”）。

---

## 执行口径

当用户要求进行 Word 排版时，直接执行以下目标：

```text
读取用户提供的文档或文本内容，按照本 Skill 中的页面、字体、标题、段落、重点标注、表格、图片、公式和检查要求完成 Word 排版，最终生成可编辑的 .docx 文件。
```
