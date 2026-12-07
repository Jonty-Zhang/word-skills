# word-academic

严格按国家标准写学术论文的 Word skill，适用于期刊投稿和要求严格按国标排版的论文。结构、编号、图表、公式、量和单位、参考文献、字体字号都对照国标条款检查，字号也严格按 GB/T 7713.2 附录 B（期刊排印字号）。

姊妹 skill：
- [word-paper](../word-paper/)：课程论文版。国标的硬性要求不变，字号放大到课程论文常用的版式，语言更平实。
- [word-report](../word-report/)：实验报告、课程报告、汇报稿。

## 依据的标准

| 标准 | 管什么 |
|---|---|
| GB/T 7713.2—2022《学术论文编写规则》 | 组成部分、章节编号、插图、表格、数学式、量和单位、数字、注释、附录 B 字体字号 |
| GB/T 7714—2025《信息与文献 参考文献著录规则》 | 文献著录、正文标注 |
| GB 3100～3102、GB/T 15835、GB/T 15834 | 量和单位、数字用法、标点 |

学位论文（毕业论文）按 GB/T 7713.1—2025，不在本 skill 范围内。

## 它保证什么

- **结构**：题名、作者信息、摘要、关键词、英文题名/摘要/关键词、0 引言 … 结论、致谢、参考文献、附录。
- **编号**：0　引言、1、2.1、3.2.1。编号后空 1 个汉字，不超过 4 级。图、表、式全文连续编号：图1、表1、式(1)。
- **图表**：图题在图下，表题在表上，格式“图1　题名”。表格一律三线表，栏目写“量/单位”，不用“同上”。
- **公式**：Word 可编辑公式，用 pandoc 从 LaTeX 转换。编号右对齐，附“式中：”说明。
- **参考文献**：GB/T 7714—2025 顺序编码制。正文是上标交叉引用，文献表小5号、悬挂缩进。
- **字体字号**：严格按附录 B。题名小2号黑体，作者小4号楷体，摘要小5号仿宋，章标题小4号黑体，正文5号宋体，图表题小5号黑体。
- **页码**：一律加，页脚居中。
- **不强制换页**：只有封面后、目录前后、横向页和模板要求时才另起一页；每章、参考文献、附录都接着排，不留空白页。
- **插图**：像人做的期刊插图，不像 AI 模板。四边坐标框、刻度朝内，曲线带不同符号，框图直角细黑线；配色由用户在黑白灰、灰色加一种主色、低饱和彩色里选；不用深蓝，柱子用柔和的淡色；按 CY/T 171—2019 标注标目和图例。
- **分页**：图表在本页放不下时，不让本页留大块空白。依次尝试略微缩图、把后文挪到图表前、长表拆成“表×（续）”，改动都会列出来。
- **检查**：`check_docx.py` 逐条对照条款报告问题，每条都标出条款号。

## 文件

```
SKILL.md                          流程、硬规则、自检、常见翻车
references/paper-spec.md          GB/T 7713.2—2022 编排规范（带条款号）
references/fonts.md               附录 B 字体字号表与落地取值
references/figure-style.md        自己画的统计图、框图怎么画（配色、样式、依据）
references/front-matter.md        题名、作者、摘要、关键词、英文部分写法
references/references-gbt7714.md  文献引用与参考文献表（GB/T 7714—2025）
references/wording.md             禁用表述、去 AI 味、学术论文的语气
scripts/docx_helpers.py           生成论文的函数
scripts/pagination.py             估算分页，处理图表换页留下的空白
scripts/figure_style.py           matplotlib 作图样式：统计图、框图、流程图
scripts/check_docx.py             成品检查
scripts/fit_images.py             修正超尺寸、变形的图片
scripts/selftest.py               自测
examples/build_sample.py          一篇完整的示例论文（数据和文献均为虚构）
```

## 安装

本 skill 在 [word-skills](../README.md) 仓库的 `word-academic/` 文件夹里。仓库 clone 到 `~/.agents/word-skills`，再给这个文件夹建软链（一次装四个见仓库根目录 README）：

```bash
git clone https://github.com/Jonty-Zhang/word-skills.git ~/.agents/word-skills
ln -s ../word-skills/word-academic ~/.agents/skills/word-academic
ln -s ../../.agents/skills/word-academic ~/.claude/skills/word-academic
```

依赖：Python 3、`python-docx`、`Pillow`、`lxml`，[pandoc](https://pandoc.org)（用于生成可编辑公式），以及作图用的 `matplotlib`、`numpy` 和一种宋体字体。

## 用法

对 agent 说“用 word-academic 写一篇……的论文”，或者“严格按国标排版这篇投稿”。

手动检查一份论文：

```bash
python3 scripts/check_docx.py 论文.docx
python3 scripts/check_docx.py 论文.docx --template   # 有期刊/学校模板时，跳过附录 B 字体和页面检查
```

生成示例论文、跑自测：

```bash
python3 examples/build_sample.py 输出目录
python3 scripts/selftest.py
```
