# word-paper

写课程论文的 Word skill。适用于课程论文、结课论文、小论文、期末论文。

国标的硬性要求一条不少：结构、章节编号、图表、公式、量和单位、参考文献都按 GB/T 7713.2—2022 和 GB/T 7714—2025。字号用课程论文常见的版式，不用期刊排印字号。文字要求说人话，不堆砌学术腔。

姊妹 skill：
- [word-academic](../word-academic/)：严格版，用于期刊投稿。字号也严格按附录 B。
- [word-report](../word-report/)：实验报告、课程报告、汇报稿。

## 它保证什么

- **结构**：题名、作者和学院专业学号、课程信息、摘要、关键词、0 引言 … 结论、致谢、参考文献、附录。英文题名和摘要可选。
- **编号**：0　引言、1、2.1、3.2.1。编号后空 1 个汉字，不超过 4 级。图、表、式全文连续编号：图1、表1、式(1)。
- **图表**：图题在图下，表题在表上，格式“图1　题名”。表格一律三线表，栏目写“量/单位”，不用“同上”。
- **公式**：Word 可编辑公式，用 pandoc 从 LaTeX 转换。编号右对齐，附“式中：”说明。正文里的量符号排斜体。
- **参考文献**：GB/T 7714—2025 顺序编码制。正文是上标交叉引用，文献表五号、悬挂缩进。
- **字号**：题名小二黑体，章标题四号黑体，节标题小四黑体，正文小四宋体、1.5 倍行距，摘要、图表、参考文献五号。全文最小五号。
- **页码**：一律加，页脚居中。
- **分页**：图表在本页放不下时，不让本页留大块空白。依次尝试略微缩图、把后文挪到图表前、长表拆成“表×（续）”，改动都会列出来。
- **不强制换页**：只有封面后、目录前后、横向页和模板要求时才另起一页；每章、参考文献、附录都接着排，不留空白页。
- **插图**：像人做的期刊插图，不像 AI 模板。四边坐标框、刻度朝内，曲线带不同符号，框图直角细黑线；配色由用户在黑白灰、灰色加一种主色、低饱和彩色里选；不用深蓝，柱子用柔和的淡色；不用彩色字、圆角框、阴影和彩色箭头注释。
- **语言**：去掉“阐释”“聚焦”“……的生成逻辑”这类生硬的学术腔，检查脚本会提醒。
- **检查**：`check_docx.py` 逐条对照条款报告问题。

## 文件

```
SKILL.md                          流程、硬规则、自检、常见翻车
references/wording.md             说人话、禁用表述、去 AI 味、自称与语气
references/paper-spec.md          GB/T 7713.2—2022 编排规范（带条款号）
references/fonts.md               课程论文版式的字体字号
references/figure-style.md        自己画的统计图、框图怎么画（配色、样式、依据）
references/front-matter.md        题名、作者、课程信息、摘要、关键词写法
references/references-gbt7714.md  文献引用与参考文献表（GB/T 7714—2025）
scripts/docx_helpers.py           生成论文的函数
scripts/pagination.py             估算分页，处理图表换页留下的空白
scripts/figure_style.py           matplotlib 作图样式：统计图、框图、流程图
scripts/check_docx.py             成品检查
scripts/fit_images.py             修正超尺寸、变形的图片
scripts/selftest.py               自测
examples/build_sample.py          一篇完整的示例课程论文（数据和文献均为虚构）
```

## 安装

本 skill 在 [word-skills](../README.md) 仓库的 `word-paper/` 文件夹里。仓库 clone 到 `~/.agents/word-skills`，再给这个文件夹建软链（一次装四个见仓库根目录 README）：

```bash
git clone https://github.com/Jonty-Zhang/word-skills.git ~/.agents/word-skills
ln -s ../word-skills/word-paper ~/.agents/skills/word-paper
ln -s ../../.agents/skills/word-paper ~/.claude/skills/word-paper
```

依赖：Python 3、`python-docx`、`Pillow`、`lxml`，[pandoc](https://pandoc.org)（用于生成可编辑公式），以及作图用的 `matplotlib`、`numpy` 和一种宋体字体。

## 用法

对 agent 说“用 word-paper 写一篇……的课程论文”，或者“按论文格式排版这篇结课论文”。

手动检查一份论文：

```bash
python3 scripts/check_docx.py 论文.docx
python3 scripts/check_docx.py 论文.docx --template   # 有老师或学校的格式要求时，跳过字号和页面检查
```

生成示例论文、跑自测：

```bash
python3 examples/build_sample.py 输出目录
python3 scripts/selftest.py
```
