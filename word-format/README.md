# Word Format Skill

一个用于中文 Word 文档排版的 Codex Skill。适用于课程论文、实验报告、作业文档、已有 `.docx` 文档整理，以及需要按中文学术规范生成可提交 Word 文件的场景。

## 功能

- 生成或整理 `.docx` 文件，而不是只给排版建议
- 设置 A4 页面、2.5 cm 等宽页边距、正文和标题字体字号
- 统一中文层级标题编号、段落缩进、两端对齐和 1.5 倍行距
- 规范表格、图片、图题、表题、公式和页码
- 表格一律为三线表（顶底线 1.5 磅、栏目线 0.75 磅，全部单实线），禁止双线表，附可直接调用的 `make_three_line()`
- 图表编号用 Word 题注，正文引用用交叉引用；论文和长文档按章编号（图 3.16）
- 参考文献按 GB/T 7714—2025 著录，正文引用为交叉引用，文献表悬挂缩进 2 字符
- 不加非必要的强制换页：每章、参考文献、附录接着排，不留空白页
- 对重点内容使用克制的浅蓝色标注
- 针对实验报告提供常见结构和检查清单
- 可按用户要求额外导出 PDF

## 目录结构

```text
word-format/                   # word-skills 仓库里的 skill 文件夹
├── SKILL.md                   # 核心说明
├── agents/
│   └── openai.yaml            # Codex UI 元数据
├── references/
│   └── word-format-spec.md    # 完整排版规范
├── evaluate_skill.py          # Skill 评估工具
└── README.md
```

**文件说明：**

| 文件 | 用途 |
|------|------|
| `SKILL.md` | Codex 触发和执行该技能时读取的核心说明 |
| `references/word-format-spec.md` | 完整 Word 排版规范 |
| `agents/openai.yaml` | Codex UI 中展示用的元数据 |
| `evaluate_skill.py` | 基于 writing-skills 框架的评估工具 |

## 安装

本 skill 在 [word-skills](../README.md) 仓库的 `word-format/` 文件夹里。仓库 clone 到 `~/.agents/word-skills`，再给这个文件夹建软链（一次装四个见仓库根目录 README）：

```bash
git clone https://github.com/Jonty-Zhang/word-skills.git ~/.agents/word-skills
ln -s ../word-skills/word-format ~/.agents/skills/word-format
ln -s ../../.agents/skills/word-format ~/.claude/skills/word-format
```

以后在 `~/.agents/word-skills` 里 `git pull` 就能更新。只用 Codex 时，也可以把软链建到 `~/.codex/skills/word-format`。

安装后，Codex 可以在相关 Word 排版任务中自动触发，也可以通过显式调用使用：

```text
Use $word-format to format this document into a polished .docx file.
```

## 使用示例

```text
使用 $word-format，把这份实验报告排版成可以提交的 Word 文档。
```

```text
使用 $word-format，按照中文课程论文格式整理这个 Markdown，并生成 .docx。
```

```text
使用 $word-format，帮我把这个已有 Word 文档统一字体、标题、表格和页边距。
```

## 默认排版规范

| 类别 | 规范 |
|------|------|
| 页面 | A4，纵向，四边页边距 2.5 cm；一律加页码，页脚居中 |
| 正文中文 | 宋体，五号 |
| 正文英文/数字/变量/单位 | Times New Roman |
| 一级标题 | 宋体，小三，加粗 |
| 二级标题 | 黑体，小四，不加粗 |
| 正文段落 | 首行缩进 2 个中文字符，两端对齐，1.5 倍行距 |
| 表格 | 一律三线表：顶底线 1.5 磅、栏目线 0.75 磅、全部单实线，无竖线、无底纹，禁止双线表；居中，宽度按内容取正文宽 60%～100% |
| 题注与引用 | 图表编号用题注（SEQ 域），正文“如图 3.2 所示”用交叉引用（REF 域） |
| 参考文献 | GB/T 7714—2025；正文引用为交叉引用，上标，[1,3]、[2-4]；不首行缩进，悬挂缩进 2 字符 |
| 图片 | 居中、清晰、保持比例 |
| 自己画的图 | 像人做的图：四边坐标框、刻度朝内、直角细黑线框、黑字；配色由用户选（黑白灰、灰色加一种主色、彩色）；不用彩色字、圆角彩框、阴影、彩色箭头注释，图里不写标题 |
| 公式 | 可编辑 Word 公式，不能截图化 |
| 重点标注 | 浅蓝色，且不超过全文 20% |

> **注意：** 如用户提供学校、课程或教师模板，应优先遵守用户模板。

## 评估工具

项目包含一个基于 [obra/superpowers/writing-skills](https://github.com/obra/superpowers/tree/main/skills/writing-skills) 评估框架的工具：

```bash
python evaluate_skill.py
```

**评估维度（满分 130 分）：**

| 维度 | 分值 | 说明 |
|------|------|------|
| YAML Frontmatter | 20 | name/description 格式 |
| Structure | 25 | 必需章节完整性 |
| CSO Optimization | 25 | 触发关键词、双语支持 |
| Content Quality | 20 | 示例、代码块、表格 |
| Testing/TDD | 20 | 测试方法论 |
| Anti-Patterns | 10 | 反模式规避 |
| Token Efficiency | 10 | 行数/词数效率 |

**当前评分：107/130 (82.3%)**

## 相关资源

- [agentskills.io/specification](https://agentskills.io/specification) - Skill 规范
- [obra/superpowers/writing-skills](https://github.com/obra/superpowers/tree/main/skills/writing-skills) - 评估框架

## 许可证

MIT License
