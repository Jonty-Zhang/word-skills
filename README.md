# word-skills

一组写中文 Word 文档的 agent skill，Claude Code 和 Codex 都能用。四个 skill 各管一类文档，各占一个文件夹，互不依赖。

| skill | 用在什么时候 | 排版依据 |
|---|---|---|
| [word-report](word-report/) | 实验报告、课程报告、课程汇报稿、读书报告、小组项目报告、开题/结题报告 | 课程交付物的常用版式，不按国标 |
| [word-paper](word-paper/) | 课程论文、结课论文、小论文、期末论文 | GB/T 7713.2 的硬性要求＋课程论文版式（正文小四），语言平实 |
| [word-academic](word-academic/) | 期刊投稿、要求严格按国标排版的学术论文 | GB/T 7713.2—2022，字号严格按附录 B |
| [word-format](word-format/) | 给现成的 .docx 排版，或没有固定格式要求的报告、个人文档 | 只有排版规范，不带脚本 |

拿不准用哪个：要写论文选 word-paper，投期刊选 word-academic，其他课程作业选 word-report，只排版不写内容选 word-format。毕业论文（GB/T 7713.1）不在这几个 skill 的范围内。

## 安装

仓库 clone 到 `~/.agents/word-skills`，再给每个 skill 建软链：

```bash
git clone https://github.com/Jonty-Zhang/word-skills.git ~/.agents/word-skills
```

```bash
mkdir -p ~/.agents/skills ~/.claude/skills
for s in word-report word-paper word-academic word-format; do
  ln -s ../word-skills/$s ~/.agents/skills/$s
  ln -s ../../.agents/skills/$s ~/.claude/skills/$s
done
```

只想装其中一个，就只建那一个的软链。以后在 `~/.agents/word-skills` 里 `git pull` 就能更新。

仓库不直接放进 `~/.agents/skills/`，是为了避免会递归扫描的 agent 把同一个 skill 读到两次。

依赖：Python 3、`python-docx`、`Pillow`、`lxml`，[pandoc](https://pandoc.org)（生成可编辑公式），自己画图时还要 `matplotlib`、`numpy` 和一种宋体字体。word-format 不需要这些。

## 维护

- 每个 skill 都要能单独使用，所以 `scripts/pagination.py` 和 `scripts/figure_style.py` 在 word-report、word-paper、word-academic 里各有一份，内容相同。改其中一份时，另外两份要同步改。
- 改完跑一遍自测：

  ```bash
  python3 word-report/scripts/selftest.py
  python3 word-paper/scripts/selftest.py
  python3 word-academic/scripts/selftest.py
  python3 word-format/evaluate_skill.py
  ```

## 来历

由四个仓库合并而来，各自的提交历史都保留在对应文件夹里：
[word-report-skill](https://github.com/Jonty-Zhang/word-report-skill)、
[word-format-skill](https://github.com/Jonty-Zhang/word-format-skill)、
[word-paper-skill](https://github.com/Jonty-Zhang/word-paper-skill)、
[word-academic-skill](https://github.com/Jonty-Zhang/word-academic-skill)。
原仓库保留不动，以后只更新本仓库。
