#!/usr/bin/env python3
"""生成一篇课程论文示例，演示 docx_helpers 的常用写法。

    python3 examples/build_sample.py [输出目录]

文中的调查数据、作者、学校和参考文献都是虚构的，只用来演示格式和行文。
"""
from __future__ import annotations

import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, "..", "scripts"))

from docx import Document  # noqa: E402
from PIL import Image, ImageDraw, ImageFont  # noqa: E402

import docx_helpers as h  # noqa: E402

# 各年级每周课外阅读不足 1 h 的比例（%），与表 1 的人数一致：21/118、25/106、27/97、30/91
SHARE = [17.8, 23.6, 27.8, 33.0]


def _bar_png(path: str):
    """柱状图：纵坐标标目“P/%”自下而上排，横坐标 1～4 对应大一至大四（见图注）。"""
    W, H = 1600, 1000
    im = Image.new("RGB", (W, H), "white")
    d = ImageDraw.Draw(im)
    font = ImageFont.load_default(size=44)
    x0, y0, x1, y1 = 220, 860, 1500, 80
    d.line([x0, y0, x1, y0], fill="black", width=4)
    d.line([x0, y0, x0, y1], fill="black", width=4)
    top = 40.0
    for k in range(5):
        v = k * 10
        y = y0 - v / top * (y0 - y1)
        d.line([x0 - 15, y, x0, y], fill="black", width=3)
        d.text((x0 - 85, y - 25), str(v), fill="black", font=font)
    bw = (x1 - x0) / len(SHARE)
    for i, v in enumerate(SHARE):
        cx = x0 + bw * (i + 0.5)
        y = y0 - v / top * (y0 - y1)
        d.rectangle([cx - bw * 0.25, y, cx + bw * 0.25, y0], fill=(90, 90, 90))
        d.text((cx - 45, y - 60), f"{v:.1f}", fill="black", font=font)
        d.text((cx - 12, y0 + 25), str(i + 1), fill="black", font=font)
    label = Image.new("RGB", (140, 60), "white")
    ImageDraw.Draw(label).text((10, 5), "P/%", fill="black", font=font)
    label = label.rotate(90, expand=True)          # 逆时针转 90°：自下而上读
    im.paste(label, (40, int((y0 + y1) / 2 - label.height / 2)))
    im.save(path, dpi=(300, 300))


def build(out_dir: str) -> str:
    os.makedirs(out_dir, exist_ok=True)
    png = os.path.join(out_dir, "share.png")
    _bar_png(png)

    doc = Document()
    h.reset_counters()
    h.setup_document(doc)
    h.add_front_matter(
        doc,
        title="本科生课外阅读时间的调查与分析",
        authors=["张三"],
        affiliations=["某某大学 文学院 汉语言文学专业，学号 2023012345"],
        course="课程：社会调查方法　　任课教师：王老师",
        abstract=("为了解本科生每周花多少时间读课外书、这一时间在各年级之间有什么差别，"
                  "在本校发放问卷，收回有效问卷412份。结果显示，每周课外阅读1～<3 h的学生最多，"
                  "占39.6%；不足1 h的占25.0%。从大一到大四，阅读不足1 h的比例由17.8%升到33.0%，"
                  "高年级学生把更多时间花在了考研、实习和求职上。多数受访者认为课外阅读有用，"
                  "但真正能稳定安排阅读时间的学生不多。学校可以从开放自习空间、组织读书小组入手，"
                  "帮学生把阅读安排进日常作息。"),
        keywords=["课外阅读", "阅读时间", "本科生", "问卷调查"],
    )

    h.add_heading(doc, "引言")
    h.add_body(doc, "课外阅读是大学生扩展知识面的主要途径之一。已有调查大多关注大学生读什么书、"
                    "从哪里获取图书[[cite:li2021,chen2022]]，对每周实际花了多少时间阅读、"
                    "这一时间在各年级之间怎样变化，讨论得比较少。本文用问卷调查本校本科生的课外阅读时间，"
                    "比较不同年级的差别，并结合受访者的回答分析原因。")

    h.add_heading(doc, "调查方法")
    h.add_heading(doc, "问卷与样本量", level=2)
    h.add_body(doc, "问卷包括基本信息、每周课外阅读时间和影响阅读的因素三部分，"
                    "其中阅读时间按0～<1 h、1～<3 h、3～<5 h和≥5 h分为4组。样本量按[[eq:n]]估算。")
    h.add_equation(doc, r"n=\frac{z^{2}p(1-p)}{e^{2}}", key="n")
    h.add_where(doc, [("n", "样本量"), ("z", "置信水平对应的标准正态分位数"),
                      ("p", "总体比例的估计值"), ("e", "允许误差")])
    h.add_body(doc, "取[[var:z]]=1.96、[[var:p]]=0.5、[[var:e]]=0.05，由[[eq:n]]得[[var:n]]≈385。实际发放问卷450份，"
                    "收回有效问卷412份，满足样本量要求。")
    h.add_heading(doc, "数据处理", level=2)
    h.add_body(doc, "问卷数据按年级分组统计人数和比例，比例保留1位小数。"
                    "开放题的回答先逐条阅读，再按“学业”“实习求职”“娱乐”等主题归类。")

    h.add_heading(doc, "结果与分析")
    h.add_heading(doc, "阅读时间的分布", level=2)
    h.add_body(doc, "各年级的阅读时间分布见[[tab:dist]]。每周阅读1～<3 h的学生最多，共163人，占39.6%；"
                    "每周阅读5 h及以上的只有50人，占12.1%。")
    h.add_table(doc, [["每周阅读时间/h", "大一/人", "大二/人", "大三/人", "大四/人", "合计/人"],
                      ["0～<1", "21", "25", "27", "30", "103"],
                      ["1～<3", "49", "43", "38", "33", "163"],
                      ["3～<5", "31", "26", "21", "18", "96"],
                      ["≥5", "17", "12", "11", "10", "50"],
                      ["合计", "118", "106", "97", "91", "412"]],
                caption="各年级每周课外阅读时间的分布", key="dist", total_row=True)
    h.add_heading(doc, "年级之间的差别", level=2)
    h.add_body(doc, "按年级看，每周阅读不足1 h的比例逐年升高（[[fig:share]]）：大一为17.8%，"
                    "到大四升到33.0%。")
    h.add_figure(doc, png, "各年级每周课外阅读不足1 h的比例", width_cm=11, key="share",
                 note="横坐标1～4依次为大一至大四")
    h.add_body(doc, "开放题里，大三、大四学生提到最多的原因是准备考研、实习和找工作，"
                    "不少人表示“想读，但整块的时间都被占了”。大一学生则更多提到手机和短视频占用了时间。"
                    "两类原因不同，改进的办法也不一样：前者需要把阅读拆进零碎时间，"
                    "后者需要先减少无意识刷手机的时间。")

    h.add_heading(doc, "结论")
    h.add_body(doc, "本校本科生每周课外阅读多在1～<3 h之间，阅读不足1 h的比例随年级升高，"
                    "大四达到33.0%。高年级学生主要受考研和求职挤压，低年级学生主要受手机娱乐影响。"
                    "学校可以开放更多自习空间、组织以年级为单位的读书小组，帮学生把阅读安排进日常作息。"
                    "本次调查只覆盖一所学校，阅读时间也是学生自己估计的，结论能否推广到其他学校，"
                    "还需要更大范围的调查。")

    h.add_acknowledgement(doc, "感谢参与问卷调查的同学，以及王老师在问卷设计上给予的指导。")
    g = h.gbt7714
    h.add_references(doc, [
        ("li2021", g("J", ["李明", "赵华"], "大学生课外阅读行为调查", journal="图书馆研究",
                     year=2021, volume=41, issue=3, pages="56-62")),
        ("chen2022", g("J", ["陈晓"], "数字阅读环境下本科生的图书获取途径", journal="高校图书馆学报",
                       year=2022, volume=18, issue=1, pages="21-27")),
    ])

    h.finalize(doc)
    out = os.path.join(out_dir, "示例课程论文_本科生课外阅读时间的调查与分析.docx")
    doc.save(out)
    return out


if __name__ == "__main__":
    print(build(sys.argv[1] if len(sys.argv) > 1 else "."))
