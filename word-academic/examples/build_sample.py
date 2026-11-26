#!/usr/bin/env python3
"""生成一篇符合 GB/T 7713.2—2022 的示例论文，演示 docx_helpers 的全部用法。

    python3 examples/build_sample.py [输出目录]

文中数据和参考文献都是虚构的，只用来演示格式。
"""
from __future__ import annotations

import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, "..", "scripts"))

from docx import Document  # noqa: E402
from PIL import Image, ImageDraw, ImageFont  # noqa: E402

import docx_helpers as h  # noqa: E402


def _curve_png(path: str):
    """画一张 RC 充电曲线示意图（τ = 22 ms）。坐标轴标目写成“量的符号/单位符号”，
    排在坐标轴外侧居中；纵坐标标目自下而上排（5.4.4）。"""
    W, H = 1800, 1100
    im = Image.new("RGB", (W, H), "white")
    d = ImageDraw.Draw(im)
    font = ImageFont.load_default(size=44)
    x0, y0, x1, y1 = 200, 950, 1700, 120
    d.line([x0, y0, x1, y0], fill="black", width=4)
    d.line([x0, y0, x0, y1], fill="black", width=4)
    import math
    pts = [(x0 + i * (x1 - x0) / 300, y0 - (y0 - y1 - 60) * (1 - math.exp(-i / 66))) for i in range(301)]
    d.line(pts, fill="black", width=5)
    for k in range(6):
        x = x0 + k * (x1 - x0) / 5
        d.line([x, y0, x, y0 + 15], fill="black", width=3)
        d.text((x - 20, y0 + 25), str(k * 20), fill="black", font=font)
    for k in range(6):
        y = y0 - k * (y0 - y1 - 60) / 5
        d.line([x0 - 15, y, x0, y], fill="black", width=3)
        d.text((x0 - 90, y - 25), f"{k}", fill="black", font=font)
    d.text(((x0 + x1) / 2 - 50, y0 + 85), "t/ms", fill="black", font=font)
    label = Image.new("RGB", (160, 60), "white")
    ImageDraw.Draw(label).text((10, 5), "U/V", fill="black", font=font)
    label = label.rotate(90, expand=True)          # 逆时针转 90°：自下而上读
    im.paste(label, (30, int((y0 + y1) / 2 - label.height / 2)))
    im.save(path, dpi=(300, 300))


def build(out_dir: str) -> str:
    os.makedirs(out_dir, exist_ok=True)
    png = os.path.join(out_dir, "curve.png")
    _curve_png(png)

    doc = Document()
    h.reset_counters()
    h.setup_document(doc)
    h.add_front_matter(
        doc,
        title="阶跃响应法测量一阶RC电路时间常数",
        authors=[("张三", "1"), ("李四", "2")],
        affiliations=["某某大学 物理学院，北京 100000", "某某大学 电子工程学院，北京 100000"],
        abstract=("为检验阶跃响应法在本科实验条件下测量一阶RC电路时间常数的准确度，"
                  "采用数字示波器记录电容两端电压的充电过程，对ln(1−U/U₀)与时间作线性拟合求得时间常数，"
                  "并与元件标称值的乘积比较。5组不同参数的测量结果与标称值的相对偏差均不超过2.5%，"
                  "拟合优度均高于 0.999；偏差主要来自电容标称值的容差和示波器的输入阻抗。"
                  "结果表明，在采样率不低于1 kHz、记录时长覆盖5倍时间常数的条件下，"
                  "阶跃响应法能够满足本科物理实验对时间常数测量的精度要求。"),
        keywords=["RC电路", "时间常数", "阶跃响应", "线性拟合"],
        en_title="Measuring the time constant of a first-order RC circuit by step response",
        en_authors=[("ZHANG San", "1"), ("LI Si", "2")],
        en_affiliations=["School of Physics, ×× University, Beijing 100000, China",
                         "School of Electronic Engineering, ×× University, Beijing 100000, China"],
        en_abstract=("The capacitor voltage of a first-order RC circuit under a step input was recorded with a "
                     "digital oscilloscope, and the time constant was obtained by a linear fit of ln(1−U/U₀) "
                     "against time. For five parameter sets, the relative deviation from the nominal RC product "
                     "did not exceed 2.5%, with coefficients of determination above 0.999. The deviation is "
                     "mainly attributed to the capacitor tolerance and the oscilloscope input impedance."),
        en_keywords=["RC circuit", "time constant", "step response", "linear fit"],
    )

    h.add_heading(doc, "引言")
    h.add_body(doc, "一阶RC电路的时间常数决定了电路对阶跃输入的响应速度，是电路实验中的基本测量量。"
                    "常用的测量方法有阶跃响应法[[cite:zhang2020]]和频域法[[cite:li2019,wang2021]]，"
                    "其中阶跃响应法对仪器要求较低，适合本科实验教学。本文在实验室常规仪器条件下，"
                    "评估阶跃响应法的测量准确度，并分析偏差来源。")

    h.add_heading(doc, "原理与方法")
    h.add_heading(doc, "测量原理", level=2)
    h.add_body(doc, "在阶跃电压作用下，电容两端电压随时间的变化满足[[eq:charge]]。")
    h.add_equation(doc, r"U(t)=U_0\left(1-\mathrm{e}^{-t/\tau}\right)", key="charge")
    h.add_where(doc, [("U", "电容两端电压"), ("U_0", "阶跃电压幅值"), ("t", "时间"), ("τ", "时间常数")])
    h.add_body(doc, "对[[eq:charge]]两边取对数，得到线性关系[[eq:linear]]，由斜率即可求得时间常数。")
    h.add_equation(doc, r"\ln\left(1-\frac{U}{U_0}\right)=-\frac{t}{\tau}", key="linear")
    h.add_heading(doc, "实验装置与参数", level=2)
    h.add_body(doc, "信号源输出方波作为阶跃输入，数字示波器以1 kHz的采样率记录电容电压，"
                    "5组电阻、电容参数见[[tab:params]]。")
    h.add_table(doc, [["组别", "R/kΩ", "C/μF", "RC/ms"],
                      ["1", "10.0", "1.00", "10.0"],
                      ["2", "20.0", "1.00", "20.0"],
                      ["3", "10.0", "2.20", "22.0"],
                      ["4", "47.0", "1.00", "47.0"],
                      ["5", "47.0", "2.20", "103.4"]],
                caption="电阻、电容参数及其标称时间常数", key="params",
                note="电阻容差为±1%，电容容差为±5%", unit=None)

    h.add_heading(doc, "结果与讨论")
    h.add_body(doc, "第3组参数的充电曲线如[[fig:curve]]所示，各组拟合结果见[[tab:result]]。")
    h.add_figure(doc, png, "第3组参数下电容电压的充电曲线", width_cm=11, key="curve")
    h.add_table(doc, [["组别", "标称值/ms", "测量值/ms", "相对偏差/%", "R²"],
                      ["1", "10.0", "10.2", "2.0", "0.999 6"],
                      ["2", "20.0", "20.3", "1.5", "0.999 8"],
                      ["3", "22.0", "22.5", "2.3", "0.999 7"],
                      ["4", "47.0", "47.6", "1.3", "0.999 9"],
                      ["5", "103.4", "105.9", "2.4", "0.999 9"]],
                caption="时间常数的测量结果", key="result",
                group_header=[("", 1), ("时间常数", 2), ("", 1), ("", 1)])
    h.add_body(doc, "5组测量值均略大于标称值，相对偏差在1.3%～2.4%之间。电容容差为±5%，"
                    "示波器1 MΩ的输入阻抗与电阻并联也会使有效时间常数略有变化，"
                    "两者共同决定了偏差的大小，推导见附录A。")

    h.add_heading(doc, "结论")
    h.add_body(doc, "在采样率1 kHz、记录时长覆盖5倍时间常数的条件下，阶跃响应法测得的时间常数"
                    "与标称值的相对偏差不超过2.5%，满足本科实验的精度要求。本文只考察了10～110 ms"
                    "范围内的时间常数，更短时间常数下采样率的影响有待进一步测量。")

    h.add_acknowledgement(doc, "感谢某某大学物理实验中心提供实验仪器。")
    g = h.gbt7714
    h.add_references(doc, [
        ("zhang2020", g("J", ["张三", "王五", "赵六", "钱七"], "阶跃响应法测量电路时间常数的误差分析",
                        journal="大学物理", year=2020, volume=39, issue=2, pages="45-48")),
        ("li2019", g("M", ["李四"], "电子测量原理", edition="2版", place="北京", publisher="科学出版社",
                     year=2019, pages="33-40")),
        ("wang2021", g("J", ["Smith J A", "Lee K"], "Frequency-domain estimation of RC time constants",
                       journal="Measurement", year=2021, volume=172, pages="108-115",
                       url="https://doi.org/10.1016/j.example.2021.108")),
    ])

    h.add_appendix(doc, "示波器输入阻抗对时间常数的影响")
    h.add_body(doc, "示波器的输入电阻与电阻并联后，有效时间常数为[[eq:eff]]。")
    h.add_equation(doc, r"\tau'=\frac{R R_{\mathrm{in}}}{R+R_{\mathrm{in}}}C", key="eff")
    h.add_where(doc, [("τ'", "有效时间常数"), ("R_in", "示波器输入电阻")])

    h.finalize(doc)
    out = os.path.join(out_dir, "示例论文_阶跃响应法测量RC时间常数.docx")
    doc.save(out)
    return out


if __name__ == "__main__":
    print(build(sys.argv[1] if len(sys.argv) > 1 else "."))
