"""CDT501 个人报告 中文对照版 v3：正面陈述、无分号、口语化的书面语。"""

from __future__ import annotations

from pathlib import Path

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

ROOT = Path(__file__).resolve().parent.parent
OUT = ROOT / "out"
TARGET = ROOT.parent / "ZHANGMeng_3229437_ShapeJournal_中文版.docx"

BODY_FONT = "Calibri"
BODY_CN = "宋体"
BODY_SIZE = Pt(10.5)

LISTING = [
    "function measure(vertices, faces, origin, normal) {",
    "  // meshPlaneSection returns a path record: path_faces / path_weights / value_mm",
    "  const ring = meshPlaneSection({vertices, faces, plane_origin: origin, plane_normal: normal}, true);",
    "  const points = surfacePathHits(ring).map((hit) => reconstructSurfaceHit(vertices, faces, hit));",
    "  const fit = circumferenceFits(points, normal);",
    "  return {surface_mm: ring.value_mm, hull_mm: fit.basic_mm, n_points: points.length};",
    "}",
]


def set_base_style(document):
    style = document.styles["Normal"]
    style.font.name = BODY_FONT
    style.font.size = BODY_SIZE
    style.element.rPr.rFonts.set(qn("w:eastAsia"), BODY_CN)
    paragraph = style.paragraph_format
    paragraph.space_before = Pt(0)
    paragraph.space_after = Pt(6)
    paragraph.line_spacing = 1.3

    for name, size in (("Heading 1", 14), ("Heading 2", 12)):
        heading = document.styles[name]
        heading.font.name = BODY_FONT
        heading.font.size = Pt(size)
        heading.font.bold = True
        heading.font.color.rgb = RGBColor(0x1A, 0x1A, 0x1A)
        heading.element.rPr.rFonts.set(qn("w:eastAsia"), "黑体")
        heading.paragraph_format.space_before = Pt(12)
        heading.paragraph_format.space_after = Pt(4)


def add_page_number(section):
    paragraph = section.footer.paragraphs[0]
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = paragraph.add_run()
    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = " PAGE "
    separate = OxmlElement("w:fldChar")
    separate.set(qn("w:fldCharType"), "separate")
    placeholder = OxmlElement("w:t")
    placeholder.text = "2"
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    for element in (begin, instr, separate, placeholder, end):
        run._r.append(element)
    run.font.size = Pt(9)
    run.font.color.rgb = RGBColor(0x66, 0x66, 0x66)


def para(document, text, size=None, bold=False, italic=False, align=None, space_after=6):
    p = document.add_paragraph()
    run = p.add_run(text)
    run.bold = bold
    run.italic = italic
    if size:
        run.font.size = Pt(size)
    if align is not None:
        p.alignment = align
    p.paragraph_format.space_after = Pt(space_after)
    return p


def caption(document, text):
    p = document.add_paragraph()
    run = p.add_run(text)
    run.italic = True
    run.font.size = Pt(9)
    run.font.color.rgb = RGBColor(0x44, 0x44, 0x44)
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after = Pt(10)
    return p


def keep_table_together(table_obj):
    rows = table_obj.rows
    for row_index, row in enumerate(rows):
        tr_pr = row._tr.get_or_add_trPr()
        tr_pr.append(OxmlElement("w:cantSplit"))
        if row_index < len(rows) - 1:
            for cell in row.cells:
                for paragraph in cell.paragraphs:
                    paragraph.paragraph_format.keep_with_next = True


def table(document, rows, widths=None, font_size=9, header=True):
    table_obj = document.add_table(rows=len(rows), cols=len(rows[0]))
    table_obj.style = "Table Grid"
    table_obj.alignment = WD_TABLE_ALIGNMENT.CENTER
    for row_index, row in enumerate(rows):
        for col_index, value in enumerate(row):
            cell = table_obj.cell(row_index, col_index)
            cell.text = ""
            paragraph = cell.paragraphs[0]
            paragraph.paragraph_format.space_after = Pt(2)
            paragraph.paragraph_format.line_spacing = 1.0
            run = paragraph.add_run(str(value))
            run.font.size = Pt(font_size)
            run.font.name = BODY_FONT
            run._element.rPr.rFonts.set(qn("w:eastAsia"), BODY_CN)
            if header and row_index == 0:
                run.bold = True
    if widths:
        for row in table_obj.rows:
            for index, width in enumerate(widths):
                row.cells[index].width = Cm(width)
    keep_table_together(table_obj)
    return table_obj


def figure(document, path, width_cm=11.5):
    document.add_picture(str(path), width=Cm(width_cm))
    document.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER
    document.paragraphs[-1].paragraph_format.keep_with_next = True


def code_block(document, lines):
    for index, line in enumerate(lines):
        p = document.add_paragraph()
        p.paragraph_format.left_indent = Cm(0.4)
        p.paragraph_format.space_after = Pt(0 if index < len(lines) - 1 else 2)
        p.paragraph_format.space_before = Pt(4 if index == 0 else 0)
        p.paragraph_format.line_spacing = 1.0
        run = p.add_run(line if line else " ")
        run.font.name = "Consolas"
        run._element.rPr.rFonts.set(qn("w:eastAsia"), "Consolas")
        run.font.size = Pt(8)
    document.paragraphs[-1].paragraph_format.keep_with_next = True


def build():
    document = Document()
    set_base_style(document)

    section = document.sections[0]
    section.page_width = Cm(21.0)
    section.page_height = Cm(29.7)
    section.top_margin = Cm(2.0)
    section.bottom_margin = Cm(2.0)
    section.left_margin = Cm(2.2)
    section.right_margin = Cm(2.2)
    add_page_number(section)

    # ------------------------------------------------------------------ 封面
    para(document, "个人期末报告（中文对照版）", size=11, bold=True,
         align=WD_ALIGN_PARAGRAPH.CENTER, space_after=10)
    para(document, "重复三维人体测量中腰部的最小可检测变化：基于 Shape Journal 的仿真研究",
         size=17, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=4)
    para(document, "共同起点 → 可测量的问题 → 受控实验 → 有边界的结论",
         size=10, italic=True, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=16)

    para(document, "学生与项目", bold=True, size=11, space_after=4)
    table(document, [
        ["项目", "内容"],
        ["姓名 / 学号", "张萌 / 3229437"],
        ["班级 / 小组编号", "Section 2 / MS VS CODE"],
        ["方向 / 子题目", "三维人体测量，聚焦腰部可检测变化"],
        ["小组项目引用",
         "Shape Journal v1，BICHENG/shape-journal，commit a0ba6c8（BI Cheng et al., 2026）。"
         "https://github.com/BICHENG/shape-journal/tree/a0ba6c8"],
        ["个人工作",
         "shape-journal-sim（随本报告提交）：engine/sections.mjs、sim/torso.py、sim/run_all.py、"
         "out/*.csv、out/results.md。框架调用上述 commit 的小组引擎，应用本体保持原样。"],
    ], widths=[4.6, 11.8], font_size=9)

    document.add_paragraph()
    para(document, "与小组报告的关系", bold=True, size=11, space_after=4)
    para(document, "小组报告写的是一个系统。本文问的是这个系统在时间维度上能扛住多少。下表把继承来的部分和我做的部分分开，"
                   "小组成员表仍放在小组报告里。", size=9.5, space_after=6)
    table(document, [
        ["维度", "共同起点", "我的个人贡献"],
        ["问题 / 范围",
         "同一人跨访的身体形状比较，统一姿态、按实测身高缩放、套用带位规则（BI Cheng et al., 2026）",
         "一次被报告的腰围变化能否与噪声分开，可检测的变化有多大"],
        ["方法 / 技术工作",
         "NLF 配 SMPL 重建、最窄路径带位规则、16 步扫描、凸包周长、Node 测量引擎",
         "调用同一引擎的合成躯干框架、解析真值、细（5 mm）与粗（26 mm）扫描并排、锚定平面变体、MDC 推导"],
        ["数据 / 实验",
         "同一访次的两段拍摄（529 与 235 帧）、人工臀围读数 90.00 cm、TensorRT 计时",
         "参数化躯干上的三组实验：带位扫掠、0–8 cm 腰围缩减序列、MDC 合成"],
        ["结论 / 证据",
         "单访次顶点一致性 0.391 mm RMS（95% 在 0.531 mm 以内），胸部规则让带子避开手臂",
         "腰部按每厘米带位误差吸收 1.4 mm，规则漂移 15–25 mm 而代价低于真实变化的 2%，"
         "腰 MDC 1.9–4.5 mm，胸臀 17–23 mm"],
    ], widths=[2.9, 6.4, 7.1], font_size=8.5)

    document.add_paragraph().add_run().add_break(WD_BREAK.PAGE)

    # -------------------------------------------------------------- 1 引言
    document.add_heading("1. 引言：起点与研究问题", level=1)

    para(document, "Shape Journal 把一段手机视频变成带日期的身体重建。小组用 Neural Localizer Fields "
                   "估出的身体点位拟合 SMPL，把每次访问统一到同一姿态，按实测身高缩放，再在网格上画带位路径"
                   "（BI Cheng et al., 2026, Sárándi & Pons-Moll, 2024, Loper et al., 2015）。"
                   "浏览器查看器把两次访问并排放好，供人对比。")

    para(document, "可重复性数字来自单次访次。同一人的两段拍摄，在骨盆对齐、按 163 cm 净身高缩放之后，"
                   "顶点距离的均方根为 0.391 mm，95% 的顶点落在 0.531 mm 以内（BI Cheng et al., 2026）。"
                   "这个数字描述的是一个保持原样的身体。一个月后再来的人问的是另一件事，"
                   "这件事在原型里一直悬着。")

    para(document, "第二类问题藏在带位规则里。腰围是骨盆上缘与下位肋骨之间最窄的一条有效水平路径，"
                   "这个搜索每次访问都会重跑。躯干一窄，搜索结果就可能落到别处。读数跟着移动，"
                   "解剖学意义上的腰还在原位，这类误差顺着减法一路进入两次访问的差值。")

    para(document, "我把三个问题摆到系统面前。读数对带子高度有多敏感？腰变窄时，最窄路径规则是否换一层，"
                   "换层又在被报告的变化里留下多少误差？两个效应同时在，95% 置信下能测出多大的变化？")

    para(document, "回答过程中，小组引擎保持出厂状态。我造了一具周长有解析真值的躯干，用小组自己的测量代码去跑，"
                   "把自适应规则和锁在首次访问平面的做法并排放好，再把误差换算成可检测变化。"
                   "结论的量级很小，而这正是它可用的地方。规则确实会漂，在腰部这点漂移远小于量错部位要付的代价。")

    # ------------------------------------------------------------ 2 相关工作
    document.add_heading("2. 相关工作与方法", level=1)

    para(document, "带子之前的环节沿用小组构建：YOLO26m 配 ByteTrack（Ultralytics, n.d., Zhang et al., 2022）、"
                   "EfficientNetV2-L 特征（Tan & Le, 2021）、Neural Localizer Fields 给出 1,024 个表面点与 "
                   "24 个关节及其逐点误差范围（Sárándi & Pons-Moll, 2024）、SMPL 提供表面（Loper et al., 2015）。"
                   "网格恢复走的是 Kanazawa et al.（2018）确立的端到端路线，从单张彩色图回归形状与姿态。"
                   "小组加的东西落在网格之后：统一参考姿态、按实测身高缩放、解剖学带位规则，"
                   "以及在拟合表面上按闭合环路算周长。")

    para(document, "变化是否为真，属于测量一致性这个老问题，它有自己的语言。Bland 与 Altman 给出了偏差与一致性界限的说法"
                   "（1986），后来把它搬到重复测量上（1999）。信度研究把同一件事说成测量标准误与最小可检测变化，"
                   "系数取重复读数标准差的 1.96√2 倍（Weir, 2005, Hopkins, 2000）。我沿用这套惯例，"
                   "好让结果直接落在软尺实践已经在用的单位里。")

    para(document, "软尺协议之所以存在，是因为读数同时取决于带子落点、拉力大小与呼吸时相"
                   "（World Health Organization, 2008）。三维扫描标准对表面标志点提出同样要求，"
                   "跨场次要按同一种方式找到它（International Organization for Standardization [ISO], 2018）。"
                   "一件专利覆盖了同样的比较目标，走深度图路线，每个像素带着一个距离，"
                   "两次表面的差值就是变化量（Kapur & Ferkingstad, 2014）。它盯住的仍是形状，"
                   "带位层级留在它的权利要求之外。小组的单次访次测试把几何固定住，"
                   "标志点每次重新求解，这道缝隙正是本文动手的地方。")

    para(document, "增量收在出厂代码外围很窄的一圈里。引擎、最窄路径规则、16 步扫描与凸包拟合都按原样运行。"
                   "我加了周长有解析真值的参数化躯干、复用现成外部种子路径的锚定变体、与 26 mm 并排的 5 mm 扫描，"
                   "以及 4.3 节的误差合成。应用本体保持原样，改变的只是调用方式。")

    # -------------------------------------------------------------- 3 实现
    document.add_heading("3. 技术实现与实验设计", level=1)

    para(document, "身体是一具参数化躯干。横截面为超椭圆（指数 2.4），半宽与半深随高度按抛物线变化，腰部上下各自成形。"
                   "250 mm 处是唯一的最窄层，周长 777 mm。臀部到 901 mm，胸部到 910 mm，与真实躯干的排序一致。"
                   "表面按高度每 5 mm、环向 96 段三角化，约 20,000 个面片。截面由解析式定义，"
                   "每个读数都带着一份真值，这份真值只由几何决定。")

    para(document, "一个 Node 进程把小组引擎按批驱动，一百层的扫掠只花一次启动。清单 1 就是那次调用。"
                   "平面相对网格环偏 0.13 mm，平面正好压在网格环上时交线会有歧义，引擎会直接退回这次请求。"
                   "长度单位是毫米，引擎报到 0.001 mm。")

    code_block(document, LISTING)
    caption(document, "清单 1. 每次实验使用的测量调用（engine/sections.mjs）。本地构建的 meshPlaneSection "
                      "返回路径记录，公开版本返回点集，所以拟合之前要先把路径记录重建为表面点。")

    table(document, [
        ["设计要素", "方案与实现"],
        ["基线 / 对照",
         "基线 A：小组的自适应规则，在 80–470 mm 之间做 16 步扫描（步距 26 mm），取最窄周长。"
         "基线 B：同一规则改用 5 mm 扫描。对照：把平面锁定在首次访问时粗扫描选中的层级（260 mm）。"],
        ["数据与测试用例",
         "一具合成躯干（腰 777 mm、臀 901 mm、胸 910 mm）。E1 在每个部位周围 ±50 mm 内以 5 mm 步长扫掠，"
         "每个部位 21 个截面。E2 用九具身体：基线加八档腰围缩减，从 1 cm 到 8 cm，"
         "流失中心在解剖腰下方 40 mm，向臀与肋廓方向收敛。"],
        ["指标与协议",
         "敏感度 dC/dh，单位是带位每移动 1 cm 引起的周长变化（mm），分别在 ±2 cm 与 ±5 cm 窗口内报告。"
         "变化误差等于被报告变化减真实变化，真实变化取 250 mm 处的周长。"
         "MDC95 = 1.96√2 · |dC/dh| · σh。"],
        ["复现",
         "Python 3.13.18 配 numpy，Node v22.23.2，小组引擎 commit a0ba6c8。运行 `python sim/run_all.py` "
         "可重建 out/e1_sensitivity.csv、out/e2_tape_shift.csv、out/e3_mdc.csv、out/results.md 与四张图。"
         "整条链路在 CPU 上跑完，因为只执行几何测量层。"],
    ], widths=[3.6, 12.8], font_size=8.5)
    caption(document, "表 1. 三组实验的设计与复现路径。")

    para(document, "有两处细节影响读法。0.13 mm 的偏移来自交线的算法处理，比本文任何一个长度小两个数量级。"
                   "锚定变体走的是现成代码，用户拖动软尺时引擎本来就接受外部平面种子。"
                   "我保存首次访问的种子再交回去，比较隔离出来的是重新选层这个动作。")

    # -------------------------------------------------------------- 4 结果
    document.add_heading("4. 结果与分析", level=1)

    document.add_heading("4.1 带位敏感度", level=2)

    para(document, "在每个部位、每个层级上，引擎与解析周长的差距都在 0.17 mm 以内。那是周长的 0.02%，"
                   "与 96 段多边形近似的预期相符（图 2）。长度计算已经准到可以放到一边，剩下的问题全在几何。")

    table(document, [
        ["部位", "C（mm）", "解析值（mm）", "引擎 − 解析（mm）", "±2 cm（mm/cm）", "±5 cm（mm/cm）"],
        ["臀", "901.49", "901.65", "−0.155", "14.53", "16.47"],
        ["腰", "777.30", "777.43", "−0.134", "1.36", "3.25"],
        ["胸", "910.31", "910.47", "−0.158", "12.59", "12.97"],
    ], widths=[2.0, 2.6, 3.0, 4.6, 3.5, 3.5], font_size=9)
    caption(document, "表 2. 三个部位的周长、数值误差与带位敏感度。敏感度取给定窗口内 |dC/dh| 的最大值。")

    figure(document, OUT / "fig1_waist_profile.png")
    caption(document, "图 1. 腰围随带位高度的变化。最小值区域很宽，带子移动 2 cm，读数只差约 2.7 mm。")

    para(document, "三个部位的表现差别很大。2 cm 的带位误差在腰部值约 2.7 mm，在胸部与臀部要 25 至 29 mm。"
                   "腰部之所以平，是因为躯干从它向上向下都只缓慢外扩。胸臀落在曲线的陡肩上，"
                   "高度上的一点点偏差会变成很长的长度误差。")

    figure(document, OUT / "fig4_accuracy.png")
    caption(document, "图 2. 引擎减去解析周长。残差落在 −0.17 至 −0.13 mm 之间，与 96 段多边形的弦长缩短相符。")

    document.add_heading("4.2 规则会漂吗", level=2)

    para(document, "会。腰围从 0 缩到 8 cm 的过程中，选中的层级在细扫描下从 250 mm 落到 235 mm，"
                   "在小组的 16 步扫描下从 260 mm 落到 235 mm（图 3）。移动方向单一，两种扫描最后停在同一层，"
                   "这是减脂模型决定的：流失中心在解剖腰下方 40 mm，曲线最低点自然跟着往下走。")

    table(document, [
        ["腰围缩减（cm）", "真值（mm）", "自适应 5 mm（mm）", "自适应 16 步（mm）", "锚定（mm）",
         "偏差 5 mm（mm）", "偏差 16 步（mm）", "偏差 锚定（mm）"],
        ["0", "777.43", "777.30", "777.56", "777.56", "0.00", "0.00", "0.00"],
        ["2", "757.43", "757.20", "757.55", "758.00", "−0.10", "−0.01", "+0.45"],
        ["4", "737.43", "736.92", "737.04", "738.45", "−0.37", "−0.51", "+0.90"],
        ["6", "717.42", "716.53", "716.53", "718.89", "−0.76", "−1.02", "+1.35"],
        ["8", "697.42", "696.02", "696.02", "699.34", "−1.27", "−1.52", "+1.80"],
    ], widths=[2.6, 2.3, 3.1, 3.3, 2.4, 2.6, 2.7, 2.4], font_size=8.5)
    caption(document, "表 3. 被报告读数与解剖腰真实变化的对照。偏差等于被报告变化减真实变化，"
                      "负值表示规则高估了缩减。")

    figure(document, OUT / "fig3_height_shift.png")
    caption(document, "图 3. 腰围变窄时最窄路径规则选中的带位层级。")

    para(document, "由此产生的误差有限。整段 8 cm 里，自适应规则报告缩减 81.28 mm，真实缩减 80.01 mm，"
                   "细扫描多报 1.27 mm，粗扫描多报 1.52 mm，占所测变化 1.6% 与 1.9%（图 4）。"
                   "锚定平面朝另一方向错，少报 1.80 mm，因为固定层级处的曲线斜率会随身体变窄而改变。"
                   "恒定的放置偏移在取差值时自动消失，坡度的变化则原样传进差值。")

    figure(document, OUT / "fig2_bias.png")
    caption(document, "图 4. 三种规则的报告变化误差。真实变化从 0 到 −80 mm，落在图示纵轴范围之外。")

    document.add_heading("4.3 最小可检测变化", level=2)

    para(document, "把表 2 的敏感度与 5 mm 的放置标准差配起来，得到表 4。腰部可检测变化在 ±2 cm 窗口内是 1.9 mm，"
                   "±5 cm 内是 4.5 mm。胸部与臀部是 17 至 23 mm，一到两厘米，这还只是计入重建误差之前的数字。")

    table(document, [
        ["情形", "敏感度（mm/cm）", "σC（mm）", "MDC95（mm）", "MDC95（cm）", "支持的周期"],
        ["腰，±2 cm 内", "1.36", "0.68", "1.9", "0.19", "按周"],
        ["腰，±5 cm 内", "3.25", "1.63", "4.5", "0.45", "按周"],
        ["胸，±2 cm 内", "12.59", "6.29", "17.4", "1.74", "按月"],
        ["胸，±5 cm 内", "12.97", "6.48", "18.0", "1.80", "按月"],
        ["臀，±2 cm 内", "14.53", "7.27", "20.1", "2.01", "更长周期"],
        ["臀，±5 cm 内", "16.47", "8.23", "22.8", "2.28", "更长周期"],
        ["16 步扫描网格", "1.36", "0.20", "0.5", "0.05", "按周"],
    ], widths=[3.9, 3.4, 2.1, 2.3, 2.3, 2.7], font_size=8.5)
    caption(document, "表 4. 在 5 mm 放置标准差下 95% 置信水平的可检测变化。末列给出各情形能支持的最短周期，"
                      "参照假设的周度变化 5 mm 与月度变化 20 mm 读出。两个阈值都是设计假设，"
                      "可以拿真实训练记录去校。")

    para(document, "网格间距比看上去要紧。26 mm 的网格把候选层级隔开 26 mm，规则就在这一组里挑。"
                   "把它当作均匀的放置波动，在 8 cm 变化处贡献约 1.5 mm 偏差，约为自适应总误差的一半。"
                   "把选中层级报在 5 mm 网格上，这一项就消掉，其余行为保持原样。")

    table(document, [
        ["指标 / 情形", "基线", "我的实验", "结果说明"],
        ["8 cm 腰围缩减，被报告值减真值（mm）",
         "锁在首次访问层级的锚定平面，+1.80",
         "自适应规则，−1.27（5 mm 扫描）与 −1.52（16 步扫描）",
         "重新选层的代价是 1.3 至 1.5 mm，约占变化的 2%。锚定平面朝反方向错，量级相近。"],
        ["胸部与臀部按周读数（mm）",
         "假设的周度变化，5 mm",
         "MDC95 胸部 17.4，臀部 20.1，均在 ±2 cm 内",
         "两个部位按周跟踪都落到可检测之下。胸部按月可行，臀部需要更长的周期。"],
    ], widths=[4.4, 3.8, 4.6, 3.8], font_size=8.5)
    caption(document, "表 5. 基线、我的测量与差异含义，采用模板建议的结果表形状。")

    # ------------------------------------------------------------ 5 讨论
    document.add_heading("5. 讨论与局限", level=1)

    para(document, "这些数字支撑的结论比原型的说法要窄。长度计算准到可以放到一边，几何误差因此全部落在放置上。"
                   "规则会随身体变化移动，方向单一。在腰部，它的代价是 1.3 至 1.8 mm，"
                   "与量错部位要付的 17 至 23 mm 差一个数量级。")

    para(document, "对跟踪类产品来说，每个部位需要各自的放置容差。腰围按周读，5 mm 的控制就够。"
                   "胸臀要跟上同一频率，得配锁定的平面与更好的标志点控制，或者把报告周期拉长。"
                   "按部位给分辨率，比给一个全身通用的精度数字更有用。")

    para(document, "局限从身体本身开始。它是一具合成的光滑超椭圆躯干，按刚性表面处理，软尺拉力过一遍，形状保持原样，"
                   "姿态由构造固定，标志点检测也留在流程之外。各截面都是凸的，这正是表 2 里表面路径与凸包规则"
                   "给出到 0.001 mm 相同长度的原因。腹部多一道褶皱，两者就会分开，小组的两种拟合选项到那时才值得比较。"
                   "一具几何体代表所有身体，结果随体型如何变化，这个问题留给后续研究。减脂模型是径向收缩，"
                   "取的是可控，解剖学上的真实留到后面再说。")

    para(document, "还有两类误差落在这个估计之外。标志点识别，也就是在一个具体身体上判断自然腰的位置，"
                   "量级很可能超过这里假设的 5 mm，且落在 MDC 之外。视频重建误差在构造上已经排除，"
                   "网格是直接给定的。小组 0.531 mm 的顶点一致性说明它在形状上很小，"
                   "可它会经由拟合表面进入周长，走的是本设计之外的一条路径。"
                   "一个周长已知、层级有标记的标定体模，按小组的采集协议拍一遍，两件事可以一起检验。")

    # ------------------------------------------------------------ 6 结论
    document.add_heading("6. 结论", level=1)

    para(document, "用 Shape Journal 做重复腰围测量，确实会漂，幅度尚可。8 cm 缩减里选中层级移动 15 mm，"
                   "沿用小组 16 步扫描则是 25 mm。被报告的变化差了 1.3 至 1.5 mm，占变化本身的 2% 以内，"
                   "锚定做法朝反方向差了相近的量。真正占主导的是部位。腰部吸收 2 cm 层级误差只付约 2.7 mm，"
                   "胸臀同样错误要付 25 mm 以上。95% 置信下腰围可检测变化是 1.9 至 4.5 mm，按周跟踪站得住，"
                   "单次访次的胸围或臀围读数适合更长的周期。")

    para(document, "我贡献的是这套检验方式：躯干生成器、解析真值、粗细扫描并排、锚定变体、误差合成。"
                   "原型保持小组交付时的样子，它能声明的范围现在有了边界，"
                   "这正是单次访次重复性测试留下的那块空白。")

    # -------------------------------------------------------- 归属与 AI
    document.add_heading("归属与 AI 使用声明", level=2)

    para(document, "重建代码、测量引擎、带位规则与查看器属于小组项目 Shape Journal v1"
                   "（BICHENG/shape-journal，commit a0ba6c8）。第 1 节与第 5 节引用的基线数字同样来自小组："
                   "0.391 mm RMS 与 95% 分位的 0.531 mm、163 cm 缩放、人工臀围 90.00 cm 对 92.50 与 92.70 cm、"
                   "TensorRT 计时。这些数字按小组的写法引用。")

    para(document, "我这边是躯干生成器、Node 桥、三组实验、全部图表与第 4 节的每个数字。"
                   "豆包桌面智能体（2026 年 12 月版本）写了实验框架初稿、SVG 绘图小工具与正文初稿。正文我重写过，绘图工具在数值与 csv 对上之后留下，实验由我自己重跑。"
                   "表格与图由 sim/run_all.py 从 out/*.csv 重建，表 4 的 MDC 一列由表 2 的敏感度一列算出。")

    # ------------------------------------------------------------ 参考文献
    document.add_heading("参考文献", level=1)

    refs = [
        [
            ('BI Cheng, WU Guanru, ZHU Yueyang, FAN Xingyi, LI Nihui, ZHANG Meng, FANG Peipei, & ZHANG Yahui. (2026). ', False),
            ('Shape Journal', True),
            (' [CDT501 group report and prototype, version 1, commit a0ba6c8]. Lingnan University. https://github.com/BICHENG/shape-journal', False),
        ],
        [
            ('Bland, J. M., & Altman, D. G. (1986). Statistical methods for assessing agreement between two methods of clinical measurement. ', False),
            ('The Lancet, 327', True),
            ('(8476), 307–310.', False),
        ],
        [
            ('Bland, J. M., & Altman, D. G. (1999). Measuring agreement in method comparison studies. ', False),
            ('Statistical Methods in Medical Research, 8', True),
            ('(2), 135–160.', False),
        ],
        [
            ('Hopkins, W. G. (2000). Measures of reliability in sports medicine and science. ', False),
            ('Sports Medicine, 30', True),
            ('(1), 1–15.', False),
        ],
        [
            ('International Organization for Standardization. (2018). ', False),
            ('ISO 20685-1:2018. 3-D scanning methodologies for internationally compatible anthropometric databases — Part 1: Evaluation protocol for body dimensions extracted from 3-D body scans', True),
            ('.', False),
        ],
        [
            ('Kanazawa, A., Black, M. J., Jacobs, D. W., & Malik, J. (2018). End-to-end recovery of human shape and pose. ', False),
            ('Proceedings of the IEEE Conference on Computer Vision and Pattern Recognition', True),
            (', 7122–7131.', False),
        ],
        [
            ('Kapur, J., & Ferkingstad, T. (2014). ', False),
            ('Monitoring physical body changes via image sensor', True),
            (' (U.S. Patent No. 8,913,809 B2). U.S. Patent and Trademark Office.', False),
        ],
        [
            ('Loper, M., Mahmood, N., Romero, J., Pons-Moll, G., & Black, M. J. (2015). SMPL: A skinned multi-person linear model. ', False),
            ('ACM Transactions on Graphics, 34', True),
            ('(6), Article 248. https://doi.org/10.1145/2816795.2818013', False),
        ],
        [
            ('Sárándi, I., & Pons-Moll, G. (2024). Neural localizer fields for continuous 3D human pose and shape estimation. ', False),
            ('Advances in Neural Information Processing Systems, 37', True),
            ('.', False),
        ],
        [
            ('Tan, M., & Le, Q. V. (2021). EfficientNetV2: Smaller models and faster training. ', False),
            ('Proceedings of Machine Learning Research, 139', True),
            (', 10096–10106.', False),
        ],
        [
            ('Ultralytics. (n.d.). ', False),
            ('Ultralytics YOLO26', True),
            (' [Model documentation]. https://docs.ultralytics.com/models/yolo26/', False),
        ],
        [
            ('Weir, J. P. (2005). Quantifying test-retest reliability using the intraclass correlation coefficient and the SEM. ', False),
            ('Journal of Strength and Conditioning Research, 19', True),
            ('(1), 231–240.', False),
        ],
        [
            ('World Health Organization. (2008). ', False),
            ('Waist circumference and waist–hip ratio: Report of a WHO expert consultation, Geneva, 8–11 December 2008', True),
            ('. World Health Organization.', False),
        ],
        [
            ('Zhang, Y., Sun, P., Jiang, Y., Yu, D., Weng, F., Yuan, Z., Luo, P., Liu, W., & Wang, X. (2022). ByteTrack: Multi-object tracking by associating every detection box. In ', False),
            ('Computer Vision – ECCV 2022', True),
            (' (pp. 1–21). Springer.', False),
        ],
    ]

    for segments in refs:
        p = document.add_paragraph()
        p.paragraph_format.left_indent = Cm(0.9)
        p.paragraph_format.first_line_indent = Cm(-0.9)
        p.paragraph_format.space_after = Pt(2)
        p.paragraph_format.line_spacing = 1.0
        for text, italic in segments:
            run = p.add_run(text)
            run.italic = italic
            run.font.size = Pt(8)

    document.core_properties.title = "重复三维人体测量中腰部的最小可检测变化：基于 Shape Journal 的仿真研究"
    document.core_properties.author = "ZHANG Meng 3229437"
    document.save(TARGET)
    print("saved:", TARGET)


if __name__ == "__main__":
    build()
