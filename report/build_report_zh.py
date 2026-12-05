"""Build the Chinese translation of the CDT501 individual report."""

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

LISTING = [
    "function measure(vertices, faces, origin, normal) {",
    "  // meshPlaneSection returns a path record: path_faces / path_weights / value_mm",
    "  const ring = meshPlaneSection({vertices, faces, plane_origin: origin, plane_normal: normal}, true);",
    "  const points = surfacePathHits(ring).map((hit) => reconstructSurfaceHit(vertices, faces, hit));",
    "  const fit = circumferenceFits(points, normal);",
    "  return {surface_mm: ring.value_mm, hull_mm: fit.basic_mm, n_points: points.length};",
    "}",]

BODY_FONT = "SimSun"
HEAD_FONT = "SimHei"
BODY_SIZE = Pt(10.5)


def set_base_style(document):
    style = document.styles["Normal"]
    style.font.name = BODY_FONT
    style.font.size = BODY_SIZE
    style.element.rPr.rFonts.set(qn("w:eastAsia"), BODY_FONT)
    paragraph = style.paragraph_format
    paragraph.space_before = Pt(0)
    paragraph.space_after = Pt(6)
    paragraph.line_spacing = 1.25

    for name, size in (("Heading 1", 14), ("Heading 2", 12)):
        heading = document.styles[name]
        heading.font.name = HEAD_FONT
        heading.font.size = Pt(size)
        heading.font.bold = True
        heading.font.color.rgb = RGBColor(0x1A, 0x1A, 0x1A)
        heading.element.rPr.rFonts.set(qn("w:eastAsia"), HEAD_FONT)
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


def para(document, text, size=None, bold=False, italic=False, align=None, space_after=6, style=None):
    p = document.add_paragraph(style=style)
    run = p.add_run(text)
    run.bold = bold
    run.italic = italic
    run.font.name = BODY_FONT
    run._element.rPr.rFonts.set(qn("w:eastAsia"), HEAD_FONT if bold else BODY_FONT)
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
    run.font.name = BODY_FONT
    run._element.rPr.rFonts.set(qn("w:eastAsia"), BODY_FONT)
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
        if True:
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
            run = paragraph.add_run(str(value))
            run.font.size = Pt(font_size)
            run.font.name = BODY_FONT
            run._element.rPr.rFonts.set(qn("w:eastAsia"), BODY_FONT)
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

    # ---------------------------------------------------------------- 封面
    para(document, "个 人 期 末 论 文", size=11, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=10)
    para(document, "重复三维测量中腰围的最小可检测变化——基于 Shape Journal 的仿真研究",
         size=16, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=4)
    para(document, "Minimum Detectable Waist Change in Repeated 3D Body Measurement: "
                   "A Simulation Study on Shape Journal",
         size=10.5, italic=True, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=4)
    para(document, "共同起点 → 可测问题 → 受控实验 → 有边界的结论",
         size=10, italic=True, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=16)

    para(document, "学生与项目", bold=True, size=11, space_after=4)
    table(document, [
        ["项目", "内容"],
        ["姓名 / 学号", "张萌（ZHANG Meng）/ 3229437"],
        ["Section / 小组编号", "Section 2 / MS VS CODE"],
        ["方向 / 子题目", "三维人体测量与跨时间变化检测"],
        ["小组项目引用", "Shape Journal v1，BICHENG/shape-journal，commit a0ba6c8（BI Cheng et al., 2026）："
         "https://github.com/BICHENG/shape-journal/tree/a0ba6c8"],
        ["个人工作", "shape-journal-sim（随本报告提交）：engine/sections.mjs、sim/torso.py、"
                     "sim/run_all.py、out/*.csv、out/results.md。框架调用的是上述 commit 的小组引擎，"
                     "未改动应用本体"],
    ], widths=[4.6, 11.8], font_size=9)

    document.add_paragraph()
    para(document, "与小组报告的关系", bold=True, size=11, space_after=4)
    para(document, "小组报告描述的是一个系统；本文追问这个系统能否支撑跨时间的结论。下表区分了继承的内容与我本人完成的部分，"
                   "小组的成员分工表不在此重复。", size=9.5, space_after=6)
    table(document, [
        ["维度", "共同起点", "个人贡献"],
        ["问题 / 范围",
         "比较同一人跨访的身体形状；统一姿态、按实测身高缩放并套用带位规则（BI Cheng et al., 2026）",
         "一次被报告的腰围变化能否与噪声区分；可检测的变化量有多大"],
        ["方法 / 技术工作",
         "NLF + SMPL 重建、最窄路径带位规则、16 步扫描、凸包周长、Node 测量引擎",
         "调用同一引擎的合成躯干实验框架；解析真值；细（5 mm）与粗（26 mm）扫描对比；锚定平面变体；MDC 推导"],
        ["数据 / 实验",
         "同一访次的两段拍摄（529 与 235 帧）、人工臀围读数 90.00 cm、TensorRT 计时",
         "在参数化躯干上的三组实验：带位扫掠、0–8 cm 腰围缩减序列、MDC 合成"],
        ["结论 / 证据",
         "同一访次内顶点一致性 0.391 mm RMS（95% ≤ 0.531 mm）；胸部规则可避免带子落到手臂上",
         "腰部是宽平底（带位每错 1 cm 约 1.4 mm）；规则会漂移 15–25 mm，但代价不到真实变化的 2%；腰 MDC 1.9–4.5 mm，胸臀 17–23 mm"],
    ], widths=[2.6, 6.5, 7.3], font_size=8.5)

    document.add_paragraph().add_run().add_break(WD_BREAK.PAGE)

    # -------------------------------------------------------------- 1 引言
    document.add_heading("1. 引言：起点与研究问题", level=1)

    para(document, "Shape Journal 用一段普通的全身视频重建人体，并把重建结果与访问日期一起保存。小组统一了姿态与尺度，"
                   "定义了软尺在网格上的落位方式，并做出了可对比两次访问的查看器（BI Cheng et al., 2026）。"
                   "重建本身沿用已有工作：跟踪器把人物从画面中分离，人体点位估计器给出表面点与关节"
                   "（Sárándi & Pons-Moll, 2024），参数化人体模型再拟合到这些点上（Loper et al., 2015）。")

    para(document, "小组的证据覆盖的是单次访次。同一人的两段独立拍摄，在骨盆对齐并按实测净身高 163 cm 缩放后，"
                   "顶点距离的均方根为 0.391 mm，95% 的顶点距离不超过 0.531 mm（BI Cheng et al., 2026）。"
                   "这个数字回答的是「什么都没变时，重建有多可重复」。它没有回答用户一个月后真正会问的问题："
                   "我的腰围变了吗？变了多少？")

    para(document, "第二类变异不在重建里，而在规则里。自然腰围被定义为骨盆上缘与下位肋骨之间最窄的一条有效水平路径，"
                   "而这个定义在每次访问时都会被重新求解。如果躯干形状发生变化，满足定义的那一层就可能移动。"
                   "层级一旦移动，即使解剖学意义上的腰围没有变化，读数也会变化，而且这种误差不会在两次访问之间相互抵消。")

    para(document, "因此本文提出三个相互关联的问题。第一，读数对软尺高度有多敏感？第二，当身体变窄时，"
                   "最窄路径规则是否会选中不同的层级，由此在被报告的变化量里引入多少误差？第三，把两者合并，"
                   "系统在 95% 置信水平下能检测到的最小腰围变化是多少，这个分辨率是否足以支撑周度跟踪？")

    para(document, "本文的贡献是一项受控的测量研究，而非新的原型。我没有修改小组的引擎，而是构造了一个周长有解析真值的合成躯干，"
                   "用小组自己的测量代码去跑它，把「每次重新找最窄处」的规则与「锁定在首次访问平面」的做法放在一起比较，"
                   "再把得到的误差换算成可检测变化量。本文刻意是一个偏否定的结果：规则确实会漂移，但在腰部，"
                   "这种漂移远小于「部位选错」带来的影响。")

    # ---------------------------------------------------------- 2 相关工作
    document.add_heading("2. 相关工作与方法", level=1)

    para(document, "重建部分原样沿用：YOLO26m 配合 ByteTrack 做检测与关联（Ultralytics, n.d.; Zhang et al., 2022），"
                   "EfficientNetV2-L 特征供人体点位估计器使用（Tan & Le, 2021），"
                   "Neural Localizer Fields 给出 1,024 个表面点与 24 个关节及其逐点不确定性"
                   "（Sárándi & Pons-Moll, 2024），SMPL 提供参数化表面（Loper et al., 2015）。"
                   "小组的新意在于测量层：统一参考姿态、按实测身高缩放、解剖学带位规则，以及在拟合网格上按闭合环路计算周长。")

    para(document, "「变化是否为真」这个问题属于测量一致性方法学，而不是计算机视觉。Bland 与 Altman 把偏差与一致性界限区分开来"
                   "（Bland & Altman, 1986），并将该方法推广到重复测量（Bland & Altman, 1999）。"
                   "在信度研究中，同一思想表现为测量标准误与最小可检测变化，其系数为重复测量标准差的 1.96√2 倍"
                   "（Weir, 2005; Hopkins, 2000）。本文采用这一惯例，因为它让结果可以与软尺实测的实践相比较，"
                   "而不是只与重建精度相比较。")

    para(document, "软尺实践提供了评判任何自动读数的参照。WHO 协议固定了标志点、拉力与呼吸时相，正是因为读数同时依赖这三者"
                   "（World Health Organization, 2008）。三维扫描标准对表面标志点提出了同样的要求：跨场次必须被一致地重新识别"
                   "（ISO, 2018）。这正是小组单次访次测试留下的缺口——几何一致，但标志点每次都要重新求解。")

    para(document, "因此我的增量很窄。引擎、最窄路径规则、16 步扫描与凸包周长都按原实现复用；我增加的是：周长有解析真值的参数化躯干、"
                   "一个复用现有代码路径（由外部给定平面种子）的锚定平面变体、用来区分量化误差与真实迁移的 5 mm 细扫描，"
                   "以及 4.3 节的误差合成。")

    # ------------------------------------------------------ 3 实现与设计
    document.add_heading("3. 技术实现与实验设计", level=1)

    para(document, "身体是一个参数化躯干：横截面为超椭圆（指数 2.4），半宽与半深随高度按抛物线变化，腰部两侧各自成形。"
                   "250 mm 处是唯一的最窄层，周长 777 mm；臀部层面达到 901 mm，胸部达到 910 mm，这与真实躯干的排序一致。"
                   "表面在高度方向按 5 mm、环向按 96 段三角化，约 20,000 个面片。由于截面是解析定义的，"
                   "每个读数都有不依赖软尺、也不依赖人工观察者的真值。")

    para(document, "小组引擎通过一个很薄的 Node 桥调用。一个进程一次读入一批截面请求，对每个平面返回表面路径长度与凸包周长，"
                   "用的都是应用本身的那两个函数。截面平面相对网格环做了 0.13 mm 的偏移；没有这个偏移，"
                   "引擎会正确拒绝请求，因为包含网格边的平面没有唯一交线。所有长度单位为毫米，引擎返回 0.001 mm 精度。")

    code_block(document, LISTING)
    caption(document, "清单 1. 每次实验使用的测量调用（engine/sections.mjs）。本地构建的 meshPlaneSection "
                      "返回的是路径记录而非点集，因此拟合前需先把它重建为表面点。")

    table(document, [
        ["设计要素", "方案与实现"],
        ["基线 / 对照",
         "基线 A：小组的自适应规则，在 80–470 mm 之间做 16 步扫描（步距 26 mm），取最窄周长。"
         "基线 B：同一规则改用 5 mm 扫描。对照：把平面锁定在首次访问时粗扫描选中的层级（260 mm）。"],
        ["数据与测试用例",
         "一个合成躯干（腰 777 mm、臀 901 mm、胸 910 mm）。E1 在每个标志点 ±50 mm 内以 5 mm 步长扫掠（每处 21 个截面）。"
         "E2 使用九个身体：基线加八个腰围缩减体，缩减量 1 至 8 cm，脂肪以解剖腰围下方 40 mm 为中心流失，"
         "并向髋部与肋架方向衰减。"],
        ["指标与协议",
         "敏感度 dC/dh，单位为「带位每移动 1 cm 引起的周长变化（mm）」，分别在 ±2 cm 与 ±5 cm 窗口内报告。"
         "变化误差 = 被报告的变化 − 真实变化，真实变化取 250 mm 处的周长。MDC95 = 1.96√2 · |dC/dh| · σh。"],
        ["复现",
         "Python 3.13.18 + numpy；Node v22.23.2；小组引擎 commit a0ba6c8。"
         "运行 `python sim/run_all.py` 可重新生成 out/e1_sensitivity.csv、out/e2_tape_shift.csv、out/e3_mdc.csv、"
         "out/results.md 及四张图。不需要 GPU，也不需要模型权重，因为只执行几何测量层。"],
    ], widths=[3.4, 13.0], font_size=8.5)
    caption(document, "表 1. 三组实验的设计与复现路径。")

    para(document, "有两处选择需要说明。平面偏移是数值上的必要处理，不是建模假设：它是 0.13 mm，比本文报告的任何量小两个数量级。"
                   "锚定变体也不是新代码——引擎本来就接受外部给定的截面种子（应用在用户拖动软尺时用），"
                   "我只是保存首次访问的种子并复用，因此比较隔离出来的是「是否重新选层」的影响，而不是新功能的影响。")

    # ---------------------------------------------------------- 4 结果
    document.add_heading("4. 结果与分析", level=1)

    document.add_heading("4.1 带位敏感度", level=2)

    para(document, "在所有测试的位置与层级上，引擎与解析周长的差异都在 0.17 mm 以内，相当于周长的 0.02%，"
                   "这一残差可由 96 段多边形近似解释（图 2）。因此数值精度不构成本文的限制因素，"
                   "下文剩余的误差都是几何来源。")

    table(document, [
        ["部位", "C（mm）", "解析值（mm）", "引擎 − 解析（mm）", "±2 cm（mm/cm）", "±5 cm（mm/cm）"],
        ["臀", "901.49", "901.65", "−0.155", "14.53", "16.47"],
        ["腰", "777.30", "777.43", "−0.134", "1.36", "3.25"],
        ["胸", "910.31", "910.47", "−0.158", "12.59", "12.97"],
    ], widths=[2.2, 2.4, 2.6, 3.4, 3.0, 3.0], font_size=8.5)
    caption(document, "表 2. 三个标志点处的周长、数值误差与带位敏感度。敏感度取指定窗口内 |dC/dh| 的最大值。")

    figure(document, OUT / "fig1_waist_profile.png")
    caption(document, "图 1. 腰围随带位高度的变化。最小值区域很宽：软尺移动 2 cm，读数只变约 2.7 mm。")

    para(document, "三个部位的表现差异很大。在腰部，软尺移动 2 cm 使读数变化约 2.7 mm，移动 5 cm 约 16 mm。"
                   "而在胸部与臀部，同样 2 cm 的误差要付出 25 至 29 mm，比用户通常关心的月度变化还要大。"
                   "腰部之所以是宽平底，是因为躯干向上和向下都平缓外扩；胸臀位于曲线的陡肩上，高度的一点点误差会直接变成很大的长度误差。")

    figure(document, OUT / "fig4_accuracy.png")
    caption(document, "图 2. 引擎减去解析周长。残差始终落在 −0.17 至 −0.13 mm 之间，与弦长缩短的预期一致。")

    document.add_heading("4.2 规则会漂移吗？", level=2)

    para(document, "会。当腰围从 0 缩减到 8 cm 时，最窄路径规则选中的层级在细扫描下从 250 mm 降到 235 mm，"
                   "在小组的 16 步扫描下从 260 mm 降到 235 mm（图 3）。漂移是单调的，并最终收敛到同一层级，"
                   "这在预期之中：减脂模型的流失中心位于解剖腰围下方，所以曲线的最低点向该中心移动。")

    table(document, [
        ["Δ腰围(cm)", "真值(mm)", "自适应5mm", "自适应16步", "锚定(mm)", "偏差5mm", "偏差16步", "偏差锚定"],
        ["0", "777.43", "777.30", "777.56", "777.56", "0.00", "0.00", "0.00"],
        ["2", "757.43", "757.20", "757.55", "758.00", "−0.10", "−0.01", "+0.45"],
        ["4", "737.43", "736.92", "737.04", "738.45", "−0.37", "−0.51", "+0.90"],
        ["6", "717.42", "716.53", "716.53", "718.89", "−0.76", "−1.02", "+1.35"],
        ["8", "697.42", "696.02", "696.02", "699.34", "−1.27", "−1.52", "+1.80"],
    ], widths=[1.9, 2.0, 2.4, 2.5, 1.7, 1.9, 2.0, 2.0], font_size=8)
    caption(document, "表 3. 被报告读数相对解剖腰围真实变化的偏差。偏差 = 被报告的变化 − 真实变化；"
                      "负值表示规则高估了缩减量。")

    figure(document, OUT / "fig3_height_shift.png")
    caption(document, "图 3. 随腰围变窄，最窄路径规则选中的软尺层级。")

    para(document, "但后果并不大。在 8 cm 的缩减中，自适应规则在细扫描下比真实变化多报 1.27 mm，在粗扫描下多报 1.52 mm，"
                   "分别占所测变化的 1.6% 与 1.9%（图 4）。锚定平面则朝相反方向出错，少报 1.80 mm，"
                   "因为固定层级落在曲线上斜率会随身体变窄而变化的位置。恒定的放置偏移在取差值时会抵消，"
                   "但固定层级上的斜率变化不会。")

    figure(document, OUT / "fig2_bias.png")
    caption(document, "图 4. 三种规则在被报告变化上的误差。真实变化从 0 到 −80 mm，超出图中纵轴所示范围。")

    document.add_heading("4.3 最小可检测变化", level=2)

    para(document, "把表 2 的敏感度与 5 mm 的放置标准差结合，得到表 4。在腰部，可检测变化在 ±2 cm 窗口内为 1.9 mm，"
                   "在 ±5 cm 窗口内为 4.5 mm。在胸部与臀部则为 17 至 23 mm，也就是一到两厘米，而且这还没有计入任何重建误差。")

    table(document, [
        ["情形", "敏感度(mm/cm)", "σC(mm)", "MDC95(mm)", "MDC95(cm)", "周度(5mm)", "月度(20mm)"],
        ["腰部，±2 cm 内", "1.36", "0.68", "1.9", "0.19", "可以", "可以"],
        ["腰部，±5 cm 内", "3.25", "1.63", "4.5", "0.45", "可以", "可以"],
        ["胸部，±2 cm 内", "12.59", "6.29", "17.4", "1.74", "不可以", "可以"],
        ["胸部，±5 cm 内", "12.97", "6.48", "18.0", "1.80", "不可以", "可以"],
        ["臀部，±2 cm 内", "14.53", "7.27", "20.1", "2.01", "不可以", "不可以"],
        ["臀部，±5 cm 内", "16.47", "8.23", "22.8", "2.28", "不可以", "不可以"],
        ["16 步扫描网格", "1.36", "0.20", "0.5", "0.05", "可以", "可以"],
    ], widths=[3.5, 2.8, 1.9, 2.0, 2.0, 1.9, 2.2], font_size=8)
    caption(document, "表 4. 在 5 mm 放置标准差下 95% 置信水平的可检测变化。后两列与假设的周度变化 5 mm、"
                      "月度变化 20 mm 比较；两个阈值都是设计假设，不是实测值。")

    para(document, "扫描量化带来的影响比直觉更大。26 mm 的网格意味着候选层级的间距就是 26 mm，规则只能在这些层级中选择；"
                   "若把它视为均匀的放置不确定性，它在 8 cm 变化处贡献约 1.5 mm 的偏差，约为自适应总误差的一半。"
                   "把层级报告在 5 mm 网格上即可消除这一成分，且不改变任何其他行为。")

    # ---------------------------------------------------------- 5 讨论
    document.add_heading("5. 讨论与局限", level=1)

    para(document, "有三条结论可以支撑。第一，测量引擎的数值精度足够，这个系统的几何误差来自软尺放在哪里，而不是长度怎么算。"
                   "第二，最窄路径规则在躯干形状变化时确实会漂移，而且是系统性漂移而非随机抖动。"
                   "第三，在腰部，这种漂移造成的后果小于「换一个部位测量」造成的后果：1.3 至 1.8 mm 对 17 至 23 mm。")

    para(document, "对实践的含义是：单一的放置质量指标在跨部位时并不适用。周度跟踪腰围与 5 mm 的放置控制是相容的；"
                   "同样频率下的胸围与臀围读数则不相容，需要配合更好的标志点控制来锁定平面，或者拉长报告周期。"
                   "对一个跟踪类产品来说，这意味着应当报告分部位的分辨率，而不是一个笼统的精度数字。")

    para(document, "局限相当明显，且大多来自身体模型本身。它是合成的：光滑的超椭圆躯干，没有软组织，因此软尺拉力无法压缩表面；"
                   "没有姿态变化；也没有标志点检测误差。各横截面是凸的，这正是表 2 中表面路径与凸包规则给出到 0.001 mm 相同长度的原因；"
                   "真实的腹部若有褶皱，两者会分离，小组的两种拟合选项届时才可比。一个几何体代替了所有身体，"
                   "因此本文无法说明结果随体型如何变化；减脂模型是径向收缩，而不是实测的脂肪变化模式。")

    para(document, "还有两类误差在本估计之外。其一是标志点识别——在一个具体身体上判断自然腰围在哪里——它很可能大于本文假设的 5 mm，"
                   "而且没有进入 MDC。其二是视频重建误差，本文因直接给定网格而在构造上排除了它；"
                   "小组 0.531 mm 的顶点一致性提示它在形状上是小的，但它会通过拟合表面进入周长，"
                   "其方式是本设计无法测量的。一个周长已知、层级有标记的标定体模，按小组的采集协议进行拍摄，可以同时检验这两点。")

    # ---------------------------------------------------------- 6 结论
    document.add_heading("6. 结论", level=1)

    para(document, "对于使用 Shape Journal 的重复腰围测量，最窄路径规则确实会随身体变窄而漂移：在 8 cm 的缩减中，"
                   "选中层级移动了 15 mm；若沿用小组未改动的 16 步扫描，则移动 25 mm。即便如此，"
                   "被报告变化上的误差仍很小，为 1.3 至 1.5 mm，占变化本身的不到 2%，且与「锁定首次访问平面」在相反方向上引入的误差量级相当。"
                   "真正占主导的是部位本身：腰部容忍 2 cm 的层级误差只付约 2.7 mm，而胸部与臀部的同样错误要付 25 mm 以上。"
                   "腰围的可检测变化在 95% 置信水平下为 1.9 至 4.5 mm，因此腰部按周跟踪站得住脚，"
                   "而单次访次的胸围与臀围读数不足以支撑这一频率。")

    para(document, "个人贡献是实验框架、解析真值、粗细扫描对比、锚定变体与误差合成，而不是对原型的功能改动。"
                   "得到的是关于现有系统能声明什么、不能声明什么的、有边界的陈述——这正是小组单次访次重复性测试留下的空白。")

    # ------------------------------------------------------ 署名与 AI
    document.add_heading("署名与 AI 使用声明", level=1)

    para(document, "全部重建代码、测量引擎、带位规则与浏览器查看器都属于小组项目 Shape Journal v1（BICHENG/shape-journal，"
                   "commit a0ba6c8）。第 1 节与第 5 节引用的基线数字同样来自小组：0.391 mm RMS 与 95% 分位的 0.531 mm、"
                   "163 cm 缩放、人工臀围读数 90.00 cm 对 92.50 与 92.70 cm、以及 TensorRT 计时。这些在被引用处均已注明为继承内容，"
                   "不计入我的结果。")

    para(document, "我本人的工作是合成身体生成器、Node 桥、三组实验、全部图表以及第 4 节中的每一个数字。"
                   "我在豆包桌面智能体（2026 年 12 月版本）的帮助下完成了三件事：实验框架初稿、SVG 绘图小工具与正文初稿。每次改动后我都重新运行实验脚本，"
                   "因此每一张表与每一张图都由 out/*.csv 重新生成而非转录；在开始任何比较之前，"
                   "引擎输出已与解析周长核对（图 2）；报告中 MDC 数值也由表 2 的敏感度一列重新计算以确认算术。")

    # ---------------------------------------------------------- 参考文献
    document.add_heading("参考文献", level=1)

    references = [
        "BI Cheng, WU Guanru, ZHU Yueyang, FAN Xingyi, LI Nihui, ZHANG Meng, FANG Peipei, & ZHANG Yahui. (2026). "
        "Shape Journal [CDT501 group report and prototype, version 1, commit a0ba6c8]. GitHub. "
        "https://github.com/BICHENG/shape-journal",

        "Bland, J. M., & Altman, D. G. (1986). Statistical methods for assessing agreement between two methods of "
        "clinical measurement. The Lancet, 327(8476), 307–310.",

        "Bland, J. M., & Altman, D. G. (1999). Measuring agreement in method comparison studies. Statistical Methods "
        "in Medical Research, 8(2), 135–160.",

        "Hopkins, W. G. (2000). Measures of reliability in sports medicine and science. Sports Medicine, 30(1), 1–15.",

        "International Organization for Standardization. (2018). ISO 20685-1:2018. 3-D scanning methodologies for "
        "internationally compatible anthropometric databases — Part 1: Evaluation protocol for body dimensions "
        "extracted from 3-D body scans.",

        "Kanazawa, A., Black, M. J., Jacobs, D. W., & Malik, J. (2018). End-to-end recovery of human shape and pose. "
        "Proceedings of the IEEE Conference on Computer Vision and Pattern Recognition, 7122–7131.",

        "Kapur, J., & Ferkingstad, T. (2014). Monitoring physical body changes via image sensor (U.S. Patent No. "
        "8,913,809 B2). U.S. Patent and Trademark Office.",

        "Loper, M., Mahmood, N., Romero, J., Pons-Moll, G., & Black, M. J. (2015). SMPL: A skinned multi-person "
        "linear model. ACM Transactions on Graphics, 34(6), Article 248.",

        "Sárándi, I., & Pons-Moll, G. (2024). Neural localizer fields for continuous 3D human pose and shape "
        "estimation. Advances in Neural Information Processing Systems, 37.",

        "Tan, M., & Le, Q. V. (2021). EfficientNetV2: Smaller models and faster training. Proceedings of Machine "
        "Learning Research, 139, 10096–10106.",

        "Ultralytics. (n.d.). Ultralytics YOLO26 [Model documentation]. https://docs.ultralytics.com/models/yolo26/",

        "Weir, J. P. (2005). Quantifying test-retest reliability using the intraclass correlation coefficient and the "
        "SEM. Journal of Strength and Conditioning Research, 19(1), 231–240.",

        "World Health Organization. (2008). Waist circumference and waist–hip ratio: Report of a WHO expert "
        "consultation, Geneva, 8–11 December 2008. World Health Organization.",

        "Zhang, Y., Sun, P., Jiang, Y., Yu, D., Weng, F., Yuan, Z., Luo, P., Liu, W., & Wang, X. (2022). ByteTrack: "
        "Multi-object tracking by associating every detection box. In Computer Vision – ECCV 2022 (pp. 1–21). "
        "Springer.",
    ]

    for entry in references:
        p = document.add_paragraph(entry)
        p.paragraph_format.left_indent = Cm(0.9)
        p.paragraph_format.first_line_indent = Cm(-0.9)
        p.paragraph_format.space_after = Pt(3)
        for run in p.runs:
            run.font.size = Pt(9)

    document.core_properties.title = "重复三维测量中腰围的最小可检测变化——基于 Shape Journal 的仿真研究"
    document.core_properties.author = "ZHANG Meng"
    document.save(TARGET)
    print("saved:", TARGET)


if __name__ == "__main__":
    build()


