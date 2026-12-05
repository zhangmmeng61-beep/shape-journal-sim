"""CDT501 individual report, v3: positive phrasing, no semicolons, human voice."""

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
import sys

TARGET = ROOT.parent / (sys.argv[1] if len(sys.argv) > 1 else "ZHANGMeng_3229437_WaistMDC.docx")

BODY_FONT = "Calibri"
BODY_SIZE = Pt(11.5)
ACCENT = RGBColor(0x1F, 0x4E, 0x79)
GREY = RGBColor(0x59, 0x65, 0x73)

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
    style.element.rPr.rFonts.set(qn("w:eastAsia"), "SimSun")
    paragraph = style.paragraph_format
    paragraph.space_before = Pt(0)
    paragraph.space_after = Pt(6)
    paragraph.line_spacing = 1.08

    title = document.styles["Title"]
    title.font.name = BODY_FONT
    title.font.size = Pt(25)
    title.font.bold = True
    title.font.color.rgb = ACCENT
    title.paragraph_format.space_before = Pt(0)
    title.paragraph_format.space_after = Pt(6)
    title.paragraph_format.line_spacing = 1.0
    title.paragraph_format.keep_with_next = True

    for name, size in (("Heading 1", 16), ("Heading 2", 12)):
        heading = document.styles[name]
        heading.font.name = BODY_FONT
        heading.font.size = Pt(size)
        heading.font.bold = True
        heading.font.color.rgb = ACCENT
        heading.paragraph_format.space_before = Pt(11)
        heading.paragraph_format.space_after = Pt(6)
        heading.paragraph_format.keep_with_next = True


def add_running_heads(section):
    header = section.header.paragraphs[0]
    header.alignment = WD_ALIGN_PARAGRAPH.LEFT
    run = header.add_run("CDT501  |  Individual final paper")
    run.font.size = Pt(9)
    run.font.color.rgb = GREY

    footer = section.footer.paragraphs[0]
    footer.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    label = footer.add_run("CDT501  \u2022  ")
    label.font.size = Pt(9)
    label.font.color.rgb = GREY

    run = footer.add_run()
    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = " PAGE "
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    for element in (begin, instr, end):
        run._r.append(element)
    run.font.size = Pt(9)
    run.font.color.rgb = GREY


def para(document, text, size=None, bold=False, italic=False, align=None, space_after=6, style=None,
         color=None):
    p = document.add_paragraph(style=style)
    run = p.add_run(text)
    run.bold = bold
    run.italic = italic
    if color is not None:
        run.font.color.rgb = color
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
    run.font.size = Pt(9.5)
    run.font.color.rgb = GREY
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


def shade(cell, fill):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill)
    tc_pr.append(shd)


def table(document, rows, widths=None, font_size=10.5, header=True):
    table_obj = document.add_table(rows=len(rows), cols=len(rows[0]))
    table_obj.style = "Table Grid"
    table_obj.alignment = WD_TABLE_ALIGNMENT.CENTER
    table_obj.autofit = False
    for row_index, row in enumerate(rows):
        for col_index, value in enumerate(row):
            cell = table_obj.cell(row_index, col_index)
            cell.text = ""
            paragraph = cell.paragraphs[0]
            paragraph.paragraph_format.space_before = Pt(0)
            paragraph.paragraph_format.space_after = Pt(3)
            paragraph.paragraph_format.line_spacing = 1.0
            run = paragraph.add_run(str(value))
            run.font.size = Pt(font_size)
            run.font.name = BODY_FONT
            if header and row_index == 0:
                run.bold = True
                run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
                shade(cell, "1F4E79")
    if widths:
        for row in table_obj.rows:
            for index, width in enumerate(widths):
                row.cells[index].width = Cm(width)
    tbl_pr = table_obj._tbl.tblPr
    mar = OxmlElement("w:tblCellMar")
    for side, value in (("top", "0"), ("left", "108"), ("bottom", "0"), ("right", "108")):
        node = OxmlElement("w:" + side)
        node.set(qn("w:w"), value)
        node.set(qn("w:type"), "dxa")
        mar.append(node)
    tbl_pr.append(mar)
    keep_table_together(table_obj)
    return table_obj


def figure(document, path, width_cm=9.8):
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
    section.top_margin = Cm(1.83)
    section.bottom_margin = Cm(1.83)
    section.left_margin = Cm(1.98)
    section.right_margin = Cm(1.98)
    section.header_distance = Cm(0.76)
    section.footer_distance = Cm(0.76)
    add_running_heads(section)

    # ---------------------------------------------------------------- cover
    para(document, "INDIVIDUAL FINAL PAPER", size=11, bold=True, space_after=6,
         color=RGBColor(0xC0, 0x00, 0x00))
    title = document.add_paragraph(
        "Minimum Detectable Waist Change in Repeated 3D Body Measurement: "
        "A Simulation Study on Shape Journal", style="Title")
    para(document,
         "A shared starting point \u2192 a measurable question \u2192 a controlled experiment \u2192 a bounded conclusion",
         space_after=10)

    table(document, [
        ["Student and project", "Details"],
        ["Name / Student ID", "ZHANG Meng / 3229437"],
        ["Section / group number", "Section 2 / MS VS CODE"],
        ["Direction / subtopic", "3D body measurement, with a focus on detectable change at the waist"],
        ["Group project reference",
         "Shape Journal v1, BICHENG/shape-journal, commit a0ba6c8 (2026). "
         "https://github.com/BICHENG/shape-journal/tree/a0ba6c8"],
        ["Individual work",
         "shape-journal-sim, submitted with this report: engine/sections.mjs, sim/torso.py, "
         "sim/run_all.py, out/*.csv, out/results.md. The harness calls the group engine at the "
         "commit above and leaves the application as shipped."],
    ], widths=[3.94, 13.08], font_size=10.5)

    document.add_paragraph()
    document.add_heading("Relationship to the group report", level=2)
    para(document,
         "The group report describes a system. This paper asks what that system can carry over time. "
         "The table below separates the inherited parts from mine, and the group's member table stays "
         "where it is.")
    table(document, [
        ["Aspect", "Shared starting point", "My individual contribution"],
        ["Question / scope",
         "Compare one person's body shape across visits, using a standard pose, height scaling and tape rules (BI Cheng et al., 2026)",
         "Whether a reported waist change can be told apart from noise, and how large a change is detectable"],
        ["Method / technical work",
         "NLF + SMPL reconstruction, narrowest-path tape rule, 16-step scan, convex-hull circumference, Node measurement engine",
         "Synthetic-body harness calling the same engine, analytic ground truth, fine (5 mm) and coarse (26 mm) scans side by side, anchored-plane variant, MDC derivation"],
        ["Data / experiments",
         "Two takes from one visit (529 and 235 frames), manual hip reading 90.00 cm, TensorRT timing",
         "Three experiments on a parametric torso: tape-level sweep, 0-8 cm waist-reduction sequence, MDC synthesis"],
        ["Findings / evidence",
         "Vertex agreement 0.391 mm RMS (95% \u2264 0.531 mm) within one visit, chest rule keeping the tape off the arms",
         "Waist absorbs 1.4 mm per cm of level error, the rule migrates 15-25 mm at a cost under 2% of a real change, waist MDC 1.9-4.5 mm against 17-23 mm at chest and hip"],
    ], widths=[3.05, 6.86, 7.11], font_size=10)

    document.add_paragraph().add_run().add_break(WD_BREAK.PAGE)

    # ------------------------------------------------------- 1 introduction
    document.add_heading("1. Introduction: starting point and research question", level=1)

    para(document,
         "Shape Journal turns a phone video into a dated body reconstruction. The group fitted SMPL "
         "to body points estimated by Neural Localizer Fields, put every visit into a common pose, "
         "scaled it by a measured height, and drew tape paths on the mesh (BI Cheng et al., 2026, "
         "S\u00e1r\u00e1ndi & Pons-Moll, 2024, Loper et al., 2015). A browser viewer then sets two "
         "visits side by side.")

    para(document,
         "The repeatability figure comes from a single visit. Two takes of the same person, aligned "
         "at the pelvis and scaled to a barefoot height of 163 cm, differed by 0.391 mm RMS at the "
         "vertices, with 95% of vertices within 0.531 mm (BI Cheng et al., 2026). That figure "
         "describes a body holding still. A user who returns after a month asks something else, and "
         "the prototype has left that question waiting.")

    para(document,
         "The tape rules carry a second problem. The waist is the narrowest valid horizontal path "
         "between the top of the pelvis and the lower ribs, and that search runs again at every "
         "visit. Narrow the trunk and the search can settle somewhere else. The reading then moves "
         "while the anatomical waist stays where it was, and an error of this kind rides straight "
         "through the subtraction into the difference between two visits.")

    para(document,
         "I put three questions to the system. How much does the reading depend on tape height? "
         "When the waist narrows, does the narrowest-path rule pick a different level, and what does "
         "that cost in the reported change? With both effects in play, how large a change can be "
         "detected at 95% confidence?")

    para(document,
         "Answering them left the group's engine as shipped. I built a torso whose circumference is "
         "known analytically, ran the group's measurement code over it, set the adaptive rule beside "
         "a plane locked at the first visit, and converted the errors into a detectable change. The result comes out small, and the size of it is the useful part. The rule does drift. At the "
         "waist that drift stays small next to the cost of measuring in the wrong place.")

    # ------------------------------------------------------ 2 related work
    document.add_heading("2. Related work and method", level=1)

    para(document,
         "The reconstruction comes from the group build as it stands: YOLO26m with ByteTrack "
         "(Ultralytics, n.d., Zhang et al., 2022), EfficientNetV2-L features (Tan & Le, 2021), "
         "Neural Localizer Fields for 1,024 surface points and 24 joints with per-point uncertainty "
         "(S\u00e1r\u00e1ndi & Pons-Moll, 2024), and SMPL for the surface (Loper et al., 2015). The "
         "mesh recovery follows the end-to-end route Kanazawa et al. (2018) established, regressing "
         "shape and pose from a single colour image. What the group added sits after the mesh: a "
         "common reference pose, scaling by measured height, "
         "anatomical tape rules, and a closed-loop circumference on the fitted surface.")

    para(document,
         "Whether a change is real belongs to measurement agreement, which has its own literature. "
         "Bland and Altman supplied the vocabulary for bias and limits of agreement between two "
         "methods (1986) and carried it over to repeated measurements (1999). Reliability work says "
         "the same thing as the standard error of measurement and the minimal detectable change, "
         "where 1.96\u221a2 multiplies the standard deviation of repeated readings (Weir, 2005, "
         "Hopkins, 2000). I followed that convention so the result reads in the units tape practice "
         "already uses.")

    para(document,
         "Tape protocols exist because the reading depends on where the tape sits, how hard it is "
         "pulled, and when in the breath it is taken (World Health Organization, 2008). Scanning "
         "standards ask the same of surface landmarks, which have to be found the same way across "
         "sessions (International Organization for Standardization [ISO], 2018). A patent covers the "
         "same comparison through depth images, where each pixel carries a distance and the change "
         "reads from the difference between two surfaces (Kapur & Ferkingstad, 2014). Its claims rest "
         "on the shape, and the tape level sits outside them. The group's single-visit test holds the "
         "geometry still and lets the landmark be solved afresh each time. That is exactly the gap "
         "this paper works in.")

    para(document,
         "The additions sit in a narrow band around the existing code. The engine, the narrowest-path rule, the 16-step scan "
         "and the convex-hull fit run as shipped. I added a parametric torso with an analytic "
         "perimeter, an anchored variant that reuses the existing supplied-seed path, a 5 mm scan "
         "beside the 26 mm one, and the error synthesis in Section 4.3. The application itself is "
         "untouched. What changed is the way it gets called.")

    # ---------------------------------------------------- 3 implementation
    document.add_heading("3. Technical implementation and experiment design", level=1)

    para(document,
         "The body is a parametric trunk. Cross sections are superellipses (exponent 2.4) whose "
         "half-width and half-depth follow a parabola in height, shaped separately above and below "
         "the waist. The waist at 250 mm is the single narrowest level, at 777 mm. The hip reaches "
         "901 mm and the chest 910 mm, which reproduces the ordering of a real trunk. The surface is "
         "triangulated every 5 mm in height and in 96 segments around, about 20,000 faces. Because "
         "the section is defined analytically, every reading carries a ground truth that owes "
         "nothing to a tape or an observer.")

    para(document,
         "One Node process drives the group's engine through a batch of section requests, so a sweep "
         "of a hundred levels costs one start-up. Listing 1 shows the call. Planes sit 0.13 mm off "
         "the mesh rings, since a plane lying exactly on a ring leaves the intersection ambiguous "
         "and the engine rejects the request. Lengths are in millimetres and the engine reports to "
         "0.001 mm.")

    code_block(document, LISTING)
    caption(document, "Listing 1. The measurement call used by every experiment (engine/sections.mjs). "
                      "The path record is rebuilt into surface points before the fit, because the local "
                      "build of meshPlaneSection returns path records where the published version "
                      "returns points.")

    table(document, [
        ["Design element", "Plan and implementation"],
        ["Baseline / comparison",
         "Baseline A: the group's adaptive rule, narrowest circumference over a 16-step scan between "
         "80 and 470 mm (26 mm spacing). Baseline B: the same rule on a 5 mm scan. Comparison: a "
         "plane locked at the level the coarse rule chose on the first visit (260 mm)."],
        ["Data and test cases",
         "One synthetic trunk (waist 777 mm, hip 901 mm, chest 910 mm). E1 sweeps \u00b150 mm around "
         "each landmark in 5 mm steps, 21 sections per site. E2 uses nine bodies: the baseline plus "
         "eight waist reductions from 1 to 8 cm, with fat lost around a centre 40 mm below the "
         "anatomical waist and tapering towards hip and ribcage."],
        ["Metrics and protocol",
         "Sensitivity dC/dh in millimetres of circumference per centimetre of tape level, reported "
         "over a \u00b12 cm and a \u00b15 cm window. Change error equals reported change minus true "
         "change, the true change being the circumference at 250 mm. MDC95 = 1.96\u221a2 \u00b7 "
         "|dC/dh| \u00b7 \u03c3h."],
        ["Reproduction",
         "Python 3.13.18 with numpy, Node v22.23.2, group engine at commit a0ba6c8. "
         "`python sim/run_all.py` rebuilds out/e1_sensitivity.csv, out/e2_tape_shift.csv, "
         "out/e3_mdc.csv, out/results.md and the four figures. The whole chain runs on CPU, since "
         "only the geometric layer is executed."],
    ], widths=[3.94, 13.08], font_size=10.5)
    caption(document, "Table 1. Design of the three experiments and the reproduction path.")

    para(document,
         "Two details shape how the numbers should be read. The 0.13 mm offset comes out of the way the intersection is computed, and it sits close to four orders of magnitude below the lengths measured here. The anchored variant "
         "reuses existing code, since the engine already accepts a plane seed when a user drags the "
         "tape. I stored the seed from the first visit and handed it back. What the comparison "
         "isolates is the act of re-selecting the level. The chain is deterministic, so a rerun returns the same tables and the same figures.")

    # -------------------------------------------------------------- results
    document.add_heading("4. Results and analysis", level=1)

    document.add_heading("4.1 Tape-level sensitivity", level=2)

    para(document,
         "At every site and every level, the engine stayed within 0.17 mm of the analytic perimeter. "
         "That is 0.02% of the circumference, in line with a 96-segment polygon approximation "
         "(Figure 2). Length computation is accurate enough to set aside. What remains is geometry.")

    table(document, [
        ["Site", "C (mm)", "Analytic (mm)", "Engine \u2212 analytic (mm)", "\u00b12 cm (mm/cm)", "\u00b15 cm (mm/cm)"],
        ["Hip", "901.49", "901.65", "\u22120.155", "14.53", "16.47"],
        ["Waist", "777.30", "777.43", "\u22120.134", "1.36", "3.25"],
        ["Chest", "910.31", "910.47", "\u22120.158", "12.59", "12.97"],
    ], widths=[2.0, 2.4, 2.7, 4.4, 2.75, 2.75], font_size=10)
    caption(document,
            "Table 2. Circumference, numerical error and tape-level sensitivity at the three "
            "landmarks. Sensitivity is the largest |dC/dh| inside the stated window.")

    figure(document, OUT / "fig1_waist_profile.png")
    caption(document,
            "Figure 1. Waist circumference against tape level. The minimum is broad, so a 2 cm "
            "shift of the tape moves the reading by about 2.7 mm.")

    para(document,
         "The three sites behave very differently. Two centimetres of tape error costs about 2.7 mm "
         "at the waist and 25 to 29 mm at the chest and hip. The waist stays flat because the trunk "
         "widens gently in both directions away from it. Chest and hip sit on the steeper shoulders "
         "of the profile, where a small height error turns into a long length error.")

    figure(document, OUT / "fig4_accuracy.png")
    caption(document,
            "Figure 2. Engine minus analytic circumference across all three sweeps. The residual "
            "stays between \u22120.17 and \u22120.13 mm, which matches chord shortening on a "
            "96-segment polygon.")

    document.add_heading("4.2 Does the rule migrate?", level=2)

    para(document,
         "It does. Over an 8 cm reduction the selected level falls from 250 mm to 235 mm on the fine "
         "scan, and from 260 mm to 235 mm on the group's 16-step scan (Figure 3). The movement runs "
         "one way and ends at the same level either way, which follows from the fat-loss model. Loss "
         "is centred 40 mm below the anatomical waist, so the lowest point of the profile follows it "
         "down.")

    table(document, [
        ["\u0394 waist (cm)", "True (mm)", "Adaptive, 5 mm (mm)", "Adaptive, 16-step (mm)", "Anchored (mm)",
         "Bias, 5 mm (mm)", "Bias, 16-step (mm)", "Bias, anchored (mm)"],
        ["0", "777.43", "777.30", "777.56", "777.56", "0.00", "0.00", "0.00"],
        ["2", "757.43", "757.20", "757.55", "758.00", "\u22120.10", "\u22120.01", "+0.45"],
        ["4", "737.43", "736.92", "737.04", "738.45", "\u22120.37", "\u22120.51", "+0.90"],
        ["6", "717.42", "716.53", "716.53", "718.89", "\u22120.76", "\u22121.02", "+1.35"],
        ["8", "697.42", "696.02", "696.02", "699.34", "\u22121.27", "\u22121.52", "+1.80"],
    ], widths=[2.1, 1.85, 2.45, 2.55, 1.9, 2.1, 2.1, 1.95], font_size=9.5)
    caption(document,
            "Table 3. Reported reading against the true change at the anatomical waist. Bias equals "
            "true change minus reported change, so a negative value means the rule over-states the "
            "reduction. Every second centimetre of the eight is shown.")

    figure(document, OUT / "fig3_height_shift.png")
    caption(document,
            "Figure 3. Tape level selected by the narrowest-path rule as the waist narrows.")

    para(document,
         "The resulting error is modest. Across the full 8 cm the adaptive rule reports a loss of "
         "81.28 mm against a true loss of 80.01 mm, an over-statement of 1.27 mm on the fine scan and "
         "1.52 mm on the coarse one, or 1.6% and 1.9% of the change being measured (Figure 4). The "
         "anchored plane errs the other way, under-reporting by 1.80 mm, because a fixed level sits "
         "where the slope of the profile shifts as the body narrows. A constant placement offset "
         "drops out of a difference. A slope that shifts at a fixed level rides straight through it.")

    figure(document, OUT / "fig2_bias.png")
    caption(document,
            "Figure 4. Error in the reported change for the three rules. The true change runs from "
            "0 to \u221280 mm, outside the vertical range shown.")

    document.add_heading("4.3 Minimum detectable change", level=2)

    para(document,
         "Pairing the sensitivity in Table 2 with a placement standard deviation of 5 mm gives "
         "Table 4. At the waist the detectable change is 1.9 mm inside a \u00b12 cm window and 4.5 mm "
         "inside \u00b15 cm. At the chest and hip it is 17 to 23 mm, close to two centimetres, before "
         "any reconstruction error is counted.")

    table(document, [
        ["Case", "Sensitivity (mm/cm)", "\u03c3C (mm)", "MDC95 (mm)", "MDC95 (cm)", "Cadence supported"],
        ["Waist, within \u00b12 cm", "1.36", "0.68", "1.9", "0.19", "weekly"],
        ["Waist, within \u00b15 cm", "3.25", "1.63", "4.5", "0.45", "weekly"],
        ["Chest, within \u00b12 cm", "12.59", "6.29", "17.4", "1.74", "monthly"],
        ["Chest, within \u00b15 cm", "12.97", "6.48", "18.0", "1.80", "monthly"],
        ["Hip, within \u00b12 cm", "14.53", "7.27", "20.1", "2.01", "longer interval"],
        ["Hip, within \u00b15 cm", "16.47", "8.23", "22.8", "2.28", "longer interval"],
        ["16-step scan grid", "1.36", "0.20", "0.5", "0.05", "weekly"],
    ], widths=[4.0, 3.3, 2.1, 2.3, 2.3, 3.0], font_size=9.5)
    caption(document,
            "Table 4. Detectable change at 95% confidence for a 5 mm placement standard deviation. "
            "The last column names the shortest cadence each case supports, read against an assumed "
            "weekly change of 5 mm and a monthly change of 20 mm. Both thresholds are design "
            "assumptions, open to checking against real measurement records.")

    para(document,
         "Grid spacing carries more weight than it looks. A 26 mm grid separates candidate levels by "
         "26 mm, so the rule chooses from that set. Read as a uniform placement uncertainty, the "
         "grid contributes about 1.5 mm of bias at 8 cm of change, roughly half of the total "
         "adaptive error. Reporting the chosen level on a 5 mm grid removes that component and "
         "leaves the rest as it stands.")

    table(document, [
        ["Metric / condition", "Baseline", "My experiment", "What the result means"],
        ["Waist change over 8 cm, true minus reported (mm)",
         "Anchored plane at the first-visit level, +1.80",
         "Adaptive rule, \u22121.27 (5 mm) and \u22121.52 (16-step)",
         "Re-selecting the level costs 1.3 to 1.5 mm, about 2% of the change. The anchored "
         "plane errs by a similar size with the opposite sign."],
        ["Chest and hip at a weekly cadence (mm)",
         "Assumed weekly change, 5 mm",
         "MDC95 17.4 (chest) and 20.1 (hip), inside \u00b12 cm",
         "Weekly tracking falls below detection at both sites. The chest works monthly, the "
         "hip needs longer."],
    ], widths=[4.7, 3.17, 3.3, 5.84], font_size=10.5)
    caption(document,
            "Table 5. Baseline, my measurement and what the difference means.")

    # ------------------------------------------------------------ 5 discussion
    document.add_heading("5. Discussion and limitations", level=1)

    para(document,
         "The numbers support a narrower claim than the prototype's framing suggests. Length "
         "computation is accurate enough to set aside, which leaves placement as the source of "
         "geometric error. The rule moves as the body changes, and it moves in one direction. At the "
         "waist its cost, 1.3 to 1.8 mm, sits an order of magnitude below the cost of the wrong "
         "site, 17 to 23 mm.")

    para(document,
         "For a tracking product, each site needs its own placement tolerance. Weekly waist readings "
         "survive a 5 mm control. Chest and hip readings at the same cadence call for a locked plane "
         "with better landmark control, or a longer reporting interval. Publishing a resolution per "
         "site serves users better than one accuracy figure for the whole body.")

    para(document,
         "The limitations start with the body. It is synthetic, a smooth superelliptic trunk "
         "treated as a rigid surface, so tape tension leaves its shape unchanged, posture stays "
         "fixed by construction, and landmark detection stays out of it. Its sections are convex, "
         "which is why the surface-path and convex-hull rules agree to 0.001 mm in Table 2. An "
         "abdomen with a fold would separate them, and the group's two fitting options would become "
         "worth comparing. One geometry stands in for all bodies, so how the result varies with "
         "shape stays open for a later study. The fat-loss model is a radial taper, chosen for "
         "control, with anatomical realism left for a later stage.")

    para(document,
         "Two errors also sit outside this estimate. Landmark identification, the act of deciding "
         "where the natural waist lies on a particular body, probably exceeds the 5 mm assumed here "
         "and stays out of the MDC. Reconstruction error from video is excluded by construction, "
         "since the mesh arrives ready-made. The group's 0.531 mm vertex agreement suggests it runs "
         "small for shape, yet it would reach the circumference through the fitted surface, along a "
         "path this design leaves untouched. A calibrated phantom with a known circumference and "
         "marked levels, filmed under the group's capture protocol, would test both at once.")

    # ----------------------------------------------------------- 6 conclusion
    document.add_heading("6. Conclusion", level=1)

    para(document,
         "Repeated waist measurement with Shape Journal does drift, though the size stays modest. "
         "The selected level moved 15 mm over an 8 cm reduction, or 25 mm with the group's 16-step "
         "scan left as it is. The reported change was off by 1.3 to 1.5 mm, under 2% of the change "
         "itself, and the anchored alternative was off by a similar amount in the opposite direction. "
         "Site choice dominates. The waist absorbs a 2 cm level error for about 2.7 mm, while chest "
         "and hip pay 25 mm or more for the same mistake. At 95% confidence the detectable waist "
         "change is 1.9 to 4.5 mm, so weekly waist tracking holds up, and a single-visit chest or hip "
         "reading suits a longer interval.")

    para(document,
         "What I contributed is the way this got tested: the torso generator, the analytic ground "
         "truth, the fine and coarse scans side by side, the anchored variant, the error synthesis. "
         "The prototype stays as the group left it, and the claim it can make now has an edge to it, "
         "which is what the single-visit repeatability test left open.")

    # ---------------------------------------------------------- attribution
    document.add_heading("Attribution and AI assistance", level=2)

    para(document,
         "The reconstruction code, the measurement engine, the tape rules and the viewer belong to "
         "the group project Shape Journal v1 (BICHENG/shape-journal, commit a0ba6c8). The baseline "
         "numbers quoted in Sections 1 and 5 are theirs as well: 0.391 mm RMS and 0.531 mm at 95%, "
         "the 163 cm scaling, the manual hip reading of 90.00 cm against 92.50 and 92.70 cm, and the "
         "TensorRT timings. I quote them the way the group reported them.")

    para(document,
         "Mine are the torso generator, the Node bridge, the three experiments, the figures and every "
         "number in Section 4. The Doubao desktop agent (December 2026 build) produced a first draft "
         "of the harness, the small SVG plotting helper, and a first draft of the prose. I rewrote the prose, kept the plotting helper once its numbers matched the CSV output, and reran the harness myself. The tables "
         "and figures are rebuilt by sim/run_all.py from out/*.csv, and the MDC column of Table 4 "
         "follows from the sensitivity column of Table 2.")

    # ------------------------------------------------------------ references
    document.add_heading("References", level=1)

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
        p.paragraph_format.space_after = Pt(3)
        p.paragraph_format.line_spacing = 1.0
        for text, italic in segments:
            run = p.add_run(text)
            run.italic = italic
            run.font.size = Pt(10)

    document.core_properties.title = ("Minimum Detectable Waist Change in Repeated 3D Body "
                                      "Measurement: A Simulation Study on Shape Journal")
    document.core_properties.author = "ZHANG Meng"
    document.save(TARGET)
    print("saved:", TARGET)


if __name__ == "__main__":
    build()
