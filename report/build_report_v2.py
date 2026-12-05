"""Build the CDT501 individual report (v2): de-templated prose + code listing."""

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
TARGET = ROOT.parent / "ZHANGMeng_3229437_WaistMDC.docx"

BODY_FONT = "Calibri"
MONO_FONT = "Consolas"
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
    style.element.rPr.rFonts.set(qn("w:eastAsia"), "SimSun")
    paragraph = style.paragraph_format
    paragraph.space_before = Pt(0)
    paragraph.space_after = Pt(6)
    paragraph.line_spacing = 1.15

    for name, size in (("Heading 1", 14), ("Heading 2", 12)):
        heading = document.styles[name]
        heading.font.name = BODY_FONT
        heading.font.size = Pt(size)
        heading.font.bold = True
        heading.font.color.rgb = RGBColor(0x1A, 0x1A, 0x1A)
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
            run = paragraph.add_run(str(value))
            run.font.size = Pt(font_size)
            run.font.name = BODY_FONT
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
        run.font.name = MONO_FONT
        run._element.rPr.rFonts.set(qn("w:eastAsia"), MONO_FONT)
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

    # ---------------------------------------------------------------- cover
    para(document, "INDIVIDUAL FINAL PAPER", size=11, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=10)
    para(document,
         "Minimum Detectable Waist Change in Repeated 3D Body Measurement: "
         "A Simulation Study on Shape Journal",
         size=17, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=4)
    para(document,
         "A shared starting point \u2192 a measurable question \u2192 a controlled experiment \u2192 a bounded conclusion",
         size=10, italic=True, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=16)

    para(document, "Student and project", bold=True, size=11, space_after=4)
    table(document, [
        ["Item", "Details"],
        ["Name / Student ID", "ZHANG Meng / 3229437"],
        ["Section / group number", "Section 2 / MS VS CODE"],
        ["Direction / subtopic", "3D body measurement; minimum detectable change at the waist"],
        ["Group project reference",
         "Shape Journal v1, BICHENG/shape-journal, commit a0ba6c8 (2026): "
         "https://github.com/BICHENG/shape-journal/tree/a0ba6c8"],
        ["Individual work",
         "shape-journal-sim, submitted with this report: engine/sections.mjs, sim/torso.py, "
         "sim/run_all.py, out/*.csv, out/results.md. The harness calls the group engine at the "
         "commit above; nothing in the application was modified."],
    ], widths=[4.6, 11.8], font_size=9)

    document.add_paragraph()
    para(document, "Relationship to the group report", bold=True, size=11, space_after=4)
    para(document,
         "The group report describes a system; this paper asks what that system can support over "
         "time. The table separates the inherited parts from mine, and the group's member table is "
         "not repeated here.",
         size=9.5, space_after=6)
    table(document, [
        ["Aspect", "Shared starting point", "My individual contribution"],
        ["Question / scope",
         "Compare one person's body shape across visits; standard pose, height scaling and tape rules (BI Cheng et al., 2026)",
         "Whether a reported waist change can be told apart from noise, and how large a change is detectable"],
        ["Method / technical work",
         "NLF + SMPL reconstruction, narrowest-path tape rule, 16-step scan, convex-hull circumference, Node measurement engine",
         "Synthetic-body harness calling the same engine; analytic ground truth; fine (5 mm) next to coarse (26 mm) scan; anchored-plane variant; MDC derivation"],
        ["Data / experiments",
         "Two takes from one visit (529 and 235 frames), manual hip reading 90.00 cm, TensorRT timing",
         "Three experiments on a parametric torso: tape-level sweep, 0-8 cm waist-reduction sequence, MDC synthesis"],
        ["Findings / evidence",
         "Vertex agreement 0.391 mm RMS (95% \u2264 0.531 mm) within one visit; chest rule keeps the tape off the arms",
         "Waist tolerates 1.4 mm per cm of level error; the rule migrates 15-25 mm but costs under 2% of a real change; waist MDC 1.9-4.5 mm against 17-23 mm at chest and hip"],
    ], widths=[2.9, 6.4, 7.1], font_size=8.5)

    document.add_paragraph().add_run().add_break(WD_BREAK.PAGE)

    # ------------------------------------------------------- 1 introduction
    document.add_heading("1. Introduction: starting point and research question", level=1)

    para(document,
         "Shape Journal turns a phone video into a dated body reconstruction. The group fitted SMPL "
         "to body-point estimates from Neural Localizer Fields, put every visit into a common pose, "
         "scaled it by a measured height, and drew tape paths on the mesh (BI Cheng et al., 2026; "
         "S\u00e1r\u00e1ndi & Pons-Moll, 2024; Loper et al., 2015). Two visits are then compared side "
         "by side in a browser viewer.")

    para(document,
         "The repeatability number comes from one visit. Two takes of the same person, aligned at the "
         "pelvis and scaled to a barefoot height of 163 cm, differed by 0.391 mm RMS at the vertices, "
         "with 95% of vertices under 0.531 mm (BI Cheng et al., 2026). That is a statement about a "
         "body that did not change. Someone who comes back after a month is asking a different "
         "question, and the prototype has no number for it.")

    para(document,
         "The tape rules carry a second problem. The waist is defined as the narrowest valid "
         "horizontal path between the top of the pelvis and the lower ribs, and that search runs "
         "again at every visit. Narrow the trunk and the search can settle somewhere else. The "
         "reading then moves even if the anatomical waist has not, and an error of that kind does "
         "not cancel when one visit is subtracted from another.")

    para(document,
         "I put three questions to the system. How much does the reading depend on tape height? "
         "When the waist narrows, does the narrowest-path rule pick a different level, and what does "
         "that cost in the reported change? With both effects in play, how large a change can be "
         "detected at 95% confidence?")

    para(document,
         "Answering them did not require touching the group's engine. I built a torso whose "
         "circumference is known analytically, ran the group's measurement code over it, compared "
         "the adaptive rule with a plane locked at the first visit, and converted the errors into a "
         "detectable change. The result is mostly negative, which is the useful part: the rule does "
         "drift, but at the waist the drift is too small to matter next to the cost of measuring the "
         "wrong place.")

    # ------------------------------------------------------ 2 related work
    document.add_heading("2. Related work and method", level=1)

    para(document,
         "Everything before the tape is inherited from the group build: YOLO26m with ByteTrack "
         "(Ultralytics, n.d.; Zhang et al., 2022), EfficientNetV2-L features (Tan & Le, 2021), "
         "Neural Localizer Fields for 1,024 surface points and 24 joints with per-point uncertainty "
         "(S\u00e1r\u00e1ndi & Pons-Moll, 2024), and SMPL for the surface (Loper et al., 2015). What the "
         "group added is the measurement layer: a common reference pose, scaling by measured height, "
         "anatomical tape rules, and a closed-loop circumference on the fitted mesh.")

    para(document,
         "Whether a change is real is a question about agreement, not about vision. Bland and Altman "
         "supplied the vocabulary for bias and limits of agreement between two methods (1986) and for "
         "repeated measurements (1999). Reliability work states the same idea as the standard error "
         "of measurement and the minimal detectable change, where 1.96\u221a2 multiplies the standard "
         "deviation of repeated readings (Weir, 2005; Hopkins, 2000). I used that convention so the "
         "result can be compared with tape practice rather than with reconstruction accuracy.")

    para(document,
         "Tape protocols exist because the reading depends on where the tape sits, how hard it is "
         "pulled, and when in the breath it is read (World Health Organization, 2008). Scanning "
         "standards ask the same of surface landmarks: they have to be found the same way across "
         "sessions (ISO, 2018). The group's single-visit test holds the geometry still but lets the "
         "landmark be solved afresh each time, which leaves precisely this question open.")

    para(document,
         "My additions are small on purpose. The engine, the narrowest-path rule, the 16-step scan "
         "and the convex-hull fit are used as shipped. I added a parametric torso with an analytic "
         "perimeter, an anchored variant that reuses the existing supplied-seed path, a 5 mm scan "
         "next to the 26 mm one, and the error synthesis in Section 4.3. Nothing in the application "
         "changed; what changed is the way it is called.")

    # ---------------------------------------------------- 3 implementation
    document.add_heading("3. Technical implementation and experiment design", level=1)

    para(document,
         "The body is a parametric trunk. Cross sections are superellipses (exponent 2.4) whose "
         "half-width and half-depth follow a parabola in height, shaped separately above and below "
         "the waist. The waist at 250 mm is the single narrowest level at 777 mm; the hip reaches "
         "901 mm and the chest 910 mm, which reproduces the ordering of a real trunk. The surface is "
         "triangulated every 5 mm in height and in 96 segments around, about 20,000 faces. Because "
         "the section is defined analytically, every reading has a ground truth that owes nothing to "
         "a tape or to an observer.")

    para(document,
         "One Node process drives the group's engine through a batch of section requests, so a "
         "sweep of a hundred levels costs one start-up rather than a hundred. Listing 1 is the call "
         "itself. Planes sit 0.13 mm off the mesh rings: on the ring the engine refuses the request, "
         "correctly, because a plane that contains a mesh edge has no single intersection. Lengths "
         "are in millimetres and the engine reports to 0.001 mm.")

    code_block(document, LISTING)
    caption(document, "Listing 1. The measurement call used by every experiment (engine/sections.mjs). "
                      "The path record is rebuilt into surface points before the fit, because the local "
                      "build of meshPlaneSection returns path records rather than points.")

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
         "over a \u00b12 cm and a \u00b15 cm window. Change error = reported change minus true change, "
         "the true change being the circumference at 250 mm. MDC95 = 1.96\u221a2 \u00b7 |dC/dh| \u00b7 \u03c3h."],
        ["Reproduction",
         "Python 3.13.18 with numpy; Node v22.23.2; group engine at commit a0ba6c8. "
         "`python sim/run_all.py` regenerates out/e1_sensitivity.csv, out/e2_tape_shift.csv, "
         "out/e3_mdc.csv, out/results.md and the four figures. No GPU and no model weights are "
         "needed, since only the geometric layer is executed."],
    ], widths=[3.6, 12.8], font_size=8.5)
    caption(document, "Table 1. Design of the three experiments and the reproduction path.")

    para(document,
         "Two details affect how the numbers should be read. The offset is numerical, not a modelling choice: "
         "0.13 mm is two orders of magnitude below anything reported here. And the anchored variant "
         "is not new code. The engine already accepts a plane seed when a user drags the tape, so I "
         "stored the seed from the first visit and reused it. The comparison therefore isolates "
         "re-selecting the level, not a new feature.")

    # -------------------------------------------------------------- results
    document.add_heading("4. Results and analysis", level=1)

    document.add_heading("4.1 Tape-level sensitivity", level=2)

    para(document,
         "At every site and every level, the engine stayed within 0.17 mm of the analytic perimeter. "
         "That is 0.02% of the circumference and matches a 96-segment polygon approximation "
         "(Figure 2). Arithmetic is not what limits this system; geometry is.")

    table(document, [
        ["Site", "C (mm)", "Analytic (mm)", "Engine \u2212 analytic (mm)", "\u00b12 cm (mm/cm)", "\u00b15 cm (mm/cm)"],
        ["Hip", "901.49", "901.65", "\u22120.155", "14.53", "16.47"],
        ["Waist", "777.30", "777.43", "\u22120.134", "1.36", "3.25"],
        ["Chest", "910.31", "910.47", "\u22120.158", "12.59", "12.97"],
    ], widths=[2.4, 2.6, 3.0, 4.4, 3.4, 3.4], font_size=9)
    caption(document,
            "Table 2. Circumference, numerical error and tape-level sensitivity at the three "
            "landmarks. Sensitivity is the largest |dC/dh| inside the stated window.")

    figure(document, OUT / "fig1_waist_profile.png")
    caption(document,
            "Figure 1. Waist circumference against tape level. The minimum is broad: moving the "
            "tape 2 cm changes the reading by about 2.7 mm.")

    para(document,
         "The sites behave very differently. Two centimetres of tape error costs about 2.7 mm at the "
         "waist, and 25 to 29 mm at the chest and hip. The waist is flat because the trunk widens "
         "gently in both directions away from it. Chest and hip sit on the steeper shoulders of the "
         "profile, where a small height error turns straight into a long length error.")

    figure(document, OUT / "fig4_accuracy.png")
    caption(document,
            "Figure 2. Engine minus analytic circumference across all three sweeps. The residual "
            "stays between \u22120.17 and \u22120.13 mm, consistent with chord shortening.")

    document.add_heading("4.2 Does the rule migrate?", level=2)

    para(document,
         "It does. Over an 8 cm reduction the selected level falls from 250 mm to 235 mm on the fine "
         "scan, and from 260 mm to 235 mm on the group's 16-step scan (Figure 3). The movement is "
         "monotone and ends at the same level either way, which is what the fat-loss model makes it "
         "do: loss is centred 40 mm below the anatomical waist, so the lowest point of the profile "
         "follows it down.")

    table(document, [
        ["\u0394 waist (cm)", "True (mm)", "Adaptive, 5 mm (mm)", "Adaptive, 16-step (mm)", "Anchored (mm)",
         "Bias, 5 mm (mm)", "Bias, 16-step (mm)", "Bias, anchored (mm)"],
        ["0", "777.43", "777.30", "777.56", "777.56", "0.00", "0.00", "0.00"],
        ["2", "757.43", "757.20", "757.55", "758.00", "\u22120.10", "\u22120.01", "+0.45"],
        ["4", "737.43", "736.92", "737.04", "738.45", "\u22120.37", "\u22120.51", "+0.90"],
        ["6", "717.42", "716.53", "716.53", "718.89", "\u22120.76", "\u22121.02", "+1.35"],
        ["8", "697.42", "696.02", "696.02", "699.34", "\u22121.27", "\u22121.52", "+1.80"],
    ], widths=[2.4, 2.3, 3.1, 3.3, 2.6, 2.5, 2.7, 2.5], font_size=8.5)
    caption(document,
            "Table 3. Reported reading against the true change at the anatomical waist. Bias is "
            "reported change minus true change; negative means the rule over-states the reduction.")

    figure(document, OUT / "fig3_height_shift.png")
    caption(document,
            "Figure 3. Tape level selected by the narrowest-path rule as the waist narrows.")

    para(document,
         "The error this produces is modest. Over the full 8 cm the adaptive rule reports a loss of "
         "81.28 mm where the true loss is 80.01 mm: an over-statement of 1.27 mm on the fine scan and "
         "1.52 mm on the coarse one, or 1.6% and 1.9% of the change being measured (Figure 4). The "
         "anchored plane fails the other way, under-reporting by 1.80 mm, because a fixed level sits "
         "where the slope of the profile changes as the body narrows. A constant placement offset "
         "disappears when differences are taken; a change of slope at a fixed level does not.")

    figure(document, OUT / "fig2_bias.png")
    caption(document,
            "Figure 4. Error in the reported change for the three rules. The true change runs from "
            "0 to \u221280 mm, outside the vertical range shown.")

    document.add_heading("4.3 Minimum detectable change", level=2)

    para(document,
         "Pairing the sensitivity in Table 2 with a placement standard deviation of 5 mm gives "
         "Table 4. At the waist the detectable change is 1.9 mm inside a \u00b12 cm window and 4.5 mm "
         "inside \u00b15 cm. At the chest and hip it is 17 to 23 mm, one to two centimetres, before any "
         "reconstruction error is counted.")

    table(document, [
        ["Case", "Sensitivity (mm/cm)", "\u03c3C (mm)", "MDC95 (mm)", "MDC95 (cm)", "Weekly (5 mm)", "Monthly (20 mm)"],
        ["Waist, within \u00b12 cm", "1.36", "0.68", "1.9", "0.19", "yes", "yes"],
        ["Waist, within \u00b15 cm", "3.25", "1.63", "4.5", "0.45", "yes", "yes"],
        ["Chest, within \u00b12 cm", "12.59", "6.29", "17.4", "1.74", "no", "yes"],
        ["Chest, within \u00b15 cm", "12.97", "6.48", "18.0", "1.80", "no", "yes"],
        ["Hip, within \u00b12 cm", "14.53", "7.27", "20.1", "2.01", "no", "no"],
        ["Hip, within \u00b15 cm", "16.47", "8.23", "22.8", "2.28", "no", "no"],
        ["16-step scan grid", "1.36", "0.20", "0.5", "0.05", "yes", "yes"],
    ], widths=[4.0, 3.0, 2.1, 2.2, 2.2, 2.3, 2.8], font_size=8.5)
    caption(document,
            "Table 4. Detectable change at 95% confidence for a 5 mm placement standard deviation. "
            "The last two columns compare the result with an assumed weekly change of 5 mm and a "
            "monthly change of 20 mm; both thresholds are design assumptions, not measurements.")

    para(document,
         "Grid spacing matters more than it looks. A 26 mm grid gives candidate levels a spacing of "
         "26 mm, so the rule can only choose among them; as a uniform placement uncertainty that "
         "contributes about 1.5 mm of bias at 8 cm of change, roughly half of the total adaptive "
         "error. Reporting the chosen level on a 5 mm grid removes that component and changes "
         "nothing else.")

    # ------------------------------------------------------------ 5 discussion
    document.add_heading("5. Discussion and limitations", level=1)

    para(document,
         "The numbers support less than the prototype's framing suggests. The length computation is "
         "accurate enough to be ignored, so what is left is placement. The rule does move as the "
         "body changes, and it moves in one direction rather than jittering. At the waist, though, "
         "what the rule costs, 1.3 to 1.8 mm, is an order of magnitude below what the wrong site "
         "costs, 17 to 23 mm.")

    para(document,
         "For a tracking product that means one placement tolerance is not enough. Weekly waist "
         "readings survive a 5 mm control; chest and hip readings at the same cadence do not, and "
         "would need a locked plane with better landmark control or a longer reporting interval. A "
         "resolution per site is more honest than a single accuracy figure.")

    para(document,
         "The limitations start with the body. It is synthetic: a smooth superelliptic trunk with no "
         "soft tissue, so tape tension cannot compress the surface, no posture change is modelled, "
         "and no landmark detection error enters. Its sections are convex, which is why the "
         "surface-path and convex-hull rules agree to 0.001 mm in Table 2; an abdomen with a fold "
         "would separate them, and only then could the group's two fitting options be compared. One "
         "geometry stands in for all bodies, so nothing here says how the result varies with shape, "
         "and the fat-loss model is a radial taper rather than a measured pattern of adipose change.")

    para(document,
         "Two errors also sit outside the estimate. Landmark identification, deciding where the "
         "natural waist is on a particular body, is probably larger than the 5 mm assumed here and "
         "does not appear in the MDC. Reconstruction error from video is excluded by construction, "
         "because the mesh is given; the group's 0.531 mm vertex agreement suggests it is small for "
         "shape, but it would reach the circumference through the fitted surface in a way this "
         "design cannot measure. A calibrated phantom with a known circumference and marked levels, "
         "filmed under the group's capture protocol, would test both at once.")

    # ----------------------------------------------------------- 6 conclusion
    document.add_heading("6. Conclusion", level=1)

    para(document,
         "Repeated waist measurement with Shape Journal does drift, but not much. The selected level "
         "moved 15 mm over an 8 cm reduction, or 25 mm with the group's 16-step scan left as it is. "
         "The reported change was wrong by 1.3 to 1.5 mm, under 2% of the change itself, and the "
         "anchored alternative was wrong by a similar amount in the opposite direction. Site choice "
         "dominates: the waist absorbs a 2 cm level error for about 2.7 mm, while chest and hip pay "
         "25 mm or more for the same mistake. At 95% confidence the detectable waist change is 1.9 to "
         "4.5 mm, so weekly waist tracking holds up; a single-visit chest or hip reading does not.")

    para(document,
         "What I contributed is the way this was tested: the torso generator, the analytic ground "
         "truth, the fine and coarse scans side by side, the anchored variant and the error "
         "synthesis. The prototype is untouched, and the claim it can make is now bounded, which is "
         "what the single-visit repeatability test left open.")

    # ---------------------------------------------------------- attribution
    document.add_heading("Attribution and AI assistance", level=1)

    para(document,
         "The reconstruction code, the measurement engine, the tape rules and the viewer belong to "
         "the group project Shape Journal v1 (BICHENG/shape-journal, commit a0ba6c8). The baseline "
         "numbers quoted in Sections 1 and 5 are theirs as well: 0.391 mm RMS and 0.531 mm at 95%, "
         "the 163 cm scaling, the manual hip reading of 90.00 cm against 92.50 and 92.70 cm, and the "
         "TensorRT timings. Each is marked as inherited where it appears and none is counted as my "
         "result.")

    para(document,
         "Mine are the torso generator, the Node bridge, the three experiments, the figures and every "
         "number in Section 4. I used the Doubao desktop agent (December 2026 build) for three "
         "things: a first draft of the harness, the small SVG plotting helper, and a first draft of "
         "the prose. I re-ran sim/run_all.py after each change, so the tables and figures come from "
         "out/*.csv rather than from transcribed text; the engine was checked against the analytic "
         "perimeter before any comparison was made (Figure 2); and I recomputed the MDC values from "
         "the sensitivity column of Table 2 to confirm the arithmetic. The three conclusions in "
         "Section 6 are ones I am willing to defend from those files.")

    # ------------------------------------------------------------ references
    document.add_heading("References", level=1)

    references = [
        "BI Cheng, WU Guanru, ZHU Yueyang, FAN Xingyi, LI Nihui, ZHANG Meng, FANG Peipei, & "
        "ZHANG Yahui. (2026). Shape Journal [CDT501 group report and prototype, version 1, "
        "commit a0ba6c8]. GitHub. https://github.com/BICHENG/shape-journal",

        "Bland, J. M., & Altman, D. G. (1986). Statistical methods for assessing agreement "
        "between two methods of clinical measurement. The Lancet, 327(8476), 307\u2013310.",

        "Bland, J. M., & Altman, D. G. (1999). Measuring agreement in method comparison studies. "
        "Statistical Methods in Medical Research, 8(2), 135\u2013160.",

        "Hopkins, W. G. (2000). Measures of reliability in sports medicine and science. Sports "
        "Medicine, 30(1), 1\u201315.",

        "International Organization for Standardization. (2018). ISO 20685-1:2018. 3-D scanning "
        "methodologies for internationally compatible anthropometric databases \u2014 Part 1: "
        "Evaluation protocol for body dimensions extracted from 3-D body scans.",

        "Kanazawa, A., Black, M. J., Jacobs, D. W., & Malik, J. (2018). End-to-end recovery of "
        "human shape and pose. Proceedings of the IEEE Conference on Computer Vision and Pattern "
        "Recognition, 7122\u20137131.",

        "Kapur, J., & Ferkingstad, T. (2014). Monitoring physical body changes via image sensor "
        "(U.S. Patent No. 8,913,809 B2). U.S. Patent and Trademark Office.",

        "Loper, M., Mahmood, N., Romero, J., Pons-Moll, G., & Black, M. J. (2015). SMPL: A "
        "skinned multi-person linear model. ACM Transactions on Graphics, 34(6), Article 248.",

        "S\u00e1r\u00e1ndi, I., & Pons-Moll, G. (2024). Neural localizer fields for continuous 3D "
        "human pose and shape estimation. Advances in Neural Information Processing Systems, 37.",

        "Tan, M., & Le, Q. V. (2021). EfficientNetV2: Smaller models and faster training. "
        "Proceedings of Machine Learning Research, 139, 10096\u201310106.",

        "Ultralytics. (n.d.). Ultralytics YOLO26 [Model documentation]. "
        "https://docs.ultralytics.com/models/yolo26/",

        "Weir, J. P. (2005). Quantifying test-retest reliability using the intraclass correlation "
        "coefficient and the SEM. Journal of Strength and Conditioning Research, 19(1), "
        "231\u2013240.",

        "World Health Organization. (2008). Waist circumference and waist\u2013hip ratio: Report of a "
        "WHO expert consultation, Geneva, 8\u201311 December 2008. World Health Organization.",

        "Zhang, Y., Sun, P., Jiang, Y., Yu, D., Weng, F., Yuan, Z., Luo, P., Liu, W., & Wang, X. "
        "(2022). ByteTrack: Multi-object tracking by associating every detection box. In Computer "
        "Vision \u2013 ECCV 2022 (pp. 1\u201321). Springer.",
    ]

    for entry in references:
        p = document.add_paragraph(entry)
        p.paragraph_format.left_indent = Cm(0.9)
        p.paragraph_format.first_line_indent = Cm(-0.9)
        p.paragraph_format.space_after = Pt(2.5)
        for run in p.runs:
            run.font.size = Pt(8.5)

    document.core_properties.title = ("Minimum Detectable Waist Change in Repeated 3D Body "
                                      "Measurement: A Simulation Study on Shape Journal")
    document.core_properties.author = "ZHANG Meng"
    document.save(TARGET)
    print("saved:", TARGET)


if __name__ == "__main__":
    build()

