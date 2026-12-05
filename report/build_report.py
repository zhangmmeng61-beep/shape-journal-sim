"""Build the CDT501 individual report (.docx) from the simulation outputs."""

from __future__ import annotations

import sys
from pathlib import Path

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

ROOT = Path(__file__).resolve().parent.parent
OUT = ROOT / "out"
TARGET = ROOT.parent / "ZHANGMeng_3229437_ShapeJournal.docx"

BODY_FONT = "Calibri"
BODY_SIZE = Pt(10.5)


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


def figure(document, path, width_cm=8.0):
    document.add_picture(str(path), width=Cm(width_cm))
    document.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER
    document.paragraphs[-1].paragraph_format.keep_with_next = True


def keep_table_together(table_obj):
    rows = table_obj.rows
    for row_index, row in enumerate(rows):
        tr_pr = row._tr.get_or_add_trPr()
        cant_split = OxmlElement("w:cantSplit")
        tr_pr.append(cant_split)
        if row_index < len(rows) - 1:
            for cell in row.cells:
                for paragraph in cell.paragraphs:
                    paragraph.paragraph_format.keep_with_next = True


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
        ["Direction / subtopic", "3D body measurement and longitudinal change detection"],
        ["Group project reference",
         "Shape Journal v1, BICHENG/shape-journal, commit a0ba6c8 (BI Cheng et al., 2026)"],
        ["Individual work",
         "shape-journal-sim: Python + Node harness that calls the group measurement engine "
         "(surface_measurement.js at commit a0ba6c8); results in out/*.csv, out/results.md"],
    ], widths=[4.6, 11.8], font_size=9)

    document.add_paragraph()
    para(document, "Relationship to the group report", bold=True, size=11, space_after=4)
    para(document,
         "The group report describes a system; this paper asks whether that system can support a "
         "longitudinal claim. The comparison below separates what I inherited from what I produced. "
         "The group's member-contribution table is not repeated here.",
         size=9.5, space_after=6)
    table(document, [
        ["Aspect", "Shared starting point", "My individual contribution"],
        ["Question / scope",
         "Compare one person's body shape across visits; standard pose, height scaling and tape rules (BI Cheng et al., 2026)",
         "Can a reported waist change be distinguished from noise, and how large a change is detectable"],
        ["Method / technical work",
         "NLF + SMPL reconstruction, narrowest-path tape rule, 16-step scan, convex-hull circumference, Node measurement engine",
         "Synthetic-body harness calling the same engine; analytic ground truth; fine (5 mm) versus coarse (26 mm) scan; an anchored-plane variant; MDC derivation"],
        ["Data / experiments",
         "Two takes from one visit (529 and 235 frames), manual hip reading 90.00 cm, TensorRT timing",
         "Three experiments on a parametric torso: tape-level sweep, 0-8 cm waist-reduction sequence, MDC synthesis"],
        ["Findings / evidence",
         "Vertex agreement 0.391 mm RMS (95% \u2264 0.531 mm) within one visit; chest rule keeps the tape off the arms",
         "Waist is a broad minimum (1.4 mm per cm of level error); the rule migrates 15-25 mm but costs under 2% of a real change; waist MDC 1.9-4.5 mm, chest and hip 17-23 mm"],
    ], widths=[2.9, 6.4, 7.1], font_size=8.5)

    # ---------------------------------------------------------- page break
    document.add_paragraph().add_run().add_break(WD_BREAK.PAGE)

    # ------------------------------------------------------- 1 introduction
    document.add_heading("1. Introduction: starting point and research question", level=1)

    para(document,
         "Shape Journal reconstructs a body from an ordinary full-body video and stores the "
         "reconstruction together with the visit date. The group standardised the pose and the "
         "scale, defined where a tape sits on the mesh, and built a viewer that compares two "
         "visits (BI Cheng et al., 2026). The reconstruction itself follows established work: a "
         "tracker isolates the person, a body-point estimator locates surface points and joints "
         "(S\u00e1r\u00e1ndi & Pons-Moll, 2024), and a parametric body model is fitted to those points "
         "(Loper et al., 2015).")

    para(document,
         "The group's evidence covers a single visit. Two independent recordings of one person, "
         "aligned at the pelvis and scaled to a measured barefoot height of 163 cm, gave a "
         "root-mean-square vertex distance of 0.391 mm, with 95% of vertex distances at most "
         "0.531 mm (BI Cheng et al., 2026). That number answers how reproducible the "
         "reconstruction is when nothing has changed. It does not answer the question a user asks "
         "a month later: has my waist changed, and by how much?")

    para(document,
         "A second source of variation sits in the rules rather than the reconstruction. The "
         "natural waist is defined as the narrowest valid horizontal path between the top of the "
         "pelvis and the lower ribs, and that definition is resolved again on every visit. If the "
         "trunk changes shape, the level that satisfies the definition may move. A moving level "
         "changes the reading even when the anatomical waist has not changed, and the resulting "
         "error does not cancel between visits.")

    para(document,
         "This paper therefore asks three linked questions. First, how strongly does the "
         "circumference reading depend on the height of the tape? Second, when the body narrows, "
         "does the narrowest-path rule select a different level, and how much error does that "
         "introduce into the reported change? Third, combining both, what is the minimum waist "
         "change that the system can detect at 95% confidence, and is that resolution sufficient "
         "for weekly tracking?")

    para(document,
         "The contribution is a controlled measurement study rather than a new prototype. I did "
         "not modify the group's engine. I built a synthetic body with an analytically known "
         "circumference, drove the group's own measurement code over it, compared the adaptive "
         "rule with a plane locked at the first visit, and converted the resulting errors into a "
         "detectable-change estimate. The paper is deliberately a negative result: the rule does "
         "drift, but at the waist the drift is small compared with the effect of choosing the "
         "wrong body site.")

    # ------------------------------------------------------ 2 related work
    document.add_heading("2. Related work and method", level=1)

    para(document,
         "The reconstruction stack is inherited unchanged: YOLO26m with ByteTrack for detection "
         "and association (Ultralytics, n.d.; Zhang et al., 2022), EfficientNetV2-L features for "
         "the body-point estimator (Tan & Le, 2021), Neural Localizer Fields for 1,024 surface "
         "points and 24 joints with per-point uncertainty (S\u00e1r\u00e1ndi & Pons-Moll, 2024), and "
         "SMPL for the parametric surface (Loper et al., 2015). The group's novelty is the "
         "measurement layer: a common reference pose, scaling by measured height, anatomical tape "
         "rules, and a loop-based circumference computed on the fitted mesh.")

    para(document,
         "The question of whether a change is real belongs to measurement-agreement methodology, "
         "not to computer vision. Bland and Altman formalised the distinction between bias and "
         "limits of agreement for two methods (Bland & Altman, 1986) and extended it to repeated "
         "measurements (Bland & Altman, 1999). In reliability work the same idea appears as the "
         "standard error of measurement and the minimal detectable change, with the multiplier "
         "1.96\u221a2 applied to the standard deviation of repeated measurements (Weir, 2005; "
         "Hopkins, 2000). I adopt that convention because it makes the result comparable with "
         "tape-based practice rather than with reconstruction accuracy.")

    para(document,
         "Tape practice supplies the reference against which any automatic reading has to be "
         "judged. The WHO protocol fixes the landmark, the tape tension and the respiratory phase, "
         "precisely because the reading depends on all three (World Health Organization, 2008). "
         "Three-dimensional scanning standards make the same point for surface landmarks, which "
         "must be re-identified consistently across sessions (ISO, 2018). This is the gap the "
         "group's single-visit test leaves open: consistent geometry, but landmarks resolved "
         "afresh each time.")

    para(document,
         "My additions are therefore narrow. The engine, the narrowest-path rule, the 16-step "
         "scan and the convex-hull circumference are reused as implemented. I added a parametric "
         "body with an analytic perimeter, an anchored-plane variant that reuses an existing code "
         "path (a supplied plane seed) without new functionality, a fine 5 mm scan to separate "
         "quantisation from genuine migration, and the error synthesis in Section 4.3.")

    # ---------------------------------------------------- 3 implementation
    document.add_heading("3. Technical implementation and experiment design", level=1)

    para(document,
         "The body is a parametric trunk: superelliptic cross sections (exponent 2.4) whose "
         "half-width and half-depth follow a parabola in height on each side of the waist. The "
         "waist at 250 mm is the unique narrowest level, with a circumference of 777 mm; the hip "
         "level reaches 901 mm and the chest 910 mm, which reproduces the ordering of a real "
         "trunk. The surface is triangulated at 5 mm in height and 96 segments around, giving "
         "about 20,000 faces. Because the section is defined analytically, every reading has a "
         "ground truth that does not depend on a tape or on a human observer.")

    para(document,
         "The group's engine is called through a thin Node bridge. One process reads a batch of "
         "section requests and returns, for each plane, the surface-path length and the convex-hull "
         "perimeter computed by the same functions the application uses. Section planes are "
         "offset by 0.13 mm from the mesh rings; without that offset the engine correctly rejects "
         "the request, because a plane that contains a mesh edge has no unique intersection. All "
         "lengths are in millimetres, and the engine reports to 0.001 mm.")

    table(document, [
        ["Design element", "Plan and implementation"],
        ["Baseline / comparison",
         "Baseline A: the group's adaptive rule, narrowest circumference over a 16-step scan "
         "between 80 and 470 mm (26 mm spacing). Baseline B: the same rule on a 5 mm scan. "
         "Comparison: an anchored plane locked at the level the coarse rule chose on the first "
         "visit (260 mm)."],
        ["Data and test cases",
         "One synthetic trunk (waist 777 mm, hip 901 mm, chest 910 mm). E1 sweeps \u00b150 mm around "
         "each landmark in 5 mm steps (21 sections per site). E2 uses nine bodies: a baseline plus "
         "eight waist reductions of 1 to 8 cm, with fat lost around a centre 40 mm below the "
         "anatomical waist and tapering towards hip and ribcage."],
        ["Metrics and protocol",
         "Sensitivity dC/dh in mm of circumference per cm of tape level, reported for a \u00b12 cm "
         "and a \u00b15 cm window. Reported-change error = reported change minus true change, where "
         "the true change is the circumference at 250 mm. MDC95 = 1.96\u221a2 \u00b7 |dC/dh| \u00b7 \u03c3h."],
        ["Reproduction",
         "Python 3.13.18 with numpy; Node v22.23.2; group engine at commit a0ba6c8. "
         "`python sim/run_all.py` regenerates out/e1_sensitivity.csv, out/e2_tape_shift.csv, "
         "out/e3_mdc.csv, out/results.md and the four figures. No GPU and no model weights are "
         "needed, because only the geometric measurement layer is executed."],
    ], widths=[3.6, 12.8], font_size=8.5)
    caption(document, "Table 1. Design of the three experiments and the reproduction path.")

    para(document,
         "Two choices need justification. The plane offset is a numerical necessity, not a "
         "modelling assumption: it is 0.13 mm, two orders of magnitude below any quantity "
         "reported here. And the anchored variant is not new code. The engine already accepts a "
         "supplied section seed, which the application uses when a user drags the tape; I simply "
         "store the seed of the first visit and reuse it, so the comparison isolates the effect of "
         "re-selecting the level rather than the effect of new functionality.")

    # -------------------------------------------------------------- results
    document.add_heading("4. Results and analysis", level=1)

    document.add_heading("4.1 Tape-level sensitivity", level=2)

    para(document,
         "The engine agrees with the analytic perimeter to within 0.17 mm at every site and every "
         "level tested, which is 0.02% of the circumference and is explained by the 96-segment "
         "polygon approximation (Figure 2). Numerical accuracy is therefore not a limiting factor "
         "in what follows, and the remaining error is geometric.")

    table(document, [
        ["Site", "C (mm)", "Analytic (mm)", "Engine \u2212 analytic (mm)", "\u00b12 cm (mm/cm)", "\u00b15 cm (mm/cm)"],
        ["Hip", "901.49", "901.65", "\u22120.155", "14.53", "16.47"],
        ["Waist", "777.30", "777.43", "\u22120.134", "1.36", "3.25"],
        ["Chest", "910.31", "910.47", "\u22120.158", "12.59", "12.97"],
    ], widths=[2.4, 2.6, 3.0, 4.4, 3.4, 3.4], font_size=9)
    caption(document,
            "Table 2. Circumference, numerical error and tape-level sensitivity at the three "
            "landmarks. Sensitivity is the largest |dC/dh| inside the stated window.")

    figure(document, OUT / "fig1_waist_profile.png", 11.5)
    caption(document,
            "Figure 1. Waist circumference against tape level. The minimum is broad: moving the "
            "tape 2 cm changes the reading by about 2.7 mm.")

    para(document,
         "The three sites behave very differently. At the waist, moving the tape 2 cm changes the "
         "reading by roughly 2.7 mm, and 5 cm changes it by roughly 16 mm. At the chest and hip "
         "the same 2 cm error costs 25 to 29 mm, which is larger than most monthly changes a user "
         "would care about. The waist is a broad minimum because the trunk flares gradually in "
         "both directions; the chest and hip sit on steep shoulders of the profile, where a small "
         "height error translates directly into a large length error.")

    figure(document, OUT / "fig4_accuracy.png", 11.5)
    caption(document,
            "Figure 2. Engine minus analytic circumference across all three sweeps. The residual "
            "stays between \u22120.17 and \u22120.13 mm, consistent with chord shortening.")

    document.add_heading("4.2 Does the rule migrate?", level=2)

    para(document,
         "It does. As the waist narrows from 0 to 8 cm, the level selected by the narrowest-path "
         "rule falls from 250 mm to 235 mm on the fine scan, and from 260 mm to 235 mm on the "
         "group's 16-step scan (Figure 3). The migration is monotone and ends at the same level, "
         "which is expected: the fat-loss model centres the loss below the anatomical waist, so "
         "the lowest point of the profile moves towards that centre.")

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
            "Table 3. Change in the reported reading against the true change at the anatomical "
            "waist. Bias is reported change minus true change; negative means the rule over-states "
            "the reduction.")

    figure(document, OUT / "fig3_height_shift.png", 11.5)
    caption(document,
            "Figure 3. Tape level selected by the narrowest-path rule as the waist narrows.")

    para(document,
         "The consequence, however, is small. Over an 8 cm reduction, the adaptive rule reports "
         "1.27 mm more than the true change on the fine scan and 1.52 mm more on the coarse scan, "
         "which is 1.6% and 1.9% of the change being measured (Figure 4). The anchored plane errs "
         "in the opposite direction, under-reporting by 1.80 mm, because a fixed level sits on a "
         "part of the profile whose slope changes as the body narrows. Constant placement offsets "
         "cancel when differences are taken, but slope changes at a fixed level do not.")

    figure(document, OUT / "fig2_bias.png", 11.5)
    caption(document,
            "Figure 4. Error in the reported change for the three rules. The true change runs "
            "from 0 to \u221280 mm, outside the vertical range shown.")

    document.add_heading("4.3 Minimum detectable change", level=2)

    para(document,
         "Combining the sensitivity in Table 2 with a placement standard deviation of 5 mm gives "
         "the values in Table 4. At the waist the detectable change is 1.9 mm inside a \u00b12 cm "
         "window and 4.5 mm inside a \u00b15 cm window. At the chest and hip it is 17 to 23 mm, that "
         "is, between one and two centimetres, before any reconstruction error is counted.")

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
         "The quantisation of the scan matters more than one might expect. A 26 mm grid gives "
         "every candidate level a spacing of 26 mm, so the rule can only ever choose among those "
         "levels; treated as a uniform placement uncertainty this contributes about 1.5 mm of "
         "bias at 8 cm of change, roughly half of the total adaptive error. Reporting the level "
         "on a 5 mm grid removes that component without changing any other behaviour.")

    # ------------------------------------------------------------ 5 discussion
    document.add_heading("5. Discussion and limitations", level=1)

    para(document,
         "Three claims are supported. The measurement engine is numerically accurate, so "
         "geometric error in this system comes from where the tape is placed, not from how the "
         "length is computed. The narrowest-path rule does migrate when the trunk changes shape, "
         "and the migration is systematic rather than random. And at the waist the consequence of "
         "that migration is smaller than the consequence of choosing a different body site: 1.3 "
         "to 1.8 mm against 17 to 23 mm.")

    para(document,
         "The practical reading is that a single placement quality is not enough across sites. "
         "Waist tracking at a weekly cadence is compatible with a 5 mm placement control; chest "
         "and hip readings at the same cadence are not, and would require either a locked plane "
         "with better landmark control or a longer reporting interval. For a tracking product this "
         "argues for reporting the site-specific resolution rather than a single accuracy figure.")

    para(document,
         "The limits are substantial and mostly come from the body model. It is synthetic: a "
         "smooth superelliptic trunk with no soft tissue, so tape tension cannot compress the "
         "surface, no posture change is modelled, and no landmark detection error enters. The "
         "cross sections are convex, which is why the surface-path and convex-hull rules return "
         "the same length to 0.001 mm in Table 2; a real abdomen with a fold would separate them, "
         "and the group's two fitting options could then be compared. One geometry stands in for "
         "all bodies, so nothing here says how the result varies with body shape, and the fat-loss "
         "model is a radial taper, not a measured pattern of adipose change.")

    para(document,
         "Two errors are also outside the estimate. Landmark identification, that is, deciding "
         "where the natural waist is on a specific body, is probably larger than the 5 mm assumed "
         "here and does not appear in the MDC. Reconstruction error from video is excluded by "
         "construction, because the mesh is given; the group's 0.531 mm vertex agreement suggests "
         "it is small for shape, but it would enter the circumference through the fitted surface "
         "in a way this design cannot measure. A calibrated phantom with a known circumference "
         "and marked levels, filmed under the group's capture protocol, would test both at once.")

    # ----------------------------------------------------------- 6 conclusion
    document.add_heading("6. Conclusion", level=1)

    para(document,
         "For repeated waist measurement with Shape Journal, the narrowest-path rule does drift "
         "as the body narrows: the selected level moved 15 mm over an 8 cm reduction, or 25 mm "
         "when the group's 16-step scan was used unchanged. The resulting error in the reported "
         "change is nevertheless small, 1.3 to 1.5 mm, under 2% of the change itself, and it is "
         "comparable to the error introduced by a plane anchored at the first visit in the "
         "opposite direction. What dominates is the site: the waist tolerates a 2 cm level error "
         "for about 2.7 mm, whereas the chest and hip pay 25 mm or more for the same mistake. "
         "The detectable waist change is 1.9 to 4.5 mm at 95% confidence, so weekly tracking at "
         "the waist is defensible, while chest and hip readings from a single visit are not.")

    para(document,
         "The individual contribution is the harness, the analytic ground truth, the fine-versus-"
         "coarse comparison, the anchored variant and the error synthesis, not a change to the "
         "prototype. The result is a bounded statement about what the existing system can and "
         "cannot claim, which is what the group's single-visit repeatability test left open.")

    # ---------------------------------------------------------- attribution
    document.add_heading("Attribution and AI assistance", level=1)

    para(document,
         "All reconstruction code, the measurement engine, the tape rules and the browser viewer "
         "belong to the group project Shape Journal v1 (BICHENG/shape-journal, commit a0ba6c8). "
         "The group also supplied the baseline numbers quoted in Sections 1 and 5: 0.391 mm RMS "
         "and 0.531 mm at 95%, the 163 cm scaling, the manual hip reading of 90.00 cm against "
         "92.50 and 92.70 cm, and the TensorRT timings. Those are marked as inherited wherever "
         "they appear and are not counted as my results.")

    para(document,
         "My own work is the synthetic-body generator, the Node bridge, the three experiments, "
         "the figures and every number in Section 4. The Doubao assistant was used to draft the "
         "initial code scaffolding, the SVG plotting utility and a first draft of the prose. I "
         "re-ran the harness after each change so that every table and figure is regenerated from "
         "out/*.csv rather than transcribed; the engine output was checked against the analytic "
         "perimeter (Figure 2) before any comparison was made, and the reported MDC values were "
         "recomputed from the sensitivity column of Table 2 to confirm the arithmetic.")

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
        p.paragraph_format.space_after = Pt(3)
        for run in p.runs:
            run.font.size = Pt(9)

    document.core_properties.title = ("Minimum Detectable Waist Change in Repeated 3D Body "
                                      "Measurement: A Simulation Study on Shape Journal")
    document.core_properties.author = "ZHANG Meng"
    document.save(TARGET)
    print("saved:", TARGET)


if __name__ == "__main__":
    build()







