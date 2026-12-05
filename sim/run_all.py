"""Run E1 (sensitivity), E2 (tape-level migration) and E3 (minimum detectable change).

Everything runs on the group's own measurement engine; the body is a parametric
synthetic torso, so no video, no GPU and no licensed model assets are needed.

usage:
    python sim/run_all.py [--repo <path to shape-journal clone>]
"""

from __future__ import annotations

import argparse
import csv
import sys
from pathlib import Path

import numpy as np

sys.path.insert(0, str(Path(__file__).resolve().parent))

import plotsvg
import runner
import torso

OUT = Path(__file__).resolve().parent.parent / "out"
STEP = 5.0
EPS = 0.13                                    # keeps planes off the mesh rings
SCAN_COARSE = np.linspace(80.0, 470.0, 16)    # the group's 16-step narrowest scan
SCAN_FINE = np.arange(80.0, 470.0 + 1e-9, 5.0)
LEVELS = list(range(0, 9))                    # simulated waist reduction, cm


def cut(heights):
    return [
        {"id": f"y{h:.1f}", "plane_origin": [0.0, float(h) + EPS, 0.0], "plane_normal": [0.0, 1.0, 0.0]}
        for h in heights
    ]


def measure(repo, vertices, faces, heights):
    results = runner.measure(repo, vertices, faces, cut(heights))
    bad = [r for r in results if not r["ok"]]
    if bad:
        raise RuntimeError(f"{len(bad)} sections failed, first: {bad[0]}")
    return results


def e1_sensitivity(repo):
    vertices, faces, _ = torso.build_mesh(step=STEP)
    sites = {
        "hip": (10.0, 110.0, 60.0),
        "waist": (200.0, 300.0, torso.WAIST_Y),
        "chest": (430.0, 510.0, torso.CHEST_Y),
    }
    rows, fig_data = [], {}
    for site, (lo, hi, nominal) in sites.items():
        heights = np.arange(lo, hi + 1e-9, STEP)
        results = measure(repo, vertices, faces, heights)
        c_surface = np.array([r["surface_mm"] for r in results])
        c_hull = np.array([r["hull_mm"] for r in results])
        c_true = np.array([torso.analytic_perimeter(float(h) + EPS) for h in heights])
        dcdh = np.gradient(c_surface, heights)
        near = np.abs(heights - nominal) <= 20.0
        wide = np.abs(heights - nominal) <= 50.0
        at = int(np.argmin(np.abs(heights - nominal)))
        mean_slope = float((c_surface[wide][-1] - c_surface[wide][0]) / (heights[wide][-1] - heights[wide][0]))
        rows.append({
            "site": site,
            "nominal_height_mm": nominal,
            "circumference_mm": round(float(c_surface[at]), 3),
            "circumference_true_mm": round(float(c_true[at]), 3),
            "engine_minus_truth_mm": round(float(c_surface[at] - c_true[at]), 4),
            "hull_minus_surface_mm": round(float(c_hull[at] - c_surface[at]), 4),
            "sensitivity_local_mm_per_cm": round(float(np.max(np.abs(dcdh[near]))) * 10.0, 3),
            "sensitivity_extended_mm_per_cm": round(float(np.max(np.abs(dcdh[wide]))) * 10.0, 3),
            "mean_slope_pm5cm_mm_per_cm": round(abs(mean_slope) * 10.0, 3),
        })
        fig_data[site] = (heights, c_surface, c_true)
    return rows, fig_data


def e2_tape_shift(repo):
    base_vertices, base_faces, _ = torso.build_mesh(step=STEP)
    base_waist = measure(repo, base_vertices, base_faces, [torso.WAIST_Y])[0]["surface_mm"]

    rows = []
    for delta_cm in LEVELS:
        shrink = None if delta_cm == 0 else torso.taper_shrink(float(delta_cm), base_waist)
        vertices, faces, _ = torso.build_mesh(step=STEP, shrink=shrink)
        heights = list(SCAN_FINE) + [torso.WAIST_Y]
        results = measure(repo, vertices, faces, heights)
        fine = results[:-1]
        at_waist = results[-1]

        values = np.array([r["surface_mm"] for r in fine])
        best_fine = int(np.argmin(values))
        coarse_idx = [int(np.argmin(np.abs(SCAN_FINE - h))) for h in SCAN_COARSE]
        best_coarse = coarse_idx[int(np.argmin(values[coarse_idx]))]

        rows.append({
            "delta_cm": delta_cm,
            "engine_waist_mm": round(float(at_waist["surface_mm"]), 3),
            "truth_waist_mm": round(torso.analytic_perimeter(
                torso.WAIST_Y + EPS, 1.0 if shrink is None else float(shrink(torso.WAIST_Y))
            ), 3),
            "adaptive_fine_mm": round(float(values[best_fine]), 3),
            "h_star_fine_mm": round(float(SCAN_FINE[best_fine]), 2),
            "adaptive_coarse_mm": round(float(values[best_coarse]), 3),
            "h_star_coarse_mm": round(float(SCAN_FINE[best_coarse]), 2),
        })

    h_locked = rows[0]["h_star_coarse_mm"]     # what a real first visit would lock
    for row, delta_cm in zip(rows, LEVELS):
        shrink = None if delta_cm == 0 else torso.taper_shrink(float(delta_cm), base_waist)
        vertices, faces, _ = torso.build_mesh(step=STEP, shrink=shrink)
        row["anchored_mm"] = round(float(measure(repo, vertices, faces, [h_locked])[0]["surface_mm"]), 3)
        row["h_locked_mm"] = round(float(h_locked), 2)

    base_truth = rows[0]["truth_waist_mm"]
    for row in rows:
        true_delta = row["truth_waist_mm"] - base_truth
        row["true_delta_mm"] = round(true_delta, 3)
        for key, col in (("adaptive_fine", "adaptive_fine"), ("adaptive_coarse", "adaptive_coarse"),
                         ("anchored", "anchored")):
            delta = row[f"{key}_mm"] - rows[0][f"{key}_mm"]
            row[f"{col}_delta_mm"] = round(delta, 3)
            row[f"{col}_bias_mm"] = round(delta - true_delta, 3)
        row["adaptive_fine_abs_err_mm"] = round(row["adaptive_fine_mm"] - row["truth_waist_mm"], 3)
        row["anchored_abs_err_mm"] = round(row["anchored_mm"] - row["truth_waist_mm"], 3)
        row["h_shift_fine_mm"] = round(row["h_star_fine_mm"] - rows[0]["h_star_fine_mm"], 2)
        row["h_shift_coarse_mm"] = round(row["h_star_coarse_mm"] - rows[0]["h_star_coarse_mm"], 2)
    return rows


def e3_mdc(e1_rows, e2_rows):
    grid_step = float(SCAN_FINE[1] - SCAN_FINE[0])
    worst = {key: max(abs(r[f"adaptive_{key}_bias_mm"]) for r in e2_rows) for key in ("fine", "coarse")}

    rows = []
    for site in ("waist", "chest", "hip"):
        row = next(r for r in e1_rows if r["site"] == site)
        for metric, label in (("sensitivity_local_mm_per_cm", "±2 cm"),
                              ("sensitivity_extended_mm_per_cm", "±5 cm")):
            sens = row[metric] / 10.0                      # mm of tape per mm of level
            sigma = sens * 5.0                             # 5 mm placement SD
            mdc = 1.96 * np.sqrt(2.0) * sigma
            rows.append({
                "case": f"{site}, tape level within {label}",
                "sensitivity_mm_per_cm": round(row[metric], 3),
                "placement_sd_mm": 5.0,
                "sigma_circumference_mm": round(float(sigma), 3),
                "mdc95_mm": round(float(mdc), 3),
                "mdc95_cm": round(float(mdc) / 10.0, 3),
                "supports_weekly_5mm": "yes" if mdc < 5.0 else "no",
                "supports_monthly_20mm": "yes" if mdc < 20.0 else "no",
            })
    waist_sens = next(r for r in e1_rows if r["site"] == "waist")["sensitivity_local_mm_per_cm"] / 10.0
    mdc = 1.96 * np.sqrt(2.0) * waist_sens * grid_step / np.sqrt(12.0)
    rows.append({
        "case": f"adaptive rule, {grid_step:.0f} mm scan grid",
        "sensitivity_mm_per_cm": round(waist_sens * 10.0, 3),
        "placement_sd_mm": round(grid_step / np.sqrt(12.0), 2),
        "sigma_circumference_mm": round(float(waist_sens * grid_step / np.sqrt(12.0)), 3),
        "mdc95_mm": round(float(mdc), 3),
        "mdc95_cm": round(float(mdc) / 10.0, 3),
        "supports_weekly_5mm": "yes" if mdc < 5.0 else "no",
        "supports_monthly_20mm": "yes" if mdc < 20.0 else "no",
    })
    meta = {
        "worst_adaptive_bias_fine_mm": round(worst["fine"], 3),
        "worst_adaptive_bias_coarse_mm": round(worst["coarse"], 3),
        "max_level_shift_fine_mm": max(abs(r["h_shift_fine_mm"]) for r in e2_rows),
        "max_level_shift_coarse_mm": max(abs(r["h_shift_coarse_mm"]) for r in e2_rows),
    }
    return rows, meta


def write_csv(path, rows):
    with open(path, "w", newline="", encoding="utf-8") as handle:
        writer = csv.DictWriter(handle, fieldnames=list(rows[0].keys()))
        writer.writeheader()
        writer.writerows(rows)


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--repo", default=None)
    args = parser.parse_args()

    repo = runner.find_repo(args.repo)
    OUT.mkdir(parents=True, exist_ok=True)
    print(f"engine: {repo}")

    print("E1 sensitivity sweep ...")
    e1_rows, fig_data = e1_sensitivity(repo)
    write_csv(OUT / "e1_sensitivity.csv", e1_rows)

    print("E2 tape-level migration ...")
    e2_rows = e2_tape_shift(repo)
    write_csv(OUT / "e2_tape_shift.csv", e2_rows)

    print("E3 minimum detectable change ...")
    e3_rows, meta = e3_mdc(e1_rows, e2_rows)
    write_csv(OUT / "e3_mdc.csv", e3_rows)

    heights, c_surface, c_true = fig_data["waist"]
    plotsvg.line_plot(
        OUT / "fig1_waist_profile.svg", heights,
        [("engine, surface path", list(c_surface), "#c0392b")],
        "tape level (mm)", "waist circumference (mm)",
        
    )
    nominal = {row["site"]: row["nominal_height_mm"] for row in e1_rows}
    error_series = []
    for site, (h_site, c_eng, c_ref) in fig_data.items():
        offsets = [float(h - nominal[site]) for h in h_site]
        error_series.append((f"{site}: engine - truth",
                             [float(a - b) for a, b in zip(c_eng, c_ref)],
                             {"waist": "#c0392b", "chest": "#2c3e50", "hip": "#16a085"}[site]))
    plotsvg.line_plot(
        OUT / "fig4_accuracy.svg", [float(h - nominal["waist"]) for h in fig_data["waist"][0]],
        error_series,
        "tape level offset from the nominal landmark (mm)", "engine minus analytic truth (mm)",
        
        legend="lower",
    )
    plotsvg.line_plot(
        OUT / "fig2_bias.svg", [r["delta_cm"] for r in e2_rows],
        [("adaptive, fine scan", [r["adaptive_fine_bias_mm"] for r in e2_rows], "#c0392b"),
         ("adaptive, 16-step", [r["adaptive_coarse_bias_mm"] for r in e2_rows], "#e67e22"),
         ("anchored", [r["anchored_bias_mm"] for r in e2_rows], "#27ae60")],
        "simulated waist reduction (cm)", "reported minus true change (mm)",
        
        integer_x=True,
    )
    plotsvg.line_plot(
        OUT / "fig3_height_shift.svg", [r["delta_cm"] for r in e2_rows],
        [("chosen level, fine scan", [r["h_star_fine_mm"] for r in e2_rows], "#8e44ad"),
         ("chosen level, 16-step", [r["h_star_coarse_mm"] for r in e2_rows], "#16a085")],
        "simulated waist reduction (cm)", "tape level chosen by the rule (mm)",
        
        integer_x=True,
    )

    lines = ["# Shape Journal simulation results", "",
             f"engine: `{repo}`", "",
             "## E1 — tape-level sensitivity", "",
             "| site | C (mm) | truth (mm) | engine−truth (mm) | hull−surface (mm) | ±2 cm (mm/cm) | ±5 cm (mm/cm) | mean slope ±5 cm (mm/cm) |",
             "|---|---|---|---|---|---|---|---|"]
    for row in e1_rows:
        lines.append("| {site} | {circumference_mm} | {circumference_true_mm} | {engine_minus_truth_mm} | "
                     "{hull_minus_surface_mm} | {sensitivity_local_mm_per_cm} | {sensitivity_extended_mm_per_cm} | "
                     "{mean_slope_pm5cm_mm_per_cm} |".format(**row))
    lines += ["", "## E2 — tape-level migration under simulated waist reduction", "",
              f"anchored plane locked at the first-visit coarse level: {e2_rows[0]['h_locked_mm']} mm", "",
              "| Δ (cm) | truth (mm) | adaptive fine (mm) | adaptive 16-step (mm) | anchored (mm) | true Δ (mm) | bias fine (mm) | bias 16-step (mm) | bias anchored (mm) | anchored abs err (mm) | level fine (mm) | level 16-step (mm) |",
              "|---|---|---|---|---|---|---|---|---|---|---|---|"]
    for row in e2_rows:
        lines.append("| {delta_cm} | {truth_waist_mm} | {adaptive_fine_mm} | {adaptive_coarse_mm} | {anchored_mm} | "
                     "{true_delta_mm} | {adaptive_fine_bias_mm} | {adaptive_coarse_bias_mm} | {anchored_bias_mm} | "
                     "{anchored_abs_err_mm} | {h_star_fine_mm} | {h_star_coarse_mm} |".format(**row))
    lines += ["", "## E3 — minimum detectable change (95%, placement SD 5 mm)", "",
              "| case | sensitivity (mm/cm) | σ_C (mm) | MDC95 (mm) | MDC95 (cm) | weekly 5 mm | monthly 20 mm |",
              "|---|---|---|---|---|---|---|"]
    for row in e3_rows:
        lines.append("| {case} | {sensitivity_mm_per_cm} | {sigma_circumference_mm} | {mdc95_mm} | {mdc95_cm} | "
                     "{supports_weekly_5mm} | {supports_monthly_20mm} |".format(**row))
    lines += ["", "meta: " + ", ".join(f"{k} = {v}" for k, v in meta.items()),
              "", "Figures: `fig1_waist_profile.svg`, `fig2_bias.svg`, `fig3_height_shift.svg`, `fig4_accuracy.svg`", ""]
    (OUT / "results.md").write_text("\n".join(lines), encoding="utf-8")

    print("done ->", OUT)
    print((OUT / "results.md").read_text(encoding="utf-8"))


if __name__ == "__main__":
    main()

