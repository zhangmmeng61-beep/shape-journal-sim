"""Parametric torso used by the controlled experiments.

All lengths are in millimetres, matching Shape Journal's engine (units: mm).
The body axis is +Y (up), sections are cut by planes with normal (0, 1, 0).

Cross sections are superellipses: n = 2 is an ellipse, n > 2 is boxier, which is
closer to a real torso.  The profile is a parabola in height on each side of the
waist, so the waist is the unique narrowest level, as the group's
"narrowest valid path" rule expects.
"""

from __future__ import annotations

import numpy as np

WAIST_Y = 250.0          # mm, anatomical waist level
CHEST_Y = 480.0          # mm, chest landmark level
H_TOP = 520.0            # mm, top of the generated trunk
EXPONENT = 2.4           # superellipse exponent

A_W, B_W = 138.0, 100.0      # waist half-width / half-depth (mm)
A_HIP, B_HIP = 188.0, 114.0  # hip level (y = 0)
A_CHEST, B_CHEST = 166.0, 112.0

N_ANG = 96               # angular samples per ring


def radii(y: float, shrink: float = 1.0) -> tuple[float, float]:
    """Half-width and half-depth of the base profile at height y."""
    dy = y - WAIST_Y
    if dy >= 0.0:
        ka = (A_CHEST - A_W) / (CHEST_Y - WAIST_Y) ** 2
        kb = (B_CHEST - B_W) / (CHEST_Y - WAIST_Y) ** 2
    else:
        ka = (A_HIP - A_W) / WAIST_Y ** 2
        kb = (B_HIP - B_W) / WAIST_Y ** 2
    return (A_W + ka * dy * dy) * shrink, (B_W + kb * dy * dy) * shrink


def curve(y: float, shrink: float = 1.0, n_ang: int = 4096):
    """Dense superellipse samples of the cross section at height y."""
    a, b = radii(y, shrink)
    t = np.linspace(0.0, 2.0 * np.pi, n_ang, endpoint=True)
    c, s = np.cos(t), np.sin(t)
    x = a * np.sign(c) * np.abs(c) ** (2.0 / EXPONENT)
    z = b * np.sign(s) * np.abs(s) ** (2.0 / EXPONENT)
    return x, z


def analytic_perimeter(y: float, shrink: float = 1.0, n_ang: int = 20000) -> float:
    """Arc length of the smooth superellipse at height y (ground truth)."""
    x, z = curve(y, shrink, n_ang)
    return float(np.sum(np.hypot(np.diff(x), np.diff(z))))


def build_mesh(step: float = 5.0, shrink=None):
    """Triangulated trunk mesh; shrink may be a callable f(y) -> scale."""
    ys = np.arange(0.0, H_TOP + 1e-9, step)
    t = 2.0 * np.pi * np.arange(N_ANG) / N_ANG
    c, s = np.cos(t), np.sin(t)
    unit_x = np.sign(c) * np.abs(c) ** (2.0 / EXPONENT)
    unit_z = np.sign(s) * np.abs(s) ** (2.0 / EXPONENT)

    vertices = []
    for y in ys:
        scale = 1.0 if shrink is None else float(shrink(float(y)))
        a, b = radii(float(y), scale)
        for ux, uz in zip(unit_x, unit_z):
            vertices.append([float(a * ux), float(y), float(b * uz)])

    n_h = len(ys)
    faces = []
    for i in range(n_h - 1):
        for k in range(N_ANG):
            k2 = (k + 1) % N_ANG
            a = i * N_ANG + k
            b = i * N_ANG + k2
            c2 = (i + 1) * N_ANG + k2
            d = (i + 1) * N_ANG + k
            faces.append([a, b, c2])
            faces.append([a, c2, d])

    # flat caps so the mesh stays watertight (measurement planes never reach them)
    bottom_center = len(vertices)
    vertices.append([0.0, float(ys[0]), 0.0])
    top_center = len(vertices)
    vertices.append([0.0, float(ys[-1]), 0.0])
    for k in range(N_ANG):
        k2 = (k + 1) % N_ANG
        faces.append([bottom_center, k2, k])
        top = (n_h - 1) * N_ANG
        faces.append([top_center, top + k, top + k2])

    return vertices, faces, ys


def taper_shrink(delta_cm: float, base_waist_mm: float, center: float = WAIST_Y - 40.0,
                 sigma_below: float = 120.0, sigma_above: float = 200.0):
    """Regional fat-loss model: abdominal fat is lost around a centre slightly
    below the anatomical waist, tapering off towards the hips and the ribcage.

    Because the centre sits below the waist, the narrowest level itself drifts as
    the loss proceeds -- which is exactly the effect we want to measure.

    Returns a callable f(y) -> radial scale.  The scale at the anatomical waist is
    chosen so the waist circumference drops by delta_cm.
    """
    target = (base_waist_mm - delta_cm * 10.0) / base_waist_mm

    def weight(y: float) -> float:
        dy = y - center
        sigma = sigma_below if dy < 0 else sigma_above
        return float(np.exp(-(dy / sigma) ** 2))

    w_waist = weight(WAIST_Y)

    def shrink(y: float) -> float:
        return 1.0 - (1.0 - target) * weight(y) / w_waist

    return shrink
