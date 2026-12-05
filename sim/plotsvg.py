"""Minimal dependency-free SVG line plot (no matplotlib on this machine)."""

from __future__ import annotations

import math
from pathlib import Path

W, H = 700, 420
L, R, T, B = 78, 28, 46, 58


def _nice_ticks(lo: float, hi: float, target: int = 5):
    if hi <= lo:
        hi = lo + 1.0
    span = hi - lo
    raw = span / max(target - 1, 1)
    mag = 10 ** math.floor(math.log10(raw))
    step = mag * 10
    for multiplier in (1, 2, 2.5, 5, 10):
        candidate = mag * multiplier
        if span / candidate <= target:
            step = candidate
            break
    start = math.ceil(lo / step) * step
    ticks = []
    value = start
    while value <= hi + step * 1e-6:
        ticks.append(round(value, 10))
        value += step
    return ticks


def line_plot(path: str | Path, x, series, xlabel: str, ylabel: str, title: str = "",
              integer_x: bool = False, legend: str = "upper") -> Path:
    xs = [float(v) for v in x]
    all_y = [float(v) for _, ys, _ in series for v in ys]
    x0, x1 = min(xs), max(xs)
    y_lo, y_hi = min(all_y), max(all_y)
    pad = (y_hi - y_lo) * 0.10 or 1.0
    y_ticks = _nice_ticks(y_lo - pad, y_hi + pad, 5)
    y0, y1 = y_lo - pad, y_hi + pad
    x_ticks = list(range(int(x0), int(x1) + 1)) if integer_x else _nice_ticks(x0, x1, 6)
    top = T if title else 24

    def px(v):
        return L + (float(v) - x0) / (x1 - x0) * (W - L - R)

    def py(v):
        return H - B - (float(v) - y0) / (y1 - y0) * (H - top - B)

    fmt = (lambda v: f"{v:.0f}") if integer_x else (lambda v: f"{v:.2f}" if abs(v) < 10 else f"{v:.0f}")

    parts = [
        f'<svg xmlns="http://www.w3.org/2000/svg" width="{W}" height="{H}" viewBox="0 0 {W} {H}">',
        f'<rect width="{W}" height="{H}" fill="white"/>',
    ]
    if title:
        parts.append(f'<text x="{W/2}" y="26" font-family="Segoe UI, Arial" font-size="15" text-anchor="middle" fill="#1a1a1a">{title}</text>')
    for tick in y_ticks:
        y = py(tick)
        parts.append(f'<line x1="{L}" y1="{y:.1f}" x2="{W-R}" y2="{y:.1f}" stroke="#e8e8e8"/>')
        parts.append(f'<text x="{L-8}" y="{y+4:.1f}" font-family="Segoe UI, Arial" font-size="11" text-anchor="end" fill="#555">{fmt(tick)}</text>')
    parts += [
        f'<line x1="{L}" y1="{H-B}" x2="{W-R}" y2="{H-B}" stroke="#333" stroke-width="1"/>',
        f'<line x1="{L}" y1="{top}" x2="{L}" y2="{H-B}" stroke="#333" stroke-width="1"/>',
    ]
    for tick in x_ticks:
        xp = px(tick)
        parts.append(f'<line x1="{xp:.1f}" y1="{H-B}" x2="{xp:.1f}" y2="{H-B+5}" stroke="#333"/>')
        parts.append(f'<text x="{xp:.1f}" y="{H-B+20}" font-family="Segoe UI, Arial" font-size="11" text-anchor="middle" fill="#555">{tick:g}</text>')
    parts.append(f'<text x="{(L+W-R)/2:.0f}" y="{H-14}" font-family="Segoe UI, Arial" font-size="12" text-anchor="middle" fill="#333">{xlabel}</text>')
    parts.append(f'<text x="20" y="{(top+H-B)/2:.0f}" font-family="Segoe UI, Arial" font-size="12" text-anchor="middle" fill="#333" transform="rotate(-90 20 {(top+H-B)/2:.0f})">{ylabel}</text>')

    for label, ys, color in series:
        pts = " ".join(f"{px(xv):.1f},{py(yv):.1f}" for xv, yv in zip(xs, ys))
        parts.append(f'<polyline points="{pts}" fill="none" stroke="{color}" stroke-width="2"/>')
        for xv, yv in zip(xs, ys):
            parts.append(f'<circle cx="{px(xv):.1f}" cy="{py(yv):.1f}" r="2.8" fill="{color}"/>')

    box_w = 190
    box_x = L + 14
    box_y = top + 12 if legend == "upper" else H - B - 18 * len(series) - 16
    parts.append(f'<rect x="{box_x}" y="{box_y}" width="{box_w}" height="{18*len(series)+10}" fill="white" fill-opacity="0.92" stroke="#ddd"/>')
    for index, (label, _, color) in enumerate(series):
        y = box_y + 18 + index * 18
        parts.append(f'<line x1="{box_x+8}" y1="{y}" x2="{box_x+28}" y2="{y}" stroke="{color}" stroke-width="2"/>')
        parts.append(f'<text x="{box_x+34}" y="{y+4}" font-family="Segoe UI, Arial" font-size="11" fill="#333">{label}</text>')

    parts.append("</svg>")
    out = Path(path)
    out.write_text("\n".join(parts), encoding="utf-8")
    return out
