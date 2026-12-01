#!/usr/bin/env python3
"""Build the Sightline AI investor pitch deck.

Follows the 7-min + 3-min Q&A framework: Challenge, Solution, Competition & UVP,
Demo, Roadmap (plus a Q&A backup slide). Visual-first slides; the full spoken
script lives in each slide's speaker notes.

Step 1 renders 300-DPI schematic diagrams into ./assets with matplotlib.
Step 2 assembles a 16:9 (13.333" x 7.5") deck with python-pptx. Photoreal concept
renders in ./assets/photos (made by generate_images.py) are used when present.

Usage:  python3 build_deck.py
Output: ./assets/*.png and ./Sightline_AI_Pitch.pptx
"""

from pathlib import Path

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt  # noqa: E402
import numpy as np  # noqa: E402
from matplotlib.patches import (  # noqa: E402
    Circle,
    FancyArrowPatch,
    FancyBboxPatch,
    Polygon,
    Rectangle,
    Wedge,
    Arc,
)
from PIL import Image, ImageDraw  # noqa: E402
from pptx import Presentation  # noqa: E402
from pptx.dml.color import RGBColor  # noqa: E402
from pptx.enum.shapes import MSO_SHAPE  # noqa: E402
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN  # noqa: E402
from pptx.util import Inches, Pt  # noqa: E402

ROOT = Path(__file__).resolve().parent
ASSETS = ROOT / "assets"
OUTPUT = ROOT / "Sightline_AI_Pitch.pptx"
PHOTOS = ASSETS / "photos"          # raw AI renders from generate_images.py (optional)
PROCESSED = ASSETS / "processed"    # cropped / faded versions placed on slides

# ---------------------------------------------------------------- palette --
BG = "#0F172A"        # deep slate background
CARD = "#1E293B"      # elevated card fill
BORDER = "#334155"    # subtle card border
WHITE = "#F8FAFC"     # primary text
GRAY = "#94A3B8"      # secondary text
AMBER = "#F59E0B"     # safety accent
RED = "#EF4444"       # alert accent
CYAN = "#38BDF8"      # tech accent
ROAD = "#1B2537"      # map asphalt (between BG and CARD)
BLOCK = "#273449"     # map building blocks

FONT = "Calibri"
DPI = 300

plt.rcParams.update({
    "font.family": "DejaVu Sans",
    "text.color": WHITE,
    "axes.facecolor": BG,
    "figure.facecolor": BG,
    "savefig.facecolor": BG,
})


# ===================================================== diagram helpers =====
def new_canvas(w, h, xlim, ylim):
    fig, ax = plt.subplots(figsize=(w, h))
    fig.subplots_adjust(0, 0, 1, 1)
    ax.set_xlim(*xlim)
    ax.set_ylim(*ylim)
    ax.set_aspect("equal")
    ax.axis("off")
    return fig, ax


def save(fig, name):
    path = ASSETS / name
    fig.savefig(path, dpi=DPI, transparent=True)
    plt.close(fig)
    print(f"  wrote {path.relative_to(ROOT)}")


def callout(ax, text, xy, xytext, color=WHITE, sub=None, ha="left", size=11, lp=None):
    """Label with a thin leader line (target dot -> lp, default the label anchor)."""
    ax.annotate(
        "", xy=xy, xytext=lp or xytext,
        arrowprops=dict(arrowstyle="-", color=GRAY, lw=1.0,
                        shrinkA=0, shrinkB=0),
        zorder=20,
    )
    ax.add_patch(Circle(xy, 0.07, color=color, zorder=21))
    va = "bottom" if sub else "center"
    ax.text(xytext[0], xytext[1] + (0.06 if sub else 0), text, color=color,
            fontsize=size, fontweight="bold", ha=ha, va=va, zorder=22)
    if sub:
        ax.text(xytext[0], xytext[1] - 0.06, sub, color=GRAY,
                fontsize=size - 2, ha=ha, va="top", zorder=22,
                linespacing=1.3)


def chevron(ax, cx, cy, size, color, direction="right", glow=True, lw=6):
    """Draw a single bold chevron ('>' or '<') with an optional soft glow."""
    s = size
    if direction == "right":
        pts = [(cx - s * 0.5, cy + s), (cx + s * 0.5, cy), (cx - s * 0.5, cy - s)]
    else:
        pts = [(cx + s * 0.5, cy + s), (cx - s * 0.5, cy), (cx + s * 0.5, cy - s)]
    xs, ys = zip(*pts)
    if glow:
        for k, a in ((5.0, 0.06), (3.4, 0.10), (2.2, 0.16)):
            ax.plot(xs, ys, color=color, lw=lw * k, alpha=a,
                    solid_capstyle="round", solid_joinstyle="round", zorder=15)
    ax.plot(xs, ys, color=color, lw=lw, solid_capstyle="round",
            solid_joinstyle="round", zorder=16)


def glow_dot(ax, x, y, r, color, z=10):
    for k, a in ((4.0, 0.06), (2.8, 0.10), (1.8, 0.18)):
        ax.add_patch(Circle((x, y), r * k, color=color, alpha=a, lw=0, zorder=z))
    ax.add_patch(Circle((x, y), r, color=color, lw=0, zorder=z + 1))


def vehicle(ax, cx, cy, length, width, color, heading="right", label=None,
            label_color=BG, z=8, fontsize=8):
    """Top-down vehicle body as a rounded rectangle (heading right or up)."""
    if heading in ("right", "left"):
        w, h = length, width
    else:
        w, h = width, length
    ax.add_patch(FancyBboxPatch((cx - w / 2, cy - h / 2), w, h,
                                boxstyle="round,pad=0,rounding_size=0.12",
                                fc=color, ec="none", zorder=z))
    # windscreen hint
    if heading == "right":
        ax.add_patch(Rectangle((cx + w * 0.18, cy - h * 0.36), w * 0.12, h * 0.72,
                               fc=BG, alpha=0.55, zorder=z + 1, lw=0))
    elif heading == "up":
        ax.add_patch(Rectangle((cx - w * 0.36, cy + h * 0.18), w * 0.72, h * 0.12,
                               fc=BG, alpha=0.55, zorder=z + 1, lw=0))
    if label:
        rot = 0 if heading in ("right", "left") else 90
        ax.text(cx - (w * 0.08 if heading == "right" else 0),
                cy - (h * 0.08 if heading == "up" else 0), label,
                color=label_color, fontsize=fontsize, fontweight="bold",
                ha="center", va="center", rotation=rot, zorder=z + 2)


def scooter(ax, cx, cy, heading_deg=0, scale=1.0, z=12, color=AMBER):
    """Top-down scooter + rider glyph."""
    t = np.radians(heading_deg)
    R = np.array([[np.cos(t), -np.sin(t)], [np.sin(t), np.cos(t)]])
    body = np.array([[-0.55, -0.12], [0.55, -0.12], [0.55, 0.12], [-0.55, 0.12]]) * scale
    body = body @ R.T + [cx, cy]
    ax.add_patch(Polygon(body, closed=True, fc=color, ec="none", zorder=z))
    bar = np.array([[0.35, -0.32], [0.35, 0.32]]) * scale @ R.T + [cx, cy]
    ax.plot(bar[:, 0], bar[:, 1], color=color, lw=3, solid_capstyle="round", zorder=z)
    ax.add_patch(Circle((cx, cy), 0.2 * scale, fc=WHITE, ec=color, lw=2, zorder=z + 1))


# =========================================================== diagram 1 =====
def draw_helmet_pod():
    fig, ax = new_canvas(10, 5.4, (-7.6, 9.4), (-4.4, 4.75))

    lens = (-0.62, 0.52)
    radar = (-1.98, 0.32)

    # (b) sensor cones sit behind the helmet (pod is on the side shell)
    ax.add_patch(Wedge(lens, 8.6, -24, 24, fc=CYAN, alpha=0.10, ec="none", zorder=1))
    for ang in (-24, 24):
        e = (lens[0] + 8.6 * np.cos(np.radians(ang)), lens[1] + 8.6 * np.sin(np.radians(ang)))
        ax.plot([lens[0], e[0]], [lens[1], e[1]], color=CYAN, lw=1.2, ls=(0, (4, 3)),
                alpha=0.8, zorder=2)
    ax.add_patch(Wedge(radar, 5.5, 152, 208, fc=RED, alpha=0.12, ec="none", zorder=1))
    for r in (1.6, 2.6, 3.6, 4.6):
        ax.add_patch(Arc(radar, 2 * r, 2 * r, theta1=158, theta2=202, color=RED,
                         lw=1.6, alpha=0.75, zorder=2))

    # helmet shell (full-face, side profile, facing right)
    c, a, b = (0.0, 0.3), 2.9, 2.7
    th = np.radians(np.linspace(18, 236, 140))
    shell = [(c[0] + a * np.cos(t), c[1] + b * np.sin(t)) for t in th]
    shell += [(-1.25, -2.48), (1.35, -2.6), (2.62, -1.98), (3.0, -0.95), (3.02, -0.55)]
    ax.add_patch(Polygon(shell, closed=True, fc="#26344A", ec="#5B6B82", lw=2.2, zorder=5))
    # top highlight + vents
    hl = np.radians(np.linspace(60, 150, 50))
    ax.plot(c[0] + (a - 0.35) * np.cos(hl), c[1] + (b - 0.35) * np.sin(hl),
            color="#3D4C63", lw=5, solid_capstyle="round", zorder=6)
    ax.plot([-1.0, 1.2], [-2.05, -2.15], color="#3D4C63", lw=3, zorder=6)
    # eye port
    port = [(2.86, 1.05), (2.08, 0.92), (1.98, -0.42), (3.02, -0.55)]
    ax.add_patch(Polygon(port, closed=True, fc="#0B1222", ec="#5B6B82", lw=1.2, zorder=6))
    # rider eye
    ax.add_patch(Circle((2.25, 0.18), 0.09, color=WHITE, zorder=9))
    ax.add_patch(Circle((2.28, 0.18), 0.045, color=BG, zorder=10))

    # outer visor (untouched) — translucent cyan shield in front of the port
    vt = np.linspace(0, 1, 50)
    vx = 3.0 + 0.32 * np.sin(np.pi * vt)
    vy = 1.15 - 1.85 * vt
    ax.plot(vx, vy, color=CYAN, lw=4, alpha=0.45, solid_capstyle="round", zorder=11)

    # (c) brow combiner inside upper brow rim
    comb = Polygon([(2.42, 0.86), (2.62, 0.88), (2.58, 0.52), (2.38, 0.52)],
                   closed=True, fc="#BFE9FF", alpha=0.55, ec=AMBER, lw=1.6, zorder=12)
    ax.add_patch(comb)
    # optical path: combiner -> eye, and the virtual image out in front
    ax.plot([2.48, 2.3], [0.6, 0.22], color=AMBER, lw=1.4, zorder=12)
    ax.plot([2.3, 6.9], [0.22, 1.55], color=AMBER, lw=1.2, ls=(0, (2, 3)), alpha=0.7, zorder=3)
    # line of sight
    ax.plot([2.3, 9.1], [0.18, 0.18], color=WHITE, lw=1.0, ls=(0, (6, 4)), alpha=0.55, zorder=3)
    ax.text(9.1, -0.05, "rider line of sight", color=GRAY, fontsize=8.5, ha="right", va="top")
    chevron(ax, 7.15, 1.62, 0.36, AMBER, "right", lw=5)

    # (a) pod with breakaway mount
    ax.add_patch(Rectangle((-1.72, -0.28), 0.95, 0.16, fc="#64748B", ec="none", zorder=13))
    ax.plot([-1.82, -0.67], [-0.2, -0.2], color=WHITE, lw=0.8, ls=(0, (2, 2)), zorder=14)
    pod = FancyBboxPatch((-2.05, -0.12), 1.4, 0.92,
                         boxstyle="round,pad=0,rounding_size=0.22",
                         fc=CARD, ec=AMBER, lw=2.2, zorder=14)
    ax.add_patch(pod)
    ax.text(-1.35, 0.33, "55g", color=WHITE, fontsize=11, fontweight="bold",
            ha="center", va="center", zorder=16)
    glow_dot(ax, *lens, 0.08, CYAN, z=16)
    glow_dot(ax, *radar, 0.08, RED, z=16)

    # callouts
    callout(ax, "(a) 55g clip-on pod", (-1.35, -0.12), (-7.3, -2.9), AMBER,
            sub="rear/side mount, breakaway base\n10-second fit on any helmet",
            lp=(-4.05, -2.72))
    callout(ax, "(b) Wide-FOV forward camera", (7.0, -1.0), (9.2, -3.55), CYAN,
            sub="forward cone, IMU-stabilized", ha="right", lp=(7.0, -3.18))
    callout(ax, "(b) 60GHz mmWave rear radar", (-4.6, 1.22), (-7.3, 3.05), RED,
            sub="blind-spot closing speed, rain or dark", lp=(-4.6, 2.6))
    callout(ax, "(c) Brow-mounted optical combiner", (2.52, 0.88), (1.2, 4.2), AMBER,
            sub="transparent, breakaway, inside brow rim", lp=(2.52, 3.75))
    callout(ax, "Single amber chevron", (7.15, 1.98), (9.2, 2.75), AMBER,
            sub="infinity-focused, above line of sight", ha="right", lp=(7.15, 2.32))
    callout(ax, "Outer visor untouched", (3.28, -0.3), (3.2, -2.75), CYAN, size=10,
            lp=(3.3, -2.58))
    save(fig, "helmet_pod.png")


# =========================================================== diagram 3 =====
def draw_ai_pipeline():
    fig, ax = new_canvas(13, 3.35, (0, 13), (0, 3.35))
    stages = [
        ("1", "360° SENSORS", CYAN,
         ["Wide-FOV camera", "60GHz mmWave radar", "9-axis IMU", "Dual acoustic mics"]),
        ("2", "EDGE NPU  ·  STM32N6", AMBER,
         ["IMU stabilization", "Micro-intent prediction", "Gaze filter", "Reflex latency < 25ms"]),
        ("3", "FOCUSED OUTPUT", CYAN,
         ["Spatial audio chimes", "Transparent brow combiner", "BLE phone mesh", "Cloud near-miss log"]),
    ]
    bw, gap, y0, bh = 3.68, 0.88, 0.2, 2.95
    x = 0.12
    for i, (num, title, col, items) in enumerate(stages):
        ax.add_patch(FancyBboxPatch((x, y0), bw, bh, boxstyle="round,pad=0,rounding_size=0.18",
                                    fc=CARD, ec=col, lw=2.2, zorder=2))
        ax.add_patch(Circle((x + 0.45, y0 + bh - 0.42), 0.26, fc=col, ec="none", zorder=3))
        ax.text(x + 0.45, y0 + bh - 0.43, num, color=BG, fontsize=13, fontweight="bold",
                ha="center", va="center", zorder=4)
        ax.text(x + 0.85, y0 + bh - 0.42, title, color=WHITE, fontsize=12.5,
                fontweight="bold", ha="left", va="center", zorder=4)
        ax.plot([x + 0.25, x + bw - 0.25], [y0 + bh - 0.82] * 2, color=BORDER, lw=1, zorder=3)
        for j, it in enumerate(items):
            yy = y0 + bh - 1.22 - j * 0.48
            ax.add_patch(Circle((x + 0.42, yy), 0.065, fc=col, ec="none", zorder=4))
            ax.text(x + 0.62, yy, it, color=WHITE if j < 3 or i != 1 else AMBER,
                    fontsize=11.5, fontweight="bold" if (i == 1 and j == 3) else "normal",
                    ha="left", va="center", zorder=4)
        if i < 2:
            xa = x + bw + 0.1
            ax.add_patch(FancyArrowPatch((xa, y0 + bh / 2), (xa + gap - 0.2, y0 + bh / 2),
                                         arrowstyle="-|>,head_length=10,head_width=7",
                                         color=GRAY, lw=2.6, zorder=3))
        x += bw + gap
    save(fig, "ai_pipeline.png")


# =========================================================== diagram 4 =====
def panel_frame(ax, x, y, w, h, title, col):
    ax.add_patch(FancyBboxPatch((x, y), w, h, boxstyle="round,pad=0,rounding_size=0.2",
                                fc=CARD, ec=BORDER, lw=1.6, zorder=1))
    ax.text(x + 0.3, y + h - 0.33, title, color=col, fontsize=11.5, fontweight="bold",
            ha="left", va="center", zorder=5)


def head(ax, cx, cy, yaw_deg, col):
    """Top-down helmet; yaw 0 = looking up (forward), negative = left."""
    ax.add_patch(Circle((cx, cy), 0.34, fc="#26344A", ec=col, lw=2, zorder=8))
    t = np.radians(90 - yaw_deg)
    ax.add_patch(Wedge((cx, cy), 1.9, np.degrees(t) - 14, np.degrees(t) + 14,
                       fc=WHITE, alpha=0.10, ec="none", zorder=4))
    ax.plot([cx, cx + 1.9 * np.cos(t)], [cy, cy + 1.9 * np.sin(t)], color=WHITE, lw=1,
            ls=(0, (4, 3)), alpha=0.6, zorder=5)
    ax.add_patch(Circle((cx + 0.2 * np.cos(t), cy + 0.2 * np.sin(t)), 0.08, fc=col, zorder=9))


def draw_demo_panels():
    fig, ax = new_canvas(13, 3.6, (0, 13), (0, 3.6))
    pw, ph, gap, y0 = 4.05, 3.45, 0.33, 0.07
    xs = [0.07, 0.07 + pw + gap, 0.07 + 2 * (pw + gap)]

    # ---------- panel 1: gaze-suppressed ----------
    x = xs[0]
    panel_frame(ax, x, y0, pw, ph, "① GAZE-AWARE SUPPRESSION", GRAY)
    ax.add_patch(Rectangle((x + 0.35, y0 + 0.2), 2.4, 2.6, fc=ROAD, ec="none", zorder=2))
    ax.plot([x + 1.55] * 2, [y0 + 0.2, y0 + 2.8], color=WHITE, lw=1, ls=(0, (5, 5)),
            alpha=0.35, zorder=3)
    hx, hy = x + 2.15, y0 + 0.95
    head(ax, hx, hy, -32, AMBER)
    vehicle(ax, x + 0.95, y0 + 1.95, 1.05, 0.55, "#CBD5E1", "up", z=6)
    ax.add_patch(FancyArrowPatch((x + 1.1, y0 + 1.45), (x + 1.7, y0 + 0.75),
                                 connectionstyle="arc3,rad=0.3",
                                 arrowstyle="-|>,head_length=5,head_width=3.5",
                                 color=GRAY, lw=1.6, zorder=7))
    ax.text(x + 2.95, y0 + 2.55, "Head yaw", color=GRAY, fontsize=8.5, ha="left", va="center")
    ax.text(x + 2.95, y0 + 2.22, "-32°", color=WHITE, fontsize=15, fontweight="bold",
            ha="left", va="center")
    ax.text(x + 2.95, y0 + 1.78, "TTC", color=GRAY, fontsize=8.5, ha="left", va="center")
    ax.text(x + 2.95, y0 + 1.45, "2.1s", color=WHITE, fontsize=15, fontweight="bold",
            ha="left", va="center")
    ax.add_patch(FancyBboxPatch((x + 2.9, y0 + 0.22), 1.05, 0.88,
                                boxstyle="round,pad=0,rounding_size=0.12",
                                fc=BG, ec=GRAY, lw=1.4, zorder=6))
    ax.text(x + 3.425, y0 + 0.8, "BROW HUD", color=GRAY, fontsize=7.5, ha="center",
            va="center", zorder=7)
    ax.text(x + 3.425, y0 + 0.5, "OFF", color=WHITE, fontsize=14, fontweight="bold",
            ha="center", va="center", zorder=7)
    ax.text(x + 3.425, y0 + 0.3, "gaze-suppressed", color=GRAY, fontsize=6.5, ha="center",
            va="center", zorder=7)

    # ---------- panel 2: unseen threat warning ----------
    x = xs[1]
    panel_frame(ax, x, y0, pw, ph, "② UNSEEN THREAT WARNING", AMBER)
    ax.add_patch(Rectangle((x + 0.35, y0 + 0.2), 2.4, 2.6, fc=ROAD, ec="none", zorder=2))
    ax.add_patch(Rectangle((x + 0.35, y0 + 1.95), 2.4, 0.6, fc=ROAD, ec="none", zorder=2))
    ax.add_patch(Rectangle((x + 0.35, y0 + 1.9), 0.55, 0.9, fc=BLOCK, ec="none", zorder=3))
    ax.add_patch(Rectangle((x + 2.2, y0 + 1.9), 0.55, 0.9, fc=BLOCK, ec="none", zorder=3))
    ax.plot([x + 1.55] * 2, [y0 + 0.2, y0 + 1.85], color=WHITE, lw=1, ls=(0, (5, 5)),
            alpha=0.35, zorder=3)
    hx, hy = x + 1.2, y0 + 0.85
    head(ax, hx, hy, 0, AMBER)
    vehicle(ax, x + 2.32, y0 + 0.62, 0.95, 0.52, RED, "up", "VAN", label_color=WHITE, z=6,
            fontsize=6)
    ax.add_patch(FancyArrowPatch((x + 2.32, y0 + 1.12), (x + 2.32, y0 + 1.55),
                                 arrowstyle="-|>,head_length=4,head_width=3",
                                 color=RED, lw=1.6, zorder=7))
    vehicle(ax, x + 0.62, y0 + 2.3, 0.62, 0.38, RED, "right", z=6)
    ax.add_patch(FancyArrowPatch((x + 0.98, y0 + 2.3), (x + 1.35, y0 + 2.3),
                                 arrowstyle="-|>,head_length=4,head_width=3",
                                 color=RED, lw=1.6, zorder=7))
    # spatial audio waves toward the right blind spot
    for r in (0.48, 0.62, 0.76):
        ax.add_patch(Arc((hx, hy), 2 * r, 2 * r, theta1=-40, theta2=25, color=CYAN,
                         lw=1.8, alpha=0.9, zorder=8))
    ax.text(x + 2.95, y0 + 2.55, "Head yaw", color=GRAY, fontsize=8.5, ha="left", va="center")
    ax.text(x + 2.95, y0 + 2.22, "0°", color=WHITE, fontsize=15, fontweight="bold",
            ha="left", va="center")
    ax.text(x + 2.95, y0 + 1.78, "TTC", color=GRAY, fontsize=8.5, ha="left", va="center")
    ax.text(x + 2.95, y0 + 1.45, "1.6s", color=AMBER, fontsize=15, fontweight="bold",
            ha="left", va="center")
    ax.add_patch(FancyBboxPatch((x + 2.9, y0 + 0.22), 1.05, 0.88,
                                boxstyle="round,pad=0,rounding_size=0.12",
                                fc=BG, ec=AMBER, lw=1.6, zorder=6))
    ax.text(x + 3.425, y0 + 0.92, "BROW HUD", color=AMBER, fontsize=7.5, ha="center",
            va="center", zorder=7)
    chevron(ax, x + 3.425, y0 + 0.52, 0.17, AMBER, "right", lw=4)

    # ---------- panel 3: city heatmap ----------
    x = xs[2]
    panel_frame(ax, x, y0, pw, ph, "③ FLEET & CITY NEAR-MISS MAP", CYAN)
    mx, my, mw, mh = x + 0.25, y0 + 0.2, pw - 0.5, 2.6
    ax.add_patch(Rectangle((mx, my), mw, mh, fc="#0B1222", ec="none", zorder=2))
    rng = np.random.default_rng(7)
    for gx in np.linspace(mx + 0.25, mx + mw - 0.2, 7):
        ax.plot([gx, gx], [my, my + mh], color=BORDER, lw=1.6 if rng.random() > 0.5 else 0.8,
                zorder=3)
    for gy in np.linspace(my + 0.2, my + mh - 0.15, 5):
        ax.plot([mx, mx + mw], [gy, gy], color=BORDER, lw=1.6 if rng.random() > 0.5 else 0.8,
                zorder=3)
    ax.plot([mx, mx + mw], [my + 0.3, my + mh - 0.4], color="#3B4A63", lw=2.6, zorder=3)
    # heat hotspot as a smooth gaussian image
    gxv, gyv = np.meshgrid(np.linspace(0, 1, 300), np.linspace(0, 1, 200))
    hot = np.exp(-(((gxv - 0.52) / 0.17) ** 2 + ((gyv - 0.52) / 0.22) ** 2))
    hot += 0.45 * np.exp(-(((gxv - 0.2) / 0.08) ** 2 + ((gyv - 0.25) / 0.1) ** 2))
    hot += 0.35 * np.exp(-(((gxv - 0.82) / 0.07) ** 2 + ((gyv - 0.78) / 0.09) ** 2))
    rgba = np.zeros(hot.shape + (4,))
    amber = np.array(matplotlib.colors.to_rgb(AMBER))
    red = np.array(matplotlib.colors.to_rgb(RED))
    mixw = np.clip((hot - 0.4) / 0.6, 0, 1)[..., None]
    rgba[..., :3] = amber * (1 - mixw) + red * mixw
    rgba[..., 3] = np.clip(hot, 0, 1) * 0.75
    ax.imshow(rgba, extent=(mx, mx + mw, my, my + mh), origin="lower", zorder=4,
              interpolation="bilinear")
    px, py = mx + 0.52 * mw, my + 0.52 * mh
    glow_dot(ax, px, py, 0.06, WHITE, z=6)
    ax.plot([px, px], [py, py + 0.45], color=WHITE, lw=1.4, zorder=6)
    ax.add_patch(FancyBboxPatch((px - 0.95, py + 0.45), 1.9, 0.62,
                                boxstyle="round,pad=0,rounding_size=0.1",
                                fc=BG, ec=AMBER, lw=1.4, zorder=7))
    ax.text(px, py + 0.88, "Near-miss logged · anonymized", color=WHITE, fontsize=7.5,
            fontweight="bold", ha="center", va="center", zorder=8)
    ax.text(px, py + 0.63, "Severity 0.82 · Risk Index 91", color=AMBER, fontsize=7.5,
            ha="center", va="center", zorder=8)
    save(fig, "demo_panels.png")


# =========================================================== diagram 5 =====
def draw_positioning_map():
    """Competitive positioning: portability/cost (x) vs. rider intelligence (y)."""
    fig, ax = new_canvas(8, 5.6, (-0.9, 10.4), (-1.05, 6.85))
    # sweet-spot quadrant
    ax.add_patch(FancyBboxPatch((5.2, 3.2), 4.9, 3.35, boxstyle="round,pad=0,rounding_size=0.25",
                                fc=AMBER, alpha=0.07, ec=AMBER, lw=1.2, ls=(0, (4, 4)), zorder=1))
    ax.text(9.95, 6.35, "SWEET SPOT", color=AMBER, fontsize=10, fontweight="bold",
            ha="right", va="top", alpha=0.85)
    # axes
    for xy, xyt in (((0, 0), (10.1, 0)), ((0, 0), (0, 6.6))):
        ax.add_patch(FancyArrowPatch(xy, xyt, arrowstyle="-|>,head_length=8,head_width=5",
                                     color=GRAY, lw=1.6, zorder=2))
    ax.text(10.1, -0.42, "Fits any helmet · low cost  →", color=WHITE, fontsize=12,
            fontweight="bold", ha="right", va="center")
    ax.text(0.05, -0.42, "Wired to bike · $1,000+", color=GRAY, fontsize=10, ha="left",
            va="center")
    ax.text(-0.42, 6.6, "360° sensing + gaze-aware AI  →", color=WHITE, fontsize=12,
            fontweight="bold", ha="right", va="top", rotation=90)
    ax.text(-0.42, 0.05, "Single sensor, no AI", color=GRAY, fontsize=10, ha="left",
            va="bottom", rotation=90)

    rivals = [
        (1.1, 2.0, "OEM Radar", "Bosch / Garmin · factory bikes"),
        (2.0, 3.9, "Full AR Helmets", "Aegis Rider · $1,100+"),
        (3.9, 2.75, "Bike Fleet ARAS", "RiderDome · wired, camera only"),
        (6.6, 0.95, "Add-On HUDs", "EyeLights · mirrors phone maps"),
    ]
    for x, y, name, sub in rivals:
        ax.add_patch(Circle((x, y), 0.2, fc=CARD, ec=GRAY, lw=2, zorder=5))
        ax.text(x + 0.38, y + 0.12, name, color=WHITE, fontsize=12, fontweight="bold",
                ha="left", va="bottom", zorder=6)
        ax.text(x + 0.38, y + 0.06, sub, color=GRAY, fontsize=9.5, ha="left", va="top",
                zorder=6)
    glow_dot(ax, 8.05, 5.2, 0.24, AMBER, z=7)
    ax.text(8.05, 4.62, "SIGHTLINE AI", color=AMBER, fontsize=14, fontweight="bold",
            ha="center", va="top", zorder=8)
    ax.text(8.05, 4.2, "10-sec clip-on · cam + radar · gaze filter", color=WHITE,
            fontsize=9.5, ha="center", va="top", zorder=8)
    save(fig, "positioning_map.png")


# ===================================================== pptx helpers ========
def rgb(hex_str):
    return RGBColor.from_string(hex_str.lstrip("#"))


def set_bg(slide):
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = rgb(BG)


def box(slide, x, y, w, h, fill=CARD, line=BORDER, radius=0.06, line_w=1.0,
        shape=MSO_SHAPE.ROUNDED_RECTANGLE, name=None):
    shp = slide.shapes.add_shape(shape, Inches(x), Inches(y), Inches(w), Inches(h))
    if shape == MSO_SHAPE.ROUNDED_RECTANGLE:
        shp.adjustments[0] = radius
    if fill:
        shp.fill.solid()
        shp.fill.fore_color.rgb = rgb(fill)
    else:
        shp.fill.background()
    if line:
        shp.line.color.rgb = rgb(line)
        shp.line.width = Pt(line_w)
    else:
        shp.line.fill.background()
    shp.shadow.inherit = False
    if name:
        shp.name = name
    return shp


def text(slide, x, y, w, h, paras, size=14, color=WHITE, bold=False, align=PP_ALIGN.LEFT,
         anchor=MSO_ANCHOR.TOP, space_after=0, line_spacing=None, margin=0.0, name=None):
    """paras: str | list of paragraphs; each paragraph is str or list of runs.
    A run is str or (text, {size,color,bold,italic}) tuple."""
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    if name:
        tb.name = name
    tf = tb.text_frame
    tf.word_wrap = True
    tf.auto_size = None
    for side in ("left", "right", "top", "bottom"):
        setattr(tf, f"margin_{side}", Inches(margin))
    tf.vertical_anchor = anchor
    if isinstance(paras, str):
        paras = [paras]
    for i, para in enumerate(paras):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        p.space_after = Pt(space_after)
        if line_spacing:
            p.line_spacing = line_spacing
        runs = [para] if isinstance(para, (str, tuple)) else para
        for r in runs:
            t, o = (r, {}) if isinstance(r, str) else r
            run = p.add_run()
            run.text = t
            f = run.font
            f.name = FONT
            f.size = Pt(o.get("size", size))
            f.bold = o.get("bold", bold)
            f.italic = o.get("italic", False)
            f.color.rgb = rgb(o.get("color", color))
    return tb


def bullets(slide, x, y, w, h, items, size=14, color=WHITE, bullet_color=AMBER,
            space_after=6):
    """Bulleted list using a coloured bullet glyph run + hanging text."""
    tb = text(slide, x, y, w, h, [], size=size, color=color)
    tf = tb.text_frame
    from pptx.oxml.ns import qn
    for i, item in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.space_after = Pt(space_after)
        pPr = p._p.get_or_add_pPr()
        pPr.set("marL", str(int(Inches(0.22))))
        pPr.set("indent", str(int(-Inches(0.22))))
        buClr = pPr.makeelement(qn("a:buClr"), {})
        srgb = buClr.makeelement(qn("a:srgbClr"), {"val": bullet_color.lstrip("#")})
        buClr.append(srgb)
        buFont = pPr.makeelement(qn("a:buFont"), {"typeface": "Arial"})
        buChar = pPr.makeelement(qn("a:buChar"), {"char": "•"})
        pPr.append(buClr)
        pPr.append(buFont)
        pPr.append(buChar)
        runs = item if isinstance(item, list) else [item]
        for r in runs:
            t, o = (r, {}) if isinstance(r, str) else r
            run = p.add_run()
            run.text = t
            run.font.name = FONT
            run.font.size = Pt(o.get("size", size))
            run.font.bold = o.get("bold", False)
            run.font.color.rgb = rgb(o.get("color", color))
    return tb


def pill(slide, x, y, w, h, label, fg=AMBER, fill=None, size=12, bold=True):
    shp = box(slide, x, y, w, h, fill=fill, line=fg, radius=0.5, line_w=1.25)
    tf = shp.text_frame
    tf.margin_left = tf.margin_right = Inches(0.12)
    tf.margin_top = tf.margin_bottom = Inches(0.02)
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.word_wrap = False
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = label
    r.font.name = FONT
    r.font.size = Pt(size)
    r.font.bold = bold
    r.font.color.rgb = rgb(fg)
    return shp


def num_badge(slide, x, y, d, label, fg=BG, fill=AMBER, size=14):
    shp = box(slide, x, y, d, d, fill=fill, line=None, shape=MSO_SHAPE.OVAL)
    tf = shp.text_frame
    for side in ("left", "right", "top", "bottom"):
        setattr(tf, f"margin_{side}", 0)
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = label
    r.font.name = FONT
    r.font.size = Pt(size)
    r.font.bold = True
    r.font.color.rgb = rgb(fg)
    return shp


def photo_fit(name, w_in, h_in, focus=(0.5, 0.5), fade_left=0.0, radius_in=0.0,
              shade_left=0.0, shade_bottom=0.0, darken=0.0, ppi=220):
    """Cover-crop photos/<name>.png to exactly w_in x h_in and return the processed path.

    focus      -- (x, y) fraction of the source kept centred when cropping
    fade_left  -- fraction of the width over which the left edge fades to transparent
    radius_in  -- rounded-corner radius in inches
    shade_left -- 0..1 strength of a left-to-right dark-slate shade (for overlaid text)
    shade_bottom -- 0..1 strength of a bottom-up dark-slate shade
    darken     -- 0..1 uniform dark-slate overlay
    Returns None when the source render does not exist (deck falls back gracefully).
    """
    src = PHOTOS / f"{name}.png"
    if not src.exists():
        return None
    im = Image.open(src).convert("RGB")
    tw, th = int(w_in * ppi), int(h_in * ppi)
    scale = max(tw / im.width, th / im.height)
    im = im.resize((round(im.width * scale), round(im.height * scale)), Image.LANCZOS)
    cx = min(max(focus[0] * im.width - tw / 2, 0), im.width - tw)
    cy = min(max(focus[1] * im.height - th / 2, 0), im.height - th)
    im = im.crop((int(cx), int(cy), int(cx) + tw, int(cy) + th)).convert("RGBA")

    if shade_left or shade_bottom or darken:
        a = np.full((th, tw), darken)
        a = np.maximum(a, np.clip(1 - np.linspace(0, 1, tw) / 0.75, 0, 1)[None, :] * shade_left)
        a = np.maximum(a, np.clip((np.linspace(0, 1, th) - 0.35) / 0.65, 0, 1)[:, None]
                       * shade_bottom)
        bg = Image.new("RGBA", im.size, tuple(int(BG[i:i + 2], 16) for i in (1, 3, 5)) + (0,))
        bg.putalpha(Image.fromarray((a * 255).astype("uint8")))
        im = Image.alpha_composite(im, bg)

    alpha = np.full((th, tw), 255.0)
    if fade_left:
        n = int(tw * fade_left)
        ramp = np.linspace(0, 1, n) ** 1.6            # eased fade
        alpha[:, :n] *= ramp[None, :]
    mask = Image.fromarray(alpha.astype("uint8"))
    if radius_in:
        rmask = Image.new("L", (tw, th), 0)
        ImageDraw.Draw(rmask).rounded_rectangle((0, 0, tw - 1, th - 1),
                                                radius=int(radius_in * ppi), fill=255)
        mask = Image.fromarray(np.minimum(np.array(mask), np.array(rmask)))
    im.putalpha(mask)

    PROCESSED.mkdir(parents=True, exist_ok=True)
    out = PROCESSED / f"{name}_{tw}x{th}.png"
    im.save(out, optimize=True)
    return out


def alt_text(shape, description):
    shape._element.nvPicPr.cNvPr.set("descr", description)


def picture(slide, path, x, y, w=None, h=None):
    kw = {}
    if w:
        kw["width"] = Inches(w)
    if h:
        kw["height"] = Inches(h)
    return slide.shapes.add_picture(str(path), Inches(x), Inches(y), **kw)


NOTES = {
    "title": (
        'Every day, millions of urban riders and delivery couriers share chaotic streets with'
        ' zero active collision protection. Modern cars have radar, cameras, and blind-spot '
        "alerts—riders have nothing. We're Sightline AI, and we've built a 55-gram AI safety "
        'pod that clips onto any existing helmet in ten seconds to predict unseen hazards '
        'before impact.'
    ),
    "challenge": (
        "Let's look at the scale of this problem. Vulnerable road users—motorcyclists, e-bike"
        ' commuters, and urban delivery couriers—account for nearly 30% of global road '
        'fatalities, facing up to 28 times higher fatality risk per kilometer than car '
        'drivers. In dense cities, over 70% of collisions happen in blind spots, at occluded '
        'intersections, or from sudden car door openings, where a rider has less than 1.5 '
        'seconds to react. Meanwhile, the last-mile delivery economy has put millions of '
        'full-time couriers on two wheels—yet over 95% ride with zero active safety '
        'technology. Existing hardware retrofits cost over $600 and require vehicle wiring, '
        'full smart helmets get trapped in years of safety certification, and cities only '
        'learn an intersection is dangerous after someone gets hurt.'
    ),
    "solution": (
        "Our solution is not a new helmet—it's a 55-gram universal pod that clips onto any "
        'helmet a rider already owns, just like an action camera or Bluetooth intercom. By '
        'staying external, we avoid two years of crash-testing delays and sizing inventory. '
        'Inside the pod, we combine a forward wide-angle camera, a rear 60-gigahertz '
        'millimeter-wave radar for blind spots, dual microphones, and a 9-axis IMU. '
        "Crucially, we don't project cluttered screens onto the curved outer visor—which "
        "forces the rider's eyes to refocus and ruins replaceable shields. Instead, a tiny "
        'breakaway transparent glass combiner tucked inside the upper brow rim projects a '
        'single, infinity-focused directional chevron above the horizon, paired with stereo '
        "spatial audio. Heavy GPS and cellular tasks offload to the rider's phone over "
        'Bluetooth, giving the pod over 10 hours of battery life.'
    ),
    "engine": (
        'Putting AI on a helmet solves two hard engineering problems that break standard '
        "dashcams. First, a rider's head is constantly turning and leaning. Instead of a "
        'power-hungry, hot GPU, we run quantized models on a sub-1-watt Edge NPU—like '
        "STMicroelectronics' STM32N6—fusing high-frequency IMU data to stabilize camera and "
        'radar coordinates in under 25 milliseconds. Second, two-wheelers filter through '
        'tight city traffic every minute, so dumb proximity sensors trigger constant false '
        'alarms until riders turn them off. Our AI combines vision of pre-collision micro-'
        'cues, rear radar velocity, and acoustic intersection sensing, then filters every '
        "alert through the helmet's head-tracking IMU. If the rider's head is already turned "
        "toward the hazard, Sightline stays silent. We focus only on dangers they haven't "
        'seen.'
    ),
    "competition": (
        'Here is how we stand apart from every player in the market. Bike-mounted systems '
        "like RiderDome require professional wiring and don't know where the rider is "
        'looking. Full AR helmets like Aegis Rider cost over $1,100 and face sizing and '
        'certification bottlenecks. Add-on HUDs like EyeLights simply mirror distracting '
        'phone maps with zero AI or radar. Sightline AI is the only solution delivering '
        '360-degree camera and radar fusion, gaze-filtered alerting, and 10-second helmet '
        'portability at a $43 hardware cost. That unlocks a powerful business model: we '
        'provide pods at $0 upfront to commercial delivery fleets and insurers for $19 per '
        'rider per month, cutting accident claims while turning every courier into a road '
        'sensor—then license anonymized Near-Miss Heatmaps to cities so planners can fix '
        'dangerous intersections before fatal crashes happen.'
    ),
    "demo": (
        "Let's walk through how Sightline works in real traffic. In the first scenario, a car"
        " merges from the left. Our camera flags the trajectory, but the helmet's IMU sees "
        "the rider's head already turned 32 degrees left—so the brow glass stays dark and "
        'audio stays silent. Now watch what happens next: the rider looks straight ahead '
        'while a van speeds into their right blind spot, and cross-traffic approaches a blind'
        ' intersection behind a parked truck. Within 25 milliseconds, spatial audio chimes '
        'from the exact threat direction and the transparent brow combiner projects a single '
        'directional chevron—buying the rider 1.6 seconds to brake smoothly in full control, '
        'without risky auto-braking on two wheels. Finally, that anonymized near-miss logs '
        'automatically to our cloud portal, updating the fleet safety score and municipal '
        'Near-Miss Heatmap.'
    ),
    "roadmap": (
        'Here is our 12-month roadmap from prototype to commercial revenue. Over the next '
        'three months, we will assemble our dev-kit prototype and train our quantized IMU-'
        'stabilized models on 500 hours of real urban scooter footage to push false positives'
        ' below 2%. In Q2, we deploy 150 units in a closed pilot with a local urban delivery '
        'fleet to validate daily battery endurance and quantify near-miss reduction. In Q3, '
        'we finalize our weatherproof IP65 enclosure under 55 grams, convert our pilot fleet '
        'into paid $19-per-rider SaaS contracts, and open prosumer orders. By Q4, we launch '
        'our municipal Near-Miss Heatmap API for cities and insurers while opening licensing '
        "partnerships with major helmet manufacturers. Thank you—we're ready for your "
        'questions.'
    ),
    "appendix": (
        'Backup slide for Q&A — not presented in the 7-minute run.\n'
        '\n'
        'Q1: Why a brow-mounted combiner instead of projecting onto the visor glass? It '
        'avoids curved-visor optical distortion, roughly 400 milliseconds of eye-refocus lag,'
        ' and ruining thirty-dollar replaceable shields once they scratch.\n'
        '\n'
        "Q2: Why doesn't Sightline brake the bike automatically? Auto-braking on two wheels "
        'mid-turn or on wet paint throws the rider off balance. Buying one and a half to two '
        'seconds of reaction time keeps the rider in control and avoids vehicle-wiring '
        'liability.\n'
        '\n'
        'Q3: Why a sub-1-watt Edge NPU instead of a mobile GPU? GPUs pull 10 to 25 watts and '
        'need heavy batteries. The STM32N6 runs our sub-25-millisecond safety reflexes at '
        "under half a watt, while heavy tasks offload to the rider's phone.\n"
        '\n'
        'Q4: Does clipping onto a helmet affect DOT or ECE safety certification? No. We use a'
        ' low-profile breakaway mount outside the impact zone, just like GoPro and Cardo '
        'intercom mounts.'
    ),
}


STEPS = ["Challenge", "Solution", "Competition", "Demo", "Roadmap"]
TIMING = {
    "title": "0:00 – 0:20", "challenge": "0:20 – 1:30", "solution": "1:30 – 2:30",
    "engine": "2:30 – 3:30", "competition": "3:30 – 4:45", "demo": "4:45 – 6:00",
    "roadmap": "6:00 – 7:00", "appendix": "Q&A backup",
}


def notes(slide, key):
    slide.notes_slide.notes_text_frame.text = f"[{TIMING[key]}]\n\n{NOTES[key]}"


def tracker(slide, current):
    """Five-step framework tracker, top right; the current step is filled amber."""
    d, gap = 0.36, 0.2
    x0 = 12.75 - 5 * d - 4 * gap
    for i in range(5):
        x = x0 + i * (d + gap)
        if i + 1 < current:
            num_badge(slide, x, 0.42, d, str(i + 1), fg=WHITE, fill=BORDER, size=12)
        elif i + 1 == current:
            num_badge(slide, x, 0.42, d, str(i + 1), fg=BG, fill=AMBER, size=12)
        else:
            shp = num_badge(slide, x, 0.42, d, str(i + 1), fg=GRAY, fill=None, size=12)
            shp.line.color.rgb = rgb(BORDER)
            shp.line.width = Pt(1.25)


def chrome(slide, step, headline, marker=None, footer=True):
    """Section marker + one-message headline + framework tracker + footer."""
    if step:
        tracker(slide, step)
        marker = marker or f"{step}  ·  {STEPS[step - 1].upper()}"
    text(slide, 0.6, 0.42, 7.5, 0.34, marker, size=13, bold=True, color=AMBER)
    text(slide, 0.6, 0.78, 11.0, 0.7, headline, size=30, bold=True, name="Title")
    if footer:
        text(slide, 0.6, 7.08, 6, 0.25,
             [[("SIGHTLINE AI", {"bold": True, "color": AMBER}),
               ("   ·   Investor Pitch 2026", {})]], size=10, color=GRAY)


def new_slide(prs):
    s = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(s)
    return s


def stat(slide, x, y, w, big, label, color, big_size=54, label_size=16,
         label_color=WHITE, align=PP_ALIGN.LEFT):
    text(slide, x, y, w, 0.95, big, size=big_size, bold=True, color=color, align=align)
    text(slide, x, y + 0.95, w, 0.75, label, size=label_size, color=label_color, align=align)


# ======================================================== slides ===========
def slide_title(prs):
    s = new_slide(prs)
    hero = photo_fit("hero_pod", 7.9, 7.5, focus=(0.58, 0.5), fade_left=0.12)
    if hero:
        pic = picture(s, hero, 13.333 - 7.9, 0, w=7.9, h=7.5)
        alt_text(pic, "Concept render: compact sensor pod clipped to the side of a helmet")
        text(s, 9.7, 7.1, 3.3, 0.25, "CONCEPT RENDER", size=10, bold=True, color=GRAY,
             align=PP_ALIGN.RIGHT)
    else:
        picture(s, ASSETS / "helmet_pod.png", 6.3, 2.0, w=6.6)
    text(s, 0.7, 2.0, 6.0, 1.1, "SIGHTLINE AI", size=60, bold=True, name="Title")
    text(s, 0.7, 3.15, 5.2, 1.2,
         "360° Edge-AI Collision Prediction That Clips Onto Any Helmet",
         size=24, color=WHITE, line_spacing=1.05)
    pill(s, 0.7, 4.65, 5.1, 0.5,
         "Sense the street. Filter the noise. Focus only what matters.", fg=AMBER,
         fill=CARD, size=14)
    text(s, 0.7, 6.95, 6.5, 0.3,
         "Two-Wheeler Active Safety  |  Fleet & Urban Mobility Intelligence",
         size=13, color=GRAY)
    notes(s, "title")


def slide_challenge(prs):
    s = new_slide(prs)
    bg = photo_fit("street_couriers", 13.333, 7.5, focus=(0.5, 0.45), darken=0.55,
                   shade_left=0.55, shade_bottom=0.8)
    if bg:
        pic = picture(s, bg, 0, 0, w=13.333, h=7.5)
        alt_text(pic, "Concept render: delivery couriers on scooters in dusk city traffic")
        text(s, 9.7, 7.1, 3.05, 0.25, "CONCEPT RENDER", size=10, bold=True, color=GRAY,
             align=PP_ALIGN.RIGHT)
    chrome(s, 1, "Riders get less than 1.5 seconds — and zero protection")
    stats = [
        ("28x", RED, "higher fatality risk per km\nthan car occupants"),
        ("< 1.5s", AMBER, "to react to blind-spot merges\nand hidden intersections"),
        ("95%+", CYAN, "of scooters, e-bikes & couriers\nride with no active safety"),
    ]
    for i, (big, col, label) in enumerate(stats):
        stat(s, 0.6 + i * 4.1, 4.75, 3.9, big, label.split("\n"), col, big_size=66,
             label_size=17)
    notes(s, "challenge")


def slide_solution(prs):
    s = new_slide(prs)
    chrome(s, 2, "A 55g pod that clips onto any helmet")
    picture(s, ASSETS / "helmet_pod.png", 0.35, 1.7, w=8.35)
    for i, (big, label) in enumerate([("55g", "total weight"), ("~$43", "core BOM"),
                                      ("10h+", "battery life")]):
        text(s, 0.85 + i * 2.75, 6.3, 2.6, 0.5,
             [[(big, {"size": 26, "bold": True, "color": AMBER}),
               ("  " + label, {"size": 14, "color": GRAY})]])
    feats = [
        ("Clips on in 10 seconds", "Any helmet · no re-certification", AMBER),
        ("Camera + rear radar", "360° view, even in rain or dark", CYAN),
        ("One amber chevron", "Brow glass · visor untouched", AMBER),
        ("Spatial audio", "Hear where the threat is", CYAN),
    ]
    y, h, gap = 1.7, 1.12, 0.2
    for i, (head, sub, col) in enumerate(feats):
        box(s, 8.95, y, 3.8, h)
        num_badge(s, 9.12, y + (h - 0.42) / 2, 0.42, str(i + 1), fill=col, size=14)
        text(s, 9.72, y + 0.2, 2.95, 0.4, head, size=17, bold=True)
        text(s, 9.72, y + 0.6, 2.95, 0.35, sub, size=14, color=GRAY)
        y += h + gap
    notes(s, "solution")


def slide_engine(prs):
    s = new_slide(prs)
    chrome(s, 2, "Alerts only for the danger you haven't seen")
    picture(s, ASSETS / "ai_pipeline.png", 0.6, 1.7, w=12.15)
    tiles = [
        ("RIDER ALREADY SEES IT", "Silent", WHITE, "no alert fatigue"),
        ("RIDER DOESN'T SEE IT", "Chevron + chime", AMBER, "from the threat's direction"),
        ("REACTION TIME", "< 25ms", CYAN, "on a sub-1W edge chip"),
    ]
    w, gap = 3.9, 0.225
    for i, (lab, big, col, sub) in enumerate(tiles):
        x = 0.6 + i * (w + gap)
        box(s, x, 5.15, w, 1.65)
        text(s, x + 0.25, 5.3, w - 0.5, 0.3, lab, size=12, bold=True, color=GRAY)
        text(s, x + 0.25, 5.6, w - 0.5, 0.6, big, size=28, bold=True, color=col)
        text(s, x + 0.25, 6.25, w - 0.5, 0.35, sub, size=14, color=GRAY)
    notes(s, "engine")


def slide_competition(prs):
    s = new_slide(prs)
    chrome(s, 3, "The only 360°, gaze-aware system that fits any helmet")
    picture(s, ASSETS / "positioning_map.png", 0.45, 1.65, w=7.4)
    box(s, 8.2, 1.7, 4.55, 1.9, fill=CARD, line=AMBER, line_w=1.25)
    text(s, 8.45, 1.85, 4.1, 0.3, "OUR EDGE", size=12, bold=True, color=AMBER)
    text(s, 8.45, 2.15, 4.1, 1.35,
         "Gaze-filtered 360° collision prevention for riders — plus a live near-miss "
         "map for fleets and cities.", size=18, bold=True)
    text(s, 8.2, 3.85, 4.55, 0.3, "HOW WE MAKE MONEY", size=12, bold=True, color=GRAY)
    streams = [
        ("$19/mo", "per rider · fleets & insurers,\n$0 upfront hardware"),
        ("$249", "prosumer edition\nwith brow combiner"),
        ("Data", "near-miss heatmaps\nfor city agencies"),
    ]
    y = 4.2
    for big, label in streams:
        box(s, 8.2, y, 4.55, 0.82)
        text(s, 8.4, y, 1.55, 0.82, big, size=22, bold=True, color=AMBER,
             anchor=MSO_ANCHOR.MIDDLE)
        text(s, 10.0, y, 2.65, 0.82, label.split("\n"), size=13, color=WHITE,
             anchor=MSO_ANCHOR.MIDDLE)
        y += 0.82 + 0.12
    notes(s, "competition")


def slide_demo(prs):
    s = new_slide(prs)
    chrome(s, 4, "Buying riders 1.5–2 extra seconds to react")
    picture(s, ASSETS / "demo_panels.png", 0.6, 1.7, w=12.15)
    caps = [
        ("Rider sees the merging car", "stays silent"),
        ("Unseen van + hidden cross-traffic", "chevron + chime, 1.6s to brake"),
        ("Near-miss logged anonymously", "live city risk map"),
    ]
    w, gap = 3.9, 0.225
    for i, (cond, out) in enumerate(caps):
        x = 0.6 + i * (w + gap)
        text(s, x + 0.1, 5.45, w - 0.2, 1.2,
             [[(cond, {"bold": True})],
              [("→  ", {"color": AMBER, "bold": True}), (out, {"color": AMBER, "bold": True})]],
             size=18, space_after=4)
    notes(s, "demo")


def slide_roadmap(prs):
    s = new_slide(prs)
    chrome(s, 5, "12 months from prototype to paying fleets")
    qs = [
        ("Q1", "MONTHS 1–3", "Prototype", "Dev kit + 500 hrs of street data, <\u00a02% false alerts", CYAN),
        ("Q2", "MONTHS 4–6", "150-pod courier pilot", "Prove battery life, gaze accuracy & fewer near-misses", CYAN),
        ("Q3", "MONTHS 7–9", "Paid fleets", "$19/rider/mo contracts + B2C pre-orders", AMBER),
        ("Q4", "MONTHS 10–12", "Cities + helmet makers", "Near-miss heatmap API + OEM licensing", AMBER),
    ]
    w, step = 2.85, 3.1
    cx0 = 0.6 + w / 2
    line = s.shapes.add_connector(1, Inches(cx0), Inches(2.85), Inches(cx0 + 3 * step),
                                  Inches(2.85))
    line.line.color.rgb = rgb(BORDER)
    line.line.width = Pt(3)
    for i, (q, months, head, detail, col) in enumerate(qs):
        cx = cx0 + i * step
        x = cx - w / 2
        text(s, x, 1.85, w, 0.3, months, size=12, bold=True, color=GRAY, align=PP_ALIGN.CENTER)
        num_badge(s, cx - 0.42, 2.43, 0.84, q, fill=col, size=18)
        text(s, x, 3.55, w, 0.85, head, size=20, bold=True, align=PP_ALIGN.CENTER)
        text(s, x + 0.1, 4.2, w - 0.2, 1.1, detail, size=14, color=GRAY, align=PP_ALIGN.CENTER)
    box(s, 3.4, 5.85, 6.53, 0.85, fill=CARD, line=AMBER, radius=0.5, line_w=1.25)
    text(s, 3.4, 5.85, 6.53, 0.85,
         [[("Thank you", {"bold": True, "color": WHITE}),
           ("   ·   ", {"color": BORDER}), ("Questions?", {"bold": True, "color": AMBER})]],
         size=22, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    notes(s, "roadmap")


def slide_appendix(prs):
    s = new_slide(prs)
    chrome(s, None, "Technical & safety deep-dive", marker="BACKUP  ·  Q&A REFERENCE")
    qa = [
        ("Why a brow combiner, not the visor?", AMBER,
         "Avoids curved-visor distortion, 400ms eye-refocus lag, and ruining $30 "
         "replaceable shields."),
        ("Why not brake the bike automatically?", RED,
         "Auto-braking mid-turn or on wet paint throws the rider off balance; 1.5–2s of "
         "warning keeps the rider in control and avoids vehicle-wiring liability."),
        ("Why a sub-1W NPU, not a GPU?", CYAN,
         "GPUs pull 10–25W and need heavy batteries; the STM32N6 runs <25ms reflexes at "
         "<0.5W and offloads heavy tasks to the phone."),
        ("Does clipping on affect DOT/ECE certs?", AMBER,
         "No — a low-profile breakaway mount outside the impact zone, like GoPro and "
         "Cardo intercom mounts."),
    ]
    w, h, gx, gy = 5.975, 2.45, 0.2, 0.2
    for i, (q, col, a) in enumerate(qa):
        x = 0.6 + (i % 2) * (w + gx)
        y = 1.75 + (i // 2) * (h + gy)
        box(s, x, y, w, h)
        num_badge(s, x + 0.25, y + 0.25, 0.55, f"Q{i + 1}", fill=col, size=14)
        text(s, x + 1.0, y + 0.3, w - 1.25, 0.45, q, size=18, bold=True)
        text(s, x + 1.0, y + 0.95, w - 1.25, 1.35, a, size=15, color=GRAY)
    notes(s, "appendix")


def build_deck():
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    prs.core_properties.title = "Sightline AI — Investor Pitch"
    prs.core_properties.author = "Sightline AI"
    for fn in (slide_title, slide_challenge, slide_solution, slide_engine,
               slide_competition, slide_demo, slide_roadmap, slide_appendix):
        fn(prs)
    prs.save(OUTPUT)
    print(f"  wrote {OUTPUT.name}")


def main():
    ASSETS.mkdir(exist_ok=True)
    print("Rendering diagrams…")
    draw_helmet_pod()
    draw_ai_pipeline()
    draw_demo_panels()
    draw_positioning_map()
    print("Building deck…")
    build_deck()


if __name__ == "__main__":
    main()
