#!/usr/bin/env python3
"""Build the Sightline AI investor pitch deck.

Step 1 renders four 300-DPI schematic diagrams into ./assets with matplotlib.
Step 2 assembles a 16:9 (13.333" x 7.5") PowerPoint deck with python-pptx,
including the full spoken script in each slide's speaker notes.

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


# =========================================================== diagram 2 =====
def draw_challenge_map():
    fig, ax = new_canvas(8, 6.3, (-1.2, 12.2), (-6.1, 4.45))
    # building blocks (inset from road edges by a sidewalk)
    sw = 0.35
    blocks = [(-1.2, 2.4 + sw, 6.0 + 1.2 - sw, 3.0), (9.0 + sw, 2.4 + sw, 4.0, 3.0),
              (-1.2, -7.4, 6.0 + 1.2 - sw, 7.4 - 2.4 - sw),
              (9.0 + sw, -7.4, 4.0, 7.4 - 2.4 - sw)]
    for x, y, w, h in blocks:
        ax.add_patch(Rectangle((x, y), w, h, fc=BLOCK, ec="none", zorder=1))
    for x, y, w, h in blocks:  # sidewalk edge
        ax.add_patch(Rectangle((x - sw if x > 0 else x, y - sw if y > 0 else y),
                               w + sw, h + sw, fc="none", ec=BORDER, lw=0.8, zorder=1))
    # roads
    ax.add_patch(Rectangle((-1.2, -2.4), 13.4, 4.8, fc=ROAD, ec="none", zorder=2))
    ax.add_patch(Rectangle((6.0, -7.4), 3.0, 12.2, fc=ROAD, ec="none", zorder=2))
    # lane markings
    ax.plot([-1.2, 6.0], [0, 0], color=AMBER, lw=1.6, alpha=0.7, zorder=3)
    ax.plot([9.0, 12.2], [0, 0], color=AMBER, lw=1.6, alpha=0.7, zorder=3)
    for y in (-0.9, 1.2):
        ax.plot([-1.2, 6.0], [y, y], color=WHITE, lw=1.2, ls=(0, (5, 5)), alpha=0.35, zorder=3)
        ax.plot([9.0, 12.2], [y, y], color=WHITE, lw=1.2, ls=(0, (5, 5)), alpha=0.35, zorder=3)
    ax.plot([7.5, 7.5], [-7.4, -2.4], color=AMBER, lw=1.6, alpha=0.7, zorder=3)
    ax.plot([7.5, 7.5], [2.4, 4.75], color=AMBER, lw=1.6, alpha=0.7, zorder=3)
    ax.plot([-1.2, 6.0], [-1.8, -1.8], color=WHITE, lw=0.8, alpha=0.25, zorder=3)
    # crosswalks
    for xs in np.arange(6.15, 9.0, 0.32):
        ax.add_patch(Rectangle((xs, -2.95), 0.16, 0.45, fc=WHITE, alpha=0.18, zorder=3, lw=0))
        ax.add_patch(Rectangle((xs, 2.5), 0.16, 0.45, fc=WHITE, alpha=0.18, zorder=3, lw=0))

    rider = (1.9, -1.35)
    truck = (4.95, -2.1)
    cross = (6.75, -3.4)

    # blind-spot merge zone of the car (car ahead-left, merging right)
    zone = Polygon([(3.0, -0.9), (0.2, -0.9), (-0.2, -1.8), (3.0, -1.8)], closed=True,
                   fc=RED, alpha=0.22, ec=RED, lw=1.4, ls="--", zorder=4)
    ax.add_patch(zone)
    vehicle(ax, 3.55, -0.45, 1.7, 0.72, "#CBD5E1", "right", z=8)
    arr = FancyArrowPatch((4.5, -0.45), (5.75, -1.3), connectionstyle="arc3,rad=-0.35",
                          arrowstyle="-|>,head_length=6,head_width=4", color=RED, lw=2.2,
                          zorder=9)
    ax.add_patch(arr)

    # occluded sightline + hidden zone behind truck
    # occlusion shadow cast by the truck as seen from the rider
    corners = [np.array(truck) + d for d in ((-1.0, -0.31), (1.0, 0.31))]
    r0 = np.array(rider)
    far = [r0 + (c - r0) * 6 for c in corners]
    hidden = Polygon([corners[0], corners[1], far[1], far[0]], closed=True,
                     fc=RED, alpha=0.08, ec="none", zorder=4)
    ax.add_patch(hidden)
    ax.plot([rider[0], 4.6], [rider[1], -1.95], color=CYAN, lw=1.6, zorder=9)
    ax.plot([4.6, cross[0]], [-1.95, cross[1] + 0.7], color=CYAN, lw=1.4,
            ls=(0, (3, 3)), alpha=0.6, zorder=9)
    ax.text(4.42, -1.62, "✕", color=RED, fontsize=15, fontweight="bold",
            ha="center", va="center", zorder=14)

    vehicle(ax, truck[0], truck[1], 2.0, 0.62, "#64748B", "right", "BOX TRUCK",
            label_color=WHITE, z=10, fontsize=6.5)
    vehicle(ax, cross[0], cross[1], 1.5, 0.68, RED, "up", z=8)
    ax.add_patch(FancyArrowPatch((cross[0], cross[1] + 0.85), (cross[0], cross[1] + 1.55),
                                 arrowstyle="-|>,head_length=5,head_width=3.5",
                                 color=RED, lw=2, zorder=9))
    # rider trail + glyph
    ax.plot([-1.2, rider[0] - 0.6], [rider[1], rider[1]], color=AMBER, lw=2,
            ls=(0, (1, 2.5)), alpha=0.8, zorder=9)
    scooter(ax, *rider, 0, 0.9, z=12)

    # labels
    ax.text(1.45, -2.95, "SCOOTER RIDER", color=AMBER, fontsize=10.5, fontweight="bold",
            ha="center", va="top", zorder=15)
    ax.text(1.45, -3.42, "approaching intersection", color=GRAY, fontsize=8.5,
            ha="center", va="top", zorder=15)
    lbl = dict(boxstyle="round,pad=0.45,rounding_size=0.25", fc=BG, ec=RED, lw=1.4)
    ax.text(1.4, 1.35, "Blind-spot merge zone\n< 1.5s reaction window", color=WHITE,
            fontsize=10.5, fontweight="bold", ha="center", va="center", bbox=lbl,
            zorder=16, linespacing=1.4)
    ax.annotate("", xy=(1.4, -0.95), xytext=(1.4, 0.68),
                arrowprops=dict(arrowstyle="-", color=RED, lw=1.2), zorder=15)
    ax.text(10.6, -3.4, "Occluded\ncross-traffic", color=RED, fontsize=10.5,
            fontweight="bold", ha="center", va="center", zorder=15, linespacing=1.3)
    ax.annotate("", xy=(7.15, -3.4), xytext=(9.55, -3.4),
                arrowprops=dict(arrowstyle="-", color=GRAY, lw=1), zorder=15)
    ax.text(10.6, -4.9, "Parked truck\nblocks sightline", color=WHITE, fontsize=9.5,
            ha="center", va="center", zorder=15, linespacing=1.3)
    ax.annotate("", xy=(5.6, -2.42), xytext=(9.55, -4.7),
                arrowprops=dict(arrowstyle="-", color=GRAY, lw=1), zorder=15)
    ax.text(3.55, 0.25, "Merging car", color="#CBD5E1", fontsize=9.5, ha="center",
            va="bottom", zorder=15)
    save(fig, "challenge_map.png")


# =========================================================== diagram 3 =====
def draw_ai_pipeline():
    fig, ax = new_canvas(13, 3.35, (0, 13), (0, 3.35))
    stages = [
        ("1", "360° SENSORS", CYAN,
         ["Wide-FOV camera", "60GHz mmWave radar", "9-axis IMU", "Dual acoustic mics"]),
        ("2", "SUB-1W EDGE NPU  ·  STM32N6", AMBER,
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


TOTAL_SLIDES = 8


def chrome(slide, idx, title, subtitle=None, timing=None):
    """Common header (title/subtitle/timing chip) + footer for content slides."""
    set_bg(slide)
    text(slide, 0.6, 0.38, 10.2, 0.55, title, size=28, bold=True, name="Title")
    if subtitle:
        text(slide, 0.6, 0.93, 10.6, 0.4, subtitle, size=15, color=GRAY, name="Subtitle")
    if timing:
        pill(slide, 11.18, 0.47, 1.55, 0.36, timing, fg=CYAN, size=12)
    text(slide, 0.6, 7.08, 6, 0.25,
         [[("SIGHTLINE AI", {"bold": True, "color": AMBER}),
           ("   ·   Investor Pitch 2026   ·   Confidential", {})]],
         size=10, color=GRAY)
    text(slide, 11.73, 7.08, 1.0, 0.25, f"{idx} / {TOTAL_SLIDES}", size=10, color=GRAY,
         align=PP_ALIGN.RIGHT)


def cell_borders(cell, color, width_pt=1.5):
    """Give a table cell thin solid borders on all four sides."""
    from pptx.oxml.ns import qn
    tcPr = cell._tc.get_or_add_tcPr()
    for idx, tag in enumerate(("a:lnL", "a:lnR", "a:lnT", "a:lnB")):
        for old in tcPr.findall(qn(tag)):
            tcPr.remove(old)
        ln = tcPr.makeelement(qn(tag), {"w": str(int(Pt(width_pt))), "cmpd": "sng"})
        fill = ln.makeelement(qn("a:solidFill"), {})
        clr = fill.makeelement(qn("a:srgbClr"), {"val": color.lstrip("#")})
        fill.append(clr)
        ln.append(fill)
        # borders must precede the cell fill element in tcPr
        tcPr.insert(idx, ln)


def photo_fit(name, w_in, h_in, focus=(0.5, 0.5), fade_left=0.0, radius_in=0.0,
              shade_left=0.0, ppi=220):
    """Cover-crop photos/<name>.png to exactly w_in x h_in and return the processed path.

    focus      -- (x, y) fraction of the source kept centred when cropping
    fade_left  -- fraction of the width over which the left edge fades to transparent
    radius_in  -- rounded-corner radius in inches
    shade_left -- 0..1 strength of a left-to-right dark-slate shade (for overlaid text)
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

    if shade_left:
        bg = Image.new("RGBA", im.size, tuple(int(BG[i:i + 2], 16) for i in (1, 3, 5)) + (0,))
        ramp = np.clip(1 - np.linspace(0, 1, tw) / 0.75, 0, 1) * 255 * shade_left
        bg.putalpha(Image.fromarray(np.tile(ramp.astype("uint8"), (th, 1))))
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


def notes(slide, script):
    slide.notes_slide.notes_text_frame.text = script


# ======================================================== slides ===========
def slide_title(prs):
    s = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(s)
    hero = photo_fit("hero_pod", 7.6, 7.5, focus=(0.62, 0.5), fade_left=0.42)
    if hero:
        # photoreal concept render, full-bleed right half, fading into the background
        pic = picture(s, hero, 13.333 - 7.6, 0, w=7.6, h=7.5)
        alt_text(pic, "Concept render: compact sensor pod clipped to the side of a helmet")
        text(s, 9.7, 0.32, 3.1, 0.3, "CONCEPT RENDER", size=10, bold=True, color=GRAY,
             align=PP_ALIGN.RIGHT)
    else:
        # visual: helmet schematic on right half inside a soft card
        box(s, 6.35, 0.55, 6.45, 5.95, fill=CARD, line=BORDER, radius=0.04)
        picture(s, ASSETS / "helmet_pod.png", 6.5, 1.75, w=6.15)
        text(s, 6.7, 0.8, 5.8, 0.35,
             [[("55g POD  ·  ", {"color": AMBER, "bold": True}),
               ("FORWARD CAM + REAR 60GHz RADAR + BROW COMBINER",
                {"color": GRAY, "bold": True})]],
             size=12)
    pill(s, 0.7, 1.2, 2.55, 0.38, "SEED PITCH  ·  2026", fg=CYAN, size=12)
    text(s, 0.7, 1.95, 5.6, 1.1, "SIGHTLINE AI", size=58, bold=True, name="Title")
    text(s, 0.7, 3.05, 5.4, 1.2,
         "360° Edge-AI Collision Prediction That Clips Onto Any Helmet",
         size=24, color=WHITE, line_spacing=1.05)
    pill(s, 0.7, 4.55, 5.35, 0.5,
         "Sense the street. Filter the noise. Focus only what matters.", fg=AMBER,
         fill=CARD, size=14)
    # three proof points
    stats = [("55g", "clip-on pod"), ("< 25ms", "edge reflex"), ("10 sec", "to fit any helmet")]
    for i, (big, small) in enumerate(stats):
        x = 0.7 + i * 1.85
        text(s, x, 5.45, 1.75, 0.5, big, size=24, bold=True, color=AMBER)
        text(s, x, 5.95, 1.75, 0.3, small, size=13, color=GRAY)
    text(s, 0.7, 6.92, 9, 0.3,
         "Two-Wheeler Active Safety  |  Fleet & Urban Mobility Intelligence",
         size=13, color=GRAY)
    pill(s, 11.18, 6.88, 1.55, 0.36, "0:00 – 0:20", fg=CYAN, size=12)
    notes(s, "Every day, millions of urban riders and delivery couriers share chaotic streets "
             "with zero active collision protection. Modern cars have radar, cameras, and "
             "blind-spot alerts—riders have nothing. We're Sightline AI, and we've built a "
             "55-gram AI safety pod that clips onto any existing helmet in ten seconds to "
             "predict unseen hazards before impact.")


def slide_challenge(prs):
    s = prs.slides.add_slide(prs.slide_layouts[6])
    chrome(s, 2, "1. The Challenge: The Urban Two-Wheeler Safety Gap",
           "High fatality exposure, sub-second reaction windows, and zero affordable active safety",
           "0:20 – 1:30")
    kpis = [
        ("28x", RED, "Higher Fatality Risk",
         "Two-wheeler riders face up to 28x higher death rates per km than car occupants "
         "(~30% of global road fatalities)."),
        ("< 1.5s", AMBER, "Reaction Window",
         "Over 70% of urban crashes stem from blind-spot merges, occluded intersections, "
         "and car “dooring.”"),
        ("95%+", CYAN, "Unprotected",
         "Scooters, e-bikes, and last-mile delivery couriers ride with zero active "
         "collision-warning systems."),
    ]
    y = 1.55
    for big, col, head, body in kpis:
        box(s, 0.6, y, 6.75, 1.12)
        text(s, 0.8, y, 1.75, 1.12, big, size=34, bold=True, color=col,
             anchor=MSO_ANCHOR.MIDDLE)
        text(s, 2.6, y + 0.14, 4.6, 0.32, head, size=15, bold=True)
        text(s, 2.6, y + 0.45, 4.6, 0.62, body, size=13, color=GRAY)
        y += 1.24
    bullets(s, 0.6, 5.35, 6.75, 1.6, [
        "Last-mile delivery growth has driven commercial two-wheeler insurance claims and "
        "downtime to record highs.",
        [("Existing retrofits cost $600–$1,500+ ", {"bold": True}),
         ("with vehicle wiring; full smart helmets stall in 18-month DOT/ECE crash "
          "certifications; cities rely on reactive police crash data after injuries occur.", {})],
    ], size=13, space_after=6)
    box(s, 7.65, 1.55, 5.1, 5.35)
    picture(s, ASSETS / "challenge_map.png", 7.8, 1.7, w=4.8)
    street = photo_fit("street_couriers", 4.8, 1.2, focus=(0.5, 0.55), radius_in=0.12,
                       shade_left=0.85)
    if street:
        pic = picture(s, street, 7.8, 5.55, w=4.8, h=1.2)
        alt_text(pic, "Concept render: delivery couriers on scooters in dusk city traffic")
        text(s, 8.0, 5.62, 3.0, 1.05,
             [[("Millions of couriers.", {"bold": True, "color": WHITE})],
              [("Zero active protection.", {"bold": True, "color": AMBER})]],
             size=14, anchor=MSO_ANCHOR.MIDDLE)
        text(s, 10.6, 6.47, 1.9, 0.22, "CONCEPT RENDER", size=10, bold=True, color=GRAY,
             align=PP_ALIGN.RIGHT)
    else:
        text(s, 7.9, 5.7, 4.6, 1.05,
             [[("Typical urban conflict: ", {"bold": True, "color": WHITE}),
               ("a parked truck hides cross-traffic while a merging car closes the rider's "
                "lane — under 1.5s to react.", {})]], size=13, color=GRAY)
    notes(s, "Let's look at the scale of this problem. Vulnerable road users—motorcyclists, "
             "e-bike commuters, and urban delivery couriers—account for nearly 30% of global "
             "road fatalities, facing up to 28 times higher fatality risk per kilometer than "
             "car drivers. In dense cities, over 70% of collisions happen in blind spots, at "
             "occluded intersections, or from sudden car door openings, where a rider has less "
             "than 1.5 seconds to react. Meanwhile, the last-mile delivery economy has put "
             "millions of full-time couriers on two wheels—yet over 95% ride with zero active "
             "safety technology. Existing hardware retrofits cost over $600 and require vehicle "
             "wiring, full smart helmets get trapped in years of safety certification, and "
             "cities only learn an intersection is dangerous after someone gets hurt.")


def slide_solution(prs):
    s = prs.slides.add_slide(prs.slide_layouts[6])
    chrome(s, 3, "2. Novel Solution: A 55g Clip-On Pod for Any Helmet",
           "Zero helmet manufacturing, zero crash-cert delays, zero visor modification",
           "1:30 – 2:30")
    box(s, 0.6, 1.55, 5.6, 5.35)
    picture(s, ASSETS / "helmet_pod.png", 0.72, 3.0, w=5.36)
    text(s, 0.85, 1.75, 5.1, 0.3, "HARDWARE SCHEMATIC  ·  SIDE PROFILE", size=12, bold=True,
         color=GRAY)
    text(s, 0.85, 2.05, 5.1, 0.5,
         [[("~$43 core BOM", {"bold": True, "color": AMBER}),
           ("  ·  10+ hr battery  ·  IP65 target", {"color": WHITE})]], size=14)
    feats = [
        ("Universal Clip-On Pod (<55g)", AMBER,
         "Attaches externally in 10 seconds like a GoPro/intercom—bypassing DOT/ECE "
         "certification delays and sizing inventory (~$43 core BOM).", 1.1),
        ("360° Sensor Array", CYAN,
         "Wide-FOV forward camera + rear 60GHz mmWave radar + 9-axis head-tracking IMU + "
         "dual acoustic mics.", 1.1),
        ("Breakaway Transparent Brow Combiner", AMBER,
         "Thumbnail-sized, infinity-focused optical glass tucked inside the upper brow rim "
         "projects a single directional chevron above the road horizon—zero eye refocusing, "
         "and the outer visor stays 100% untouched.", 1.33),
        ("Spatial Audio + Split-Compute", CYAN,
         "Stereo directional chimes trigger instant left/right reflexes, while GPS/cellular "
         "offload to the rider's phone over BLE for 10+ hours of battery life.", 1.33),
    ]
    y, gap = 1.55, 0.163
    for i, (head, col, body, h) in enumerate(feats):
        box(s, 6.45, y, 6.3, h)
        num_badge(s, 6.62, y + 0.17, 0.4, str(i + 1), fill=col, size=14)
        text(s, 7.2, y + 0.15, 5.4, 0.32, head, size=15, bold=True)
        text(s, 7.2, y + 0.47, 5.4, h - 0.52, body, size=13, color=GRAY)
        y += h + gap
    notes(s, "Our solution is not a new helmet—it's a 55-gram universal pod that clips onto any "
             "helmet a rider already owns, just like an action camera or Bluetooth intercom. By "
             "staying external, we avoid two years of crash-testing delays and sizing inventory. "
             "Inside the pod, we combine a forward wide-angle camera, a rear 60-gigahertz "
             "millimeter-wave radar for blind spots, dual microphones, and a 9-axis IMU. "
             "Crucially, we don't project cluttered screens onto the curved outer visor—which "
             "forces the rider's eyes to refocus and ruins replaceable shields. Instead, a tiny "
             "breakaway transparent glass combiner tucked inside the upper brow rim projects a "
             "single, infinity-focused directional chevron above the horizon, paired with "
             "stereo spatial audio. Heavy GPS and cellular tasks offload to the rider's phone "
             "over Bluetooth, giving the pod over 10 hours of battery life.")


def slide_engine(prs):
    s = prs.slides.add_slide(prs.slide_layouts[6])
    chrome(s, 4, "2. Novel Solution: Edge AI Built for Moving Heads",
           "Sub-watt local reflexes (<25ms latency) paired with mobile/cloud GPU intelligence",
           "2:30 – 3:30")
    picture(s, ASSETS / "ai_pipeline.png", 0.6, 1.5, w=12.15)
    cols = [
        ("1. IMU-Stabilized Perception", CYAN,
         "Runs on a sub-1W Edge NPU (STM32N6 Cortex-M55 + 600-GOPS NPU, not a hot 15W GPU), "
         "fusing 9-axis IMU data at 30 FPS to cancel out head turns and cornering lean."),
        ("2. Multi-Modal Hazard Prediction", AMBER,
         "Vision detects parked-car wheel turns, door openings, and brake cascades; 60GHz "
         "radar tracks rear blind-spot closing speeds in rain or dark; acoustic + V2N mesh "
         "flags blind intersection cross-traffic."),
        ("3. Gaze-Filtered Focus · Zero Alert Fatigue", CYAN,
         "Cross-checks threat trajectory against head orientation—stays 100% silent if the "
         "rider is already looking at the threat, firing alerts ONLY for unseen collisions."),
    ]
    w, gap = 3.9, 0.225
    for i, (head, col, body) in enumerate(cols):
        x = 0.6 + i * (w + gap)
        box(s, x, 4.75, w, 2.15)
        text(s, x + 0.2, 4.88, w - 0.4, 0.3, f"STAGE {i + 1}", size=11, bold=True, color=GRAY)
        text(s, x + 0.2, 5.12, w - 0.4, 0.35, head.split(". ", 1)[1], size=15, bold=True,
             color=col)
        text(s, x + 0.2, 5.5, w - 0.4, 1.35, body, size=13, color=WHITE)
    notes(s, "Putting AI on a helmet solves two hard engineering problems that break standard "
             "dashcams. First, a rider's head is constantly turning and leaning. Instead of a "
             "power-hungry, hot GPU, we run quantized models on a sub-1-watt Edge NPU—like "
             "STMicroelectronics' STM32N6—fusing high-frequency IMU data to stabilize camera and "
             "radar coordinates in under 25 milliseconds. Second, two-wheelers filter through "
             "tight city traffic every minute, so dumb proximity sensors trigger constant false "
             "alarms until riders turn them off. Our AI combines vision of pre-collision "
             "micro-cues, rear radar velocity, and acoustic intersection sensing, then filters "
             "every alert through the helmet's head-tracking IMU. If the rider's head is already "
             "turned toward the hazard, Sightline stays silent. We focus only on dangers they "
             "haven't seen.")


def slide_competition(prs):
    s = prs.slides.add_slide(prs.slide_layouts[6])
    chrome(s, 5, "3. Competition & Unique Value Proposition",
           "Rider-centric 360° intelligence with a two-sided commercial flywheel",
           "3:30 – 4:45")
    header = ["Capability", "Bike Fleet ARAS\n(RiderDome)", "Full AR Helmets\n(Aegis Rider)",
              "Add-On HUDs\n(EyeLights)", "OEM Radar\n(Bosch / Garmin)", "Sightline AI"]
    rows = [
        ["Form Factor", "Wired to bike", "Full $1,500 helmet", "Passive mirror HUD",
         "$15k+ factory bikes", "10-sec clip-on any helmet"],
        ["360° Vision + Radar", "Camera only", "Camera only", "None", "Radar only",
         "Forward Cam + Rear Radar"],
        ["Gaze-Aware AI Filter", "No", "No", "No", "No", "Yes (9-Axis Head IMU)"],
        ["Visual UX", "Handlebar/dash", "Heavy AR overlay", "Mirrors phone maps",
         "Mirror LED", "Single directional chevron"],
        ["Upfront Cost", "High hardware + install", "$1,100–$1,800+", "~$400–$500",
         "OEM bundled", "$43 BOM ($0 upfront B2B)"],
    ]
    col_w = [1.95, 1.95, 1.95, 1.95, 1.95, 2.4]
    x0, y0 = 0.6, 1.5
    row_h = [0.62] + [0.44] * 5
    tbl = s.shapes.add_table(len(rows) + 1, 6, Inches(x0), Inches(y0),
                             Inches(sum(col_w)), Inches(sum(row_h))).table
    for j, cw in enumerate(col_w):
        tbl.columns[j].width = Inches(cw)
    for i, rh in enumerate(row_h):
        tbl.rows[i].height = Inches(rh)
    # strip default table style banding
    tblPr = tbl._tbl.tblPr
    tblPr.set("firstRow", "0")
    tblPr.set("bandRow", "0")
    for i, row in enumerate([header] + rows):
        for j, val in enumerate(row):
            cell = tbl.cell(i, j)
            ours = j == 5
            cell.fill.solid()
            if ours:
                cell.fill.fore_color.rgb = rgb("#3A2A0A") if i else rgb(AMBER)
            elif i == 0:
                cell.fill.fore_color.rgb = rgb(BORDER)
            else:
                cell.fill.fore_color.rgb = rgb(CARD if i % 2 else "#18233A")
            cell.margin_left = cell.margin_right = Inches(0.1)
            cell.margin_top = cell.margin_bottom = Inches(0.03)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell_borders(cell, BG)
            tf = cell.text_frame
            tf.word_wrap = True
            for k, line in enumerate(val.split("\n")):
                p = tf.paragraphs[0] if k == 0 else tf.add_paragraph()
                p.alignment = PP_ALIGN.LEFT if j == 0 else PP_ALIGN.CENTER
                r = p.add_run()
                r.text = line
                r.font.name = FONT
                r.font.size = Pt(13 if i else (12 if k else 13))
                if i == 0:
                    r.font.bold = k == 0
                    r.font.color.rgb = rgb(BG if ours else (WHITE if k == 0 else GRAY))
                    if ours:
                        r.font.size = Pt(16)
                elif ours:
                    r.font.bold = True
                    r.font.color.rgb = rgb(AMBER)
                elif j == 0:
                    r.font.bold = True
                    r.font.color.rgb = rgb(WHITE)
                else:
                    r.font.color.rgb = rgb(GRAY)
    # bottom callouts
    yb, hb = 4.85, 2.05
    box(s, 0.6, yb, 3.75, hb, fill=CARD, line=AMBER, line_w=1.25)
    text(s, 0.8, yb + 0.15, 3.4, 0.3, "UNIQUE VALUE PROPOSITION", size=12, bold=True,
         color=AMBER)
    text(s, 0.8, yb + 0.48, 3.4, 1.5,
         "Gaze-filtered 360° collision prevention for riders, paired with a live Near-Miss "
         "Intelligence network for fleets and cities.", size=15, bold=True)
    streams = [
        ("B2B Fleet & Insurer SaaS", "$19", "/rider/mo",
         "$0 upfront pod (modular LED or brow combiner) cutting claims 25–40%."),
        ("B2C Prosumer Flagship", "$249", " retail",
         "Transparent Brow Combiner edition."),
        ("B2G Municipal Data", "Heatmaps", "",
         "Anonymized Near-Miss Heatmaps for city traffic agencies."),
    ]
    w, gap, x = 2.6, 0.2, 4.55
    for k, (head, big, unit, body) in enumerate(streams):
        box(s, x, yb, w, hb)
        text(s, x + 0.18, yb + 0.15, w - 0.3, 0.3, f"({k + 1}) {head}", size=13, bold=True,
             color=CYAN)
        text(s, x + 0.18, yb + 0.45, w - 0.3, 0.5,
             [[(big, {"size": 24, "bold": True, "color": AMBER}),
               (unit, {"size": 13, "color": GRAY})]])
        text(s, x + 0.18, yb + 1.0, w - 0.3, 1.0, body, size=13, color=WHITE)
        x += w + gap
    notes(s, "Here is how we stand apart from every player in the market. Bike-mounted systems "
             "like RiderDome require professional wiring and don't know where the rider is "
             "looking. Full AR helmets like Aegis Rider cost over $1,100 and face sizing and "
             "certification bottlenecks. Add-on HUDs like EyeLights simply mirror distracting "
             "phone maps with zero AI or radar. Sightline AI is the only solution delivering "
             "360-degree camera and radar fusion, gaze-filtered alerting, and 10-second helmet "
             "portability at a $43 hardware cost. That unlocks a powerful business model: we "
             "provide pods at $0 upfront to commercial delivery fleets and insurers for $19 per "
             "rider per month, cutting accident claims while turning every courier into a road "
             "sensor—then license anonymized Near-Miss Heatmaps to cities so planners can fix "
             "dangerous intersections before fatal crashes happen.")


def slide_demo(prs):
    s = prs.slides.add_slide(prs.slide_layouts[6])
    chrome(s, 6, "4. Demo: How Sightline AI Works in Real Traffic",
           "Buying 1.5–2 seconds of reaction time while keeping the rider in full control",
           "4:45 – 6:00")
    picture(s, ASSETS / "demo_panels.png", 0.6, 1.5, w=12.15)
    cards = [
        ("0:00–0:25", "Gaze-Aware Suppression", GRAY,
         [("Car merges left; rider turns head left (", {}), ("Yaw -32°", {"bold": True}),
          ("). AI tracks trajectory (", {}), ("TTC 2.1s", {"bold": True}),
          (") but keeps brow combiner & audio OFF because rider has visual lock.", {})]),
        ("0:25–0:55", "Unseen Blind-Spot & Intersection Warning", AMBER,
         [("Rider looks ahead while a van speeds into the right blind spot and cross-traffic "
           "approaches a blind corner. Spatial audio chimes + brow glass projects a single "
           "directional chevron (", {}),
          ("TTC 1.6s", {"bold": True, "color": AMBER}),
          (")—rider brakes smoothly in full control.", {})]),
        ("0:55–1:15", "B2B Fleet & City Heatmap", CYAN,
         [("Anonymized near-miss event auto-uploads via BLE to the cloud, pinning severity "
           "score and intersection risk index on the live map.", {})]),
    ]
    w, gap = 3.9, 0.225
    for i, (t, head, col, body) in enumerate(cards):
        x = 0.6 + i * (w + gap)
        box(s, x, 4.95, w, 1.95)
        text(s, x + 0.2, 5.07, w - 0.4, 0.28, t, size=12, bold=True, color=col)
        text(s, x + 0.2, 5.33, w - 0.4, 0.32, head, size=13, bold=True)
        text(s, x + 0.2, 5.68, w - 0.4, 1.2, [body], size=13, color=GRAY)
    notes(s, "Let's walk through how Sightline works in real traffic. In the first scenario, a "
             "car merges from the left. Our camera flags the trajectory, but the helmet's IMU "
             "sees the rider's head already turned 32 degrees left—so the brow glass stays dark "
             "and audio stays silent. Now watch what happens next: the rider looks straight "
             "ahead while a van speeds into their right blind spot, and cross-traffic approaches "
             "a blind intersection behind a parked truck. Within 25 milliseconds, spatial audio "
             "chimes from the exact threat direction and the transparent brow combiner projects "
             "a single directional chevron—buying the rider 1.6 seconds to brake smoothly in "
             "full control, without risky auto-braking on two wheels. Finally, that anonymized "
             "near-miss logs automatically to our cloud portal, updating the fleet safety score "
             "and municipal Near-Miss Heatmap.")


def slide_roadmap(prs):
    s = prs.slides.add_slide(prs.slide_layouts[6])
    chrome(s, 7, "5. Roadmap: 12-Month Execution Plan",
           "From Edge-NPU bench prototype to paid fleet SaaS and helmet OEM licensing",
           "6:00 – 7:00")
    quarters = [
        ("Q1", "Months 1–3", "Prototype & Dataset Calibration", CYAN,
         "Assemble STM32N6 + 60GHz radar + IMU + brow-combiner dev kit; train quantized "
         "models on 500 hrs of urban scooter data.", "< 2% false positives"),
        ("Q2", "Months 4–6", "Closed Courier Pilot", CYAN,
         "Deploy 150 pods with a local last-mile delivery fleet to validate 10-hr battery "
         "life, gaze-suppression accuracy, and near-miss reduction.", "150 pods in the field"),
        ("Q3", "Months 7–9", "V1 Hardware & Fleet SaaS", AMBER,
         "Finalize IP65 <55g enclosure and BLE companion app; convert pilot into paid "
         "B2B contracts and launch B2C pre-orders.", "$19/rider/mo revenue"),
        ("Q4", "Months 10–12", "City Portal & OEM Licensing", AMBER,
         "Launch Near-Miss Heatmap API for municipalities/insurers and initiate licensing "
         "with major helmet manufacturers.", "Heatmap API + OEM deals"),
    ]
    w, gap = 2.9, 0.183
    # timeline connector
    line = s.shapes.add_connector(1, Inches(0.6 + w / 2), Inches(1.95),
                                  Inches(0.6 + 3 * (w + gap) + w / 2), Inches(1.95))
    line.line.color.rgb = rgb(BORDER)
    line.line.width = Pt(2.5)
    for i, (q, months, head, col, body, kpi) in enumerate(quarters):
        x = 0.6 + i * (w + gap)
        num_badge(s, x + w / 2 - 0.36, 1.59, 0.72, q, fill=col, size=18)
        box(s, x, 2.55, w, 4.35)
        text(s, x + 0.22, 2.72, w - 0.44, 0.3, months.upper(), size=12, bold=True, color=col)
        text(s, x + 0.22, 3.02, w - 0.44, 0.75, head, size=17, bold=True)
        text(s, x + 0.22, 3.85, w - 0.44, 1.9, body, size=15, color=GRAY)
        text(s, x + 0.22, 5.85, w - 0.44, 0.28, "EXIT MILESTONE", size=11, bold=True,
             color=GRAY)
        box(s, x + 0.22, 6.2, w - 0.44, 0.48, fill=BG, line=col, radius=0.2)
        text(s, x + 0.22, 6.2, w - 0.44, 0.48, kpi, size=13, bold=True, color=col,
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    notes(s, "Here is our 12-month roadmap from prototype to commercial revenue. Over the next "
             "three months, we will assemble our dev-kit prototype and train our quantized "
             "IMU-stabilized models on 500 hours of real urban scooter footage to push false "
             "positives below 2%. In Q2, we deploy 150 units in a closed pilot with a local "
             "urban delivery fleet to validate daily battery endurance and quantify near-miss "
             "reduction. In Q3, we finalize our weatherproof IP65 enclosure under 55 grams, "
             "convert our pilot fleet into paid $19-per-rider SaaS contracts, and open prosumer "
             "orders. By Q4, we launch our municipal Near-Miss Heatmap API for cities and "
             "insurers while opening licensing partnerships with major helmet manufacturers. "
             "Thank you—we're ready for your questions.")


def slide_appendix(prs):
    s = prs.slides.add_slide(prs.slide_layouts[6])
    chrome(s, 8, "Appendix: Technical & Safety Deep-Dive (Q&A Reference)",
           "Backup slide for the 3-minute Q&A", "Q&A  ·  3:00")
    qa = [
        ("Why a brow-mounted combiner instead of projecting onto the visor glass?", AMBER,
         "Avoids curved-visor optical distortion, 400ms eye-refocus lag, and ruining $30 "
         "replaceable scratched shields."),
        ("Why doesn't Sightline brake the bike automatically?", RED,
         "Auto-braking on two wheels mid-turn or on wet paint throws the rider off balance; "
         "buying 1.5–2s of reaction time keeps the rider in control and avoids vehicle-wiring "
         "liability."),
        ("Why a sub-1W Edge NPU instead of a mobile GPU?", CYAN,
         "GPUs pull 10–25W and require heavy batteries; STM32N6 runs <25ms safety reflexes at "
         "<0.5W while offloading heavy tasks to the rider's phone."),
        ("Does clipping onto a helmet affect DOT/ECE safety certs?", AMBER,
         "No—uses a low-profile breakaway mount outside the impact zone, just like GoPro and "
         "Cardo intercom mounts."),
    ]
    w, h, gx, gy = 5.975, 2.5, 0.2, 0.2
    for i, (q, col, a) in enumerate(qa):
        x = 0.6 + (i % 2) * (w + gx)
        y = 1.6 + (i // 2) * (h + gy)
        box(s, x, y, w, h)
        num_badge(s, x + 0.25, y + 0.25, 0.55, f"Q{i + 1}", fill=col, size=14)
        text(s, x + 1.0, y + 0.22, w - 1.25, 0.8, q, size=16, bold=True)
        text(s, x + 1.0, y + 1.1, w - 1.25, 1.3, a, size=14, color=GRAY)
    notes(s, "Backup slide for Q&A — not presented in the 7-minute run.\n\n"
             "Q1: Why a brow-mounted combiner instead of projecting onto the visor glass? "
             "It avoids curved-visor optical distortion, roughly 400 milliseconds of eye-refocus "
             "lag, and ruining thirty-dollar replaceable shields once they scratch.\n\n"
             "Q2: Why doesn't Sightline brake the bike automatically? Auto-braking on two "
             "wheels mid-turn or on wet paint throws the rider off balance. Buying one and a "
             "half to two seconds of reaction time keeps the rider in control and avoids "
             "vehicle-wiring liability.\n\n"
             "Q3: Why a sub-1-watt Edge NPU instead of a mobile GPU? GPUs pull 10 to 25 watts "
             "and need heavy batteries. The STM32N6 runs our sub-25-millisecond safety reflexes "
             "at under half a watt, while heavy tasks offload to the rider's phone.\n\n"
             "Q4: Does clipping onto a helmet affect DOT or ECE safety certification? No. We "
             "use a low-profile breakaway mount outside the impact zone, just like GoPro and "
             "Cardo intercom mounts.")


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
    draw_challenge_map()
    draw_ai_pipeline()
    draw_demo_panels()
    print("Building deck…")
    build_deck()


if __name__ == "__main__":
    main()
