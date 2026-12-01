#!/usr/bin/env python3
"""Build the Sightline AI investor pitch deck (light theme).

Follows the 7-min + 3-min Q&A framework: Challenge, Solution, Competition & UVP,
Demo, Roadmap, plus a Q&A backup slide. Slides are visual-first; the full spoken
script lives in each slide's speaker notes.

Step 1 renders the schematic diagrams into ./assets with matplotlib (300 DPI).
Step 2 assembles a 16:9 (13.333" x 7.5") deck with python-pptx, using the
photoreal concept renders in ./assets/photos made by generate_images.py.
Labels, arrows and sensor zones are drawn here, never baked into the AI images.

Usage:  python3 build_deck.py
Output: ./assets/*.png and ./Sightline_AI_Pitch.pptx
"""

from pathlib import Path

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt  # noqa: E402
import numpy as np  # noqa: E402
from matplotlib.patches import Circle, FancyArrowPatch, FancyBboxPatch, Wedge  # noqa: E402
from PIL import Image, ImageDraw  # noqa: E402
from pptx import Presentation  # noqa: E402
from pptx.dml.color import RGBColor  # noqa: E402
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE  # noqa: E402
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN  # noqa: E402
from pptx.util import Inches, Pt  # noqa: E402

ROOT = Path(__file__).resolve().parent
ASSETS = ROOT / "assets"
PHOTOS = ASSETS / "photos"          # AI concept renders from generate_images.py
PROCESSED = ASSETS / "processed"    # cropped / faded / annotated versions placed on slides
OUTPUT = ROOT / "Sightline_AI_Pitch.pptx"

# ---------------------------------------------------------------- palette --
BG = "#F8FAFC"        # page background (slate-50)
CARD = "#FFFFFF"      # card fill
SOFT = "#F1F5F9"      # tinted panel fill
BORDER = "#E2E8F0"    # card border
INK = "#0F172A"       # primary text (deep slate)
MUTED = "#475569"     # secondary text
FAINT = "#94A3B8"     # captions / inactive
AMBER = "#D97706"     # safety accent (darkened for contrast on white)
AMBER_HI = "#F59E0B"  # glow / fills
RED = "#DC2626"       # alert accent
CYAN = "#0284C7"      # tech accent (camera)
WHITE = "#FFFFFF"

FONT = "Calibri"
DPI = 300
SLIDE_W, SLIDE_H = 13.333, 7.5

plt.rcParams.update({"font.family": "DejaVu Sans", "text.color": INK})


# ===================================================== diagram helpers =====
def new_canvas(w, h, xlim, ylim):
    fig, ax = plt.subplots(figsize=(w, h))
    fig.subplots_adjust(0, 0, 1, 1)
    ax.set_xlim(*xlim)
    ax.set_ylim(*ylim)
    ax.set_aspect("equal")
    ax.axis("off")
    return fig, ax


def save(fig, path):
    fig.savefig(path, dpi=DPI, transparent=True)
    plt.close(fig)
    print(f"  wrote {path.relative_to(ROOT)}")


def glow_dot(ax, x, y, r, color, z=10):
    for k, a in ((4.0, 0.06), (2.8, 0.10), (1.8, 0.18)):
        ax.add_patch(Circle((x, y), r * k, color=color, alpha=a, lw=0, zorder=z))
    ax.add_patch(Circle((x, y), r, color=color, lw=0, zorder=z + 1))


# ======================================================= diagram: coverage =
def draw_coverage_map():
    """Top-down coverage of the top-mounted pod: cameras, two radars, microphones."""
    fig, ax = new_canvas(4.4, 3.9, (-5.4, 5.4), (-4.8, 4.8))
    # microphones: hearing zone, around corners
    ax.add_patch(Circle((0, 0), 4.55, fc=FAINT, alpha=0.07, ec=FAINT, lw=1.4,
                        ls=(0, (4, 4)), zorder=1))
    # 360° camera ring
    ax.add_patch(Circle((0, 0), 3.25, fc=CYAN, alpha=0.10, ec=CYAN, lw=1.6, zorder=2))
    # front + rear radar beams (~140° each)
    for c in (90, 270):
        ax.add_patch(Wedge((0, 0), 4.1, c - 70, c + 70, fc=AMBER_HI, alpha=0.22,
                           ec=AMBER, lw=1.4, zorder=3))
    # motorcycle + rider, top-down, facing up
    ax.add_patch(FancyBboxPatch((-0.2, -1.25), 0.4, 2.5, boxstyle="round,pad=0,rounding_size=0.2",
                                fc=INK, ec="none", zorder=6))
    ax.plot([-0.75, 0.75], [0.85, 0.85], color=INK, lw=4, solid_capstyle="round", zorder=6)
    ax.add_patch(Circle((0, 0.05), 0.5, fc=WHITE, ec=INK, lw=2, zorder=7))
    ax.add_patch(FancyBboxPatch((-0.13, -0.22), 0.26, 0.55, boxstyle="round,pad=0,rounding_size=0.1",
                                fc=INK, ec=AMBER, lw=1.5, zorder=8))
    ax.text(0, 4.35, "FRONT", color=MUTED, fontsize=8.5, fontweight="bold", ha="center",
            va="center", zorder=9)
    ax.text(0, -4.35, "REAR", color=MUTED, fontsize=8.5, fontweight="bold", ha="center",
            va="center", zorder=9)
    save(fig, ASSETS / "coverage_map.png")


# ===================================================== diagram: positioning =
def draw_positioning_map():
    """Competitive positioning: portability/cost (x) vs. rider intelligence (y)."""
    fig, ax = new_canvas(8, 5.6, (-0.9, 10.4), (-1.05, 6.85))
    ax.add_patch(FancyBboxPatch((5.2, 3.2), 4.9, 3.35, boxstyle="round,pad=0,rounding_size=0.25",
                                fc=AMBER_HI, alpha=0.10, ec=AMBER, lw=1.2, ls=(0, (4, 4)),
                                zorder=1))
    ax.text(9.95, 6.35, "SWEET SPOT", color=AMBER, fontsize=10, fontweight="bold",
            ha="right", va="top")
    for xy, xyt in (((0, 0), (10.1, 0)), ((0, 0), (0, 6.6))):
        ax.add_patch(FancyArrowPatch(xy, xyt, arrowstyle="-|>,head_length=8,head_width=5",
                                     color=FAINT, lw=1.6, zorder=2))
    ax.text(10.1, -0.42, "Fits any helmet · low cost  →", color=INK, fontsize=12,
            fontweight="bold", ha="right", va="center")
    ax.text(0.05, -0.42, "Wired to bike · $1,000+", color=MUTED, fontsize=10, ha="left",
            va="center")
    ax.text(-0.42, 6.6, "360° sensing + gaze-aware AI  →", color=INK, fontsize=12,
            fontweight="bold", ha="right", va="top", rotation=90)
    ax.text(-0.42, 0.05, "Single sensor, no AI", color=MUTED, fontsize=10, ha="left",
            va="bottom", rotation=90)
    rivals = [
        (1.1, 2.0, "OEM Radar", "Bosch / Garmin · factory bikes"),
        (2.0, 3.9, "Full AR Helmets", "Aegis Rider · $1,100+"),
        (3.9, 2.75, "Bike Fleet ARAS", "RiderDome · wired, camera only"),
        (6.6, 0.95, "Add-On HUDs", "EyeLights · mirrors phone maps"),
    ]
    for x, y, name, sub in rivals:
        ax.add_patch(Circle((x, y), 0.2, fc=WHITE, ec=FAINT, lw=2, zorder=5))
        ax.text(x + 0.38, y + 0.12, name, color=INK, fontsize=12, fontweight="bold",
                ha="left", va="bottom", zorder=6)
        ax.text(x + 0.38, y + 0.06, sub, color=MUTED, fontsize=9.5, ha="left", va="top",
                zorder=6)
    glow_dot(ax, 8.05, 5.2, 0.24, AMBER_HI, z=7)
    ax.text(8.05, 4.62, "SIGHTLINE AI", color=AMBER, fontsize=14, fontweight="bold",
            ha="center", va="top", zorder=8)
    ax.text(8.05, 4.2, "Clip-on · 360° cams + 2 radars · gaze filter", color=INK,
            fontsize=9.5, ha="center", va="top", zorder=8)
    save(fig, ASSETS / "positioning_map.png")


# ============================================ diagram: aerial scene overlay =
def annotate_aerial():
    """Overlay the helmet's sensor zones and the threat path on the aerial render."""
    src = PHOTOS / "aerial_scene.png"
    if not src.exists():
        return None
    im = Image.open(src).convert("RGB")
    w, h = im.size
    a = AERIAL
    fig, ax = plt.subplots(figsize=(w / 200, h / 200))
    fig.subplots_adjust(0, 0, 1, 1)
    ax.imshow(im, extent=(0, w, h, 0))
    ax.set_xlim(0, w)
    ax.set_ylim(h, 0)
    ax.axis("off")
    rx, ry = a["rider"]
    ax.add_patch(Circle((rx, ry), a["cam_r"], fc=CYAN, alpha=0.16, ec=CYAN, lw=2))
    for c in (a["heading"], a["heading"] + 180):
        ax.add_patch(Wedge((rx, ry), a["radar_r"], c - 70, c + 70, fc=AMBER_HI, alpha=0.20,
                           ec=AMBER_HI, lw=2))
    cx, cy = a["car"]
    ax.add_patch(Circle((cx, cy), a["car_r"], fc="none", ec=RED, lw=4))
    ax.add_patch(FancyArrowPatch(a["car_path"][0], a["car_path"][1],
                                 arrowstyle="-|>,head_length=14,head_width=9",
                                 color=RED, lw=4, zorder=5))
    ax.plot([rx, cx], [ry, cy], color=RED, lw=2.5, ls=(0, (5, 4)), zorder=4)
    out = PROCESSED / "aerial_annotated.png"
    PROCESSED.mkdir(parents=True, exist_ok=True)
    fig.savefig(out, dpi=200)
    plt.close(fig)
    print(f"  wrote {out.relative_to(ROOT)}")
    return out


# Pixel positions in aerial_scene.png (1536x1024), set after inspecting the render.
AERIAL = {
    "rider": (752, 845), "heading": 90, "cam_r": 165, "radar_r": 260,
    "car": (914, 440), "car_r": 190, "car_path": ((760, 452), (540, 452)),
}


# ===================================================== pptx helpers ========
def rgb(hex_str):
    return RGBColor.from_string(hex_str.lstrip("#"))


def set_bg(slide, color=BG):
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = rgb(color)


def box(slide, x, y, w, h, fill=CARD, line=BORDER, radius=0.06, line_w=1.0,
        shape=MSO_SHAPE.ROUNDED_RECTANGLE):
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
    return shp


def text(slide, x, y, w, h, paras, size=14, color=INK, bold=False, align=PP_ALIGN.LEFT,
         anchor=MSO_ANCHOR.TOP, space_after=0, line_spacing=None, name=None):
    """paras: str | list of paragraphs; each paragraph is str or list of runs.
    A run is str or (text, {size,color,bold,italic}) tuple."""
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    if name:
        tb.name = name
    tf = tb.text_frame
    tf.word_wrap = True
    tf.auto_size = None
    for side in ("left", "right", "top", "bottom"):
        setattr(tf, f"margin_{side}", 0)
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


def pill(slide, x, y, w, h, label, fg=AMBER, fill=None, size=12, bold=True, line=True):
    shp = box(slide, x, y, w, h, fill=fill, line=fg if line else None, radius=0.5, line_w=1.25)
    tf = shp.text_frame
    tf.margin_left = tf.margin_right = Inches(0.1)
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
    r.font.color.rgb = rgb(fg if fill is None or fill in (CARD, BG, SOFT) else WHITE)
    return shp


def num_badge(slide, x, y, d, label, fg=WHITE, fill=AMBER, size=14, line=None):
    shp = box(slide, x, y, d, d, fill=fill, line=line, shape=MSO_SHAPE.OVAL, line_w=1.25)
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


def leader(slide, x1, y1, x2, y2, color=FAINT, width=1.25):
    ln = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x1), Inches(y1),
                                    Inches(x2), Inches(y2))
    ln.line.color.rgb = rgb(color)
    ln.line.width = Pt(width)
    return ln


def dot(slide, cx, cy, d, color):
    return box(slide, cx - d / 2, cy - d / 2, d, d, fill=color, line=WHITE, line_w=1.5,
               shape=MSO_SHAPE.OVAL)


def photo_fit(name, w_in, h_in, focus=(0.5, 0.5), fade_left=0.0, radius_in=0.0, ppi=220,
              src=None):
    """Cover-crop an image to exactly w_in x h_in; returns the processed path (or None).

    focus     -- (x, y) fraction of the source kept centred when cropping
    fade_left -- fraction of the width over which the left edge fades to transparent
    radius_in -- rounded-corner radius in inches
    """
    src = Path(src) if src else PHOTOS / f"{name}.png"
    if not src.exists():
        return None
    im = Image.open(src).convert("RGB")
    tw, th = int(w_in * ppi), int(h_in * ppi)
    scale = max(tw / im.width, th / im.height)
    im = im.resize((round(im.width * scale), round(im.height * scale)), Image.LANCZOS)
    cx = min(max(focus[0] * im.width - tw / 2, 0), im.width - tw)
    cy = min(max(focus[1] * im.height - th / 2, 0), im.height - th)
    im = im.crop((int(cx), int(cy), int(cx) + tw, int(cy) + th)).convert("RGBA")
    alpha = np.full((th, tw), 255.0)
    if fade_left:
        n = int(tw * fade_left)
        alpha[:, :n] *= (np.linspace(0, 1, n) ** 1.6)[None, :]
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


def picture(slide, path, x, y, w=None, h=None, alt=None):
    kw = {}
    if w:
        kw["width"] = Inches(w)
    if h:
        kw["height"] = Inches(h)
    pic = slide.shapes.add_picture(str(path), Inches(x), Inches(y), **kw)
    if alt:
        pic._element.nvPicPr.cNvPr.set("descr", alt)
    return pic


def photo(slide, name, x, y, w, h, alt, focus=(0.5, 0.5), radius=0.12, render_tag=True,
          src=None, fade_left=0.0):
    """Place a cropped concept render; returns False if the render is missing."""
    path = photo_fit(name, w, h, focus=focus, radius_in=radius, src=src, fade_left=fade_left)
    if not path:
        box(slide, x, y, w, h, fill=SOFT, line=BORDER, radius=0.04)
        text(slide, x, y, w, h, f"[{name}.png missing — run generate_images.py]",
             size=13, color=FAINT, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
        return False
    picture(slide, path, x, y, w=w, h=h, alt=alt)
    if render_tag:
        pill(slide, x + w - 1.42, y + h - 0.4, 1.3, 0.28, "CONCEPT RENDER", fg=MUTED,
             fill=WHITE, size=9, line=False)
    return True


# ===================================================== deck furniture ======
STEPS = ["Challenge", "Solution", "Competition", "Demo", "Roadmap"]


def tracker(slide, current):
    """Five-step framework tracker, top right; the current step is filled amber."""
    d, gap = 0.36, 0.2
    x0 = 12.75 - 5 * d - 4 * gap
    for i in range(5):
        x = x0 + i * (d + gap)
        if i + 1 < current:
            num_badge(slide, x, 0.42, d, str(i + 1), fg=MUTED, fill=BORDER, size=12)
        elif i + 1 == current:
            num_badge(slide, x, 0.42, d, str(i + 1), fg=WHITE, fill=AMBER, size=12)
        else:
            num_badge(slide, x, 0.42, d, str(i + 1), fg=FAINT, fill=WHITE, size=12,
                      line=BORDER)


def chrome(slide, step, headline, marker=None):
    """Section marker + one-message headline + framework tracker + footer."""
    if step:
        tracker(slide, step)
        marker = marker or f"{step}  ·  {STEPS[step - 1].upper()}"
    text(slide, 0.6, 0.42, 7.5, 0.34, marker, size=13, bold=True, color=AMBER)
    text(slide, 0.6, 0.78, 11.0, 0.7, headline, size=30, bold=True, name="Title")
    text(slide, 0.6, 7.08, 6, 0.25,
         [[("SIGHTLINE AI", {"bold": True, "color": AMBER}),
           ("   ·   Investor Pitch 2026", {})]], size=10, color=FAINT)


def new_slide(prs):
    s = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(s)
    return s


def notes(slide, key):
    t, script = NOTES[key]
    slide.notes_slide.notes_text_frame.text = f"[{t}]\n\n{script}"


# ====================================================== speaker script =====
NOTES = {
    "title": ("0:00 – 0:20",
              "Every day, millions of urban riders and delivery couriers share chaotic "
              "streets with zero active collision protection. Modern cars have radar, "
              "cameras, and blind-spot alerts—riders have nothing. We're Sightline AI, and "
              "this is our device: a small AI sensor pod that clips onto the top of any "
              "helmet and warns riders about the danger they haven't seen—before impact."),
    "challenge": ("0:20 – 1:20",
                  "Let's look at the scale of this problem. Vulnerable road users—"
                  "motorcyclists, e-bike commuters, and urban delivery couriers—account for "
                  "nearly 30% of global road fatalities, facing up to 28 times higher "
                  "fatality risk per kilometer than car drivers. In dense cities, over 70% of "
                  "collisions happen in blind spots, at occluded intersections, or from "
                  "sudden car door openings, where a rider has less than 1.5 seconds to "
                  "react. Meanwhile, the last-mile delivery economy has put millions of "
                  "full-time couriers on two wheels—yet over 95% ride with zero active "
                  "safety technology. Existing retrofits cost over $600 and need vehicle "
                  "wiring, smart helmets get stuck in years of certification, and cities "
                  "only learn an intersection is dangerous after someone gets hurt."),
    "device": ("1:20 – 2:00",
               "Here's the device. It clips onto the top of any helmet a rider already "
               "owns—like an action camera—so there's no new helmet to certify and no sizes "
               "to stock. From the top, nothing blocks its view. At the front and back are "
               "two ultra-wide fisheye cameras that together see a full 360 degrees. Under "
               "each lens is a radar that measures exact distance and closing speed, in "
               "front and behind, even at night or in rain. Four microphones hear horns, "
               "sirens and engines—even around corners. And a motion sensor tracks exactly "
               "where the rider is looking."),
    "inside": ("2:00 – 2:30",
               "And it's buildable today. Inside are proven, off-the-shelf parts: two "
               "camera modules, two 60-gigahertz radar chips, a low-power AI processor with "
               "the motion sensor and microphones, and a battery for six to eight hours of "
               "riding. All in about 75 grams, for roughly 80 dollars in parts."),
    "ai": ("2:30 – 3:30",
           "Here is what our AI sees. Like a Tesla's display, it builds a live 3D map of the "
           "street around the rider: every car, van, cyclist and pedestrian—where they are, "
           "how fast they're moving, and what they're about to do. But a rider can't watch a "
           "screen. So we filter everything through one question: has the rider already "
           "seen it? If their head is already turned toward the threat, Sightline stays "
           "silent—no alert fatigue. If not, within 25 milliseconds the rider hears a chime "
           "from the threat's direction and sees a single amber arrow on a small transparent "
           "glass inside the helmet's brow. It sees like a Tesla—but talks like a co-pilot."),
    "competition": ("3:30 – 4:40",
                    "Here's how we stand apart. Bike-mounted systems like RiderDome need "
                    "professional wiring and don't know where the rider is looking. Full AR "
                    "helmets like Aegis Rider cost over $1,100 and face sizing and "
                    "certification bottlenecks. Add-on HUDs like EyeLights mirror phone maps "
                    "with no AI or radar. And factory radar from Bosch or Garmin only comes "
                    "on expensive new motorcycles. Sightline is the only solution combining "
                    "360-degree vision, front and rear radar, and gaze-aware alerts in a "
                    "clip-on for any helmet. That unlocks our business model: fleets and "
                    "insurers get pods at zero upfront cost for 19 dollars per rider per "
                    "month, cutting accident claims; prosumers buy the 249-dollar edition; and "
                    "cities license our anonymized near-miss heatmaps to fix dangerous "
                    "intersections before fatal crashes happen."),
    "demo": ("4:40 – 6:00",
             "Let's see it in action. A rider approaches an intersection on a green light—"
             "everything looks normal. On the left is exactly what the rider sees. On the "
             "right is what's really happening: from the right, a car is speeding toward its "
             "red light and is about to cross. The rider is looking straight ahead and hasn't "
             "seen it. But Sightline has: the front radar and camera picked up the car, the "
             "AI predicted it will run the red, and calculated 1.6 seconds to collision. "
             "Because the rider isn't looking right, within 25 milliseconds a chime sounds "
             "from the right and an amber arrow appears just above the rider's line of sight, "
             "pointing at the car. The rider brakes and stops in time—in full control, with "
             "no risky auto-braking on two wheels. And that near-miss is logged anonymously "
             "to our city heatmap, flagging this intersection as dangerous."),
    "roadmap": ("6:00 – 7:00",
                "Here is our 12-month roadmap. In the first three months, we assemble our "
                "dev-kit prototype—two cameras, two radars, microphones and our AI chip—and "
                "train our models on 500 hours of real urban riding to push false alerts "
                "below 2%. In Q2, we deploy 150 pods in a closed pilot with a local delivery "
                "fleet to validate battery life, gaze accuracy and near-miss reduction. In "
                "Q3, we finalize our weatherproof, roughly 75-gram enclosure, convert the "
                "pilot into paid 19-dollar-per-rider contracts, and open prosumer pre-orders. "
                "By Q4, we launch our near-miss heatmap API for cities and insurers and start "
                "licensing talks with major helmet makers. Thank you—we're ready for your "
                "questions."),
    "appendix": ("Q&A backup — not presented in the 7-minute run",
                 "Q: Why a brow combiner instead of the visor? It avoids curved-visor "
                 "distortion, eye-refocus lag of around 400 milliseconds, and ruining "
                 "thirty-dollar replaceable shields.\n\n"
                 "Q: Why not brake the bike automatically? Auto-braking mid-turn or on wet "
                 "paint throws a rider off balance. Giving 1.5 to 2 seconds of warning keeps "
                 "the rider in control and avoids vehicle-wiring liability.\n\n"
                 "Q: Why an edge chip, not the cloud or a GPU? Reflexes must fire in under 25 "
                 "milliseconds with no dependence on signal. A 1 to 2 watt vision chip runs on "
                 "a helmet battery; a GPU needs 10 to 25 watts.\n\n"
                 "Q: Why two radars? One radar sees about 140 degrees. Front and rear radars "
                 "cover both directions crashes come from; the 360-degree cameras and the "
                 "rider's own side vision cover the small gaps beside the rider.\n\n"
                 "Q: Does clipping on affect DOT or ECE certification? No. It uses a "
                 "low-profile breakaway mount, like GoPro and intercom mounts.\n\n"
                 "Q: Is 6 to 8 hours enough for a courier shift? For most shifts, yes; the "
                 "pod tops up from a phone power bank during breaks, and a swappable battery "
                 "is on the roadmap."),
}


# ======================================================== slides ===========
def slide_title(prs):
    s = new_slide(prs)
    ok = photo(s, "hero_device", SLIDE_W - 8.4, 0, 8.4, 7.5,
               "Concept render: Sightline AI sensor pod mounted on top of a helmet",
               focus=(0.62, 0.5), radius=0, render_tag=False, fade_left=0.22)
    if ok:
        text(s, 10.2, 7.08, 2.55, 0.25, "CONCEPT RENDER", size=10, bold=True, color=FAINT,
             align=PP_ALIGN.RIGHT)
    pill(s, 0.7, 1.45, 2.6, 0.38, "SEED PITCH  ·  2026", fg=CYAN, size=12)
    text(s, 0.7, 2.1, 6.0, 1.1, "SIGHTLINE AI", size=60, bold=True, name="Title")
    text(s, 0.7, 3.25, 5.0, 1.2, "Edge-AI collision warning that clips onto any helmet",
         size=26, color=INK, line_spacing=1.05)
    pill(s, 0.7, 4.75, 5.1, 0.5, "Sense the street. Filter the noise. Focus only what matters.",
         fg=AMBER, fill=WHITE, size=14)
    text(s, 0.7, 6.95, 6.5, 0.3,
         "Two-Wheeler Active Safety  |  Fleet & Urban Mobility Intelligence",
         size=13, color=MUTED)
    notes(s, "title")


def slide_challenge(prs):
    s = new_slide(prs)
    chrome(s, 1, "Riders get less than 1.5 seconds — and zero protection")
    photo(s, "street_day", 0.6, 1.65, 12.15, 3.05,
          "Concept render: delivery couriers on scooters in busy daytime traffic",
          focus=(0.5, 0.3))
    stats = [
        ("28x", RED, "higher fatality risk per km than car occupants"),
        ("< 1.5s", AMBER, "to react to blind-spot merges and hidden intersections"),
        ("95%+", CYAN, "of scooters, e-bikes & couriers ride with no active safety"),
    ]
    for i, (big, col, label) in enumerate(stats):
        x = 0.6 + i * 4.125
        text(s, x, 4.95, 3.9, 1.0, big, size=60, bold=True, color=col)
        text(s, x, 5.95, 3.6, 0.8, label, size=17, color=MUTED)
    notes(s, "challenge")


def slide_device(prs):
    s = new_slide(prs)
    chrome(s, 2, "One pod on top. Eyes and ears all around.")
    x0, y0, w, h = 0.6, 1.65, 7.6, 5.07
    box(s, x0, y0, w, h, fill=WHITE, line=BORDER, radius=0.03)
    photo(s, "device_views", x0, y0, w, h,
          "Concept render: the Sightline pod from the front, back, side and top",
          radius=0.06, render_tag=False)
    views = [  # (label, what it does) placed in each quadrant of the 2x2 render
        ("FRONT", "Camera + radar ahead"), ("BACK", "Camera + radar behind"),
        ("SIDE", "4 mics · breakaway clip"), ("TOP", "~75g · fits any helmet"),
    ]
    for i, (lab, sub) in enumerate(views):
        qx = x0 + (i % 2) * w / 2 + 0.18
        # top row: label above the device; bottom row: label below it
        qy = y0 + 0.1 if i < 2 else y0 + h - 0.56 - 0.12
        box(s, qx, qy, 2.45, 0.56, fill=WHITE, line=BORDER, radius=0.25)
        text(s, qx + 0.16, qy + 0.06, 2.2, 0.25, lab, size=11, bold=True, color=AMBER)
        text(s, qx + 0.16, qy + 0.27, 2.2, 0.25, sub, size=12, color=INK)
    # coverage diagram + legend
    text(s, 8.6, 1.65, 4.15, 0.3, "WHAT IT COVERS (TOP VIEW)", size=12, bold=True, color=MUTED)
    picture(s, ASSETS / "coverage_map.png", 8.85, 1.95, w=3.6,
            alt="Top-down coverage: 360° cameras, front and rear radar, microphones")
    legend = [
        (CYAN, "2 fisheye cameras", "360° vision"),
        (AMBER, "2 radars", "distance & speed, front + rear"),
        (FAINT, "4 microphones", "hears around corners"),
        (INK, "Motion sensor", "knows where you look"),
    ]
    for i, (col, head, sub) in enumerate(legend):
        y = 5.2 + i * 0.42
        dot(s, 8.75, y + 0.15, 0.2, col)
        text(s, 9.0, y, 3.8, 0.32, [[(head, {"bold": True}), ("  " + sub, {"color": MUTED})]],
             size=14)
    notes(s, "device")


# Vertical centre (as a fraction of image height) of each layer in exploded_view.png,
# set after inspecting the render; top → bottom.
EXPLODED = [
    (0.18, "Top shell", "amber status light"),
    (0.34, "Fisheye cameras", "front + back, 360° vision"),
    (0.48, "60GHz radars", "front + rear distance & speed"),
    (0.63, "AI board", "edge AI chip · motion sensor · 4 mics"),
    (0.745, "Battery", "6–8 hours of riding"),
    (0.865, "Breakaway clip", "fits any helmet"),
]


def slide_inside(prs):
    s = new_slide(prs)
    chrome(s, 2, "Built from proven parts — buildable today")
    ih = 5.25
    iw = ih * 2 / 3
    ix, iy = 1.2, 1.6
    box(s, ix, iy, iw, ih, fill=WHITE, line=BORDER, radius=0.04)
    photo(s, "exploded_view", ix, iy, iw, ih,
          "Concept render: exploded view of the Sightline pod's components",
          radius=0.06, render_tag=False)
    lx = ix + iw + 0.55
    for frac, head, sub in EXPLODED:
        y = iy + frac * ih
        leader(s, ix + iw - 0.35, y, lx - 0.1, y)
        dot(s, ix + iw - 0.35, y, 0.12, AMBER)
        text(s, lx, y - 0.3, 3.4, 0.32, head, size=16, bold=True)
        text(s, lx, y + 0.0, 3.4, 0.3, sub, size=13, color=MUTED)
    stats = [("~75g", "total weight"), ("~$80", "parts cost (BOM)"), ("6–8h", "battery life")]
    for i, (big, lab) in enumerate(stats):
        y = 1.75 + i * 1.75
        box(s, 9.55, y, 3.2, 1.5, fill=WHITE, line=BORDER)
        text(s, 9.8, y + 0.15, 2.8, 0.8, big, size=40, bold=True, color=AMBER)
        text(s, 9.8, y + 0.95, 2.8, 0.35, lab, size=15, color=MUTED)
    notes(s, "inside")


# Overlay tags on surround_view.png: (x frac, y frac, label, colour), set after inspection.
SURROUND_TAGS = [
    (0.76, 0.33, "Red-light runner · 1.6s", RED),
    (0.71, 0.73, "Van behind · 2.4s", AMBER),
    (0.17, 0.64, "Cyclist · tracked", MUTED),
]


def slide_ai(prs):
    s = new_slide(prs)
    chrome(s, 2, "It sees everything — but warns only about what you missed")
    iw, ih = 7.95, 5.3
    ix, iy = 0.6, 1.6
    ok = photo(s, "surround_view", ix, iy, iw, ih,
               "Concept render: 3D surround view of everything around the rider")
    if ok:
        pill(s, ix + 0.2, iy + 0.2, 2.6, 0.36, "WHAT THE AI SEES", fg=INK, fill=WHITE,
             size=12, line=False)
        for fx, fy, lab, col in SURROUND_TAGS:
            pill(s, ix + fx * iw - 1.2, iy + fy * ih - 0.18, 2.4, 0.36, lab, fg=col,
                 fill=WHITE, size=12)
    steps = [
        ("1", CYAN, "SENSE", "2 cameras · 2 radars · 4 mics"),
        ("2", CYAN, "UNDERSTAND", "Every car, bike & pedestrian — where, how fast, what next"),
        ("3", AMBER, "DECIDE", "Already looking? Silent.\nNot looking? Arrow + chime in < 25ms"),
    ]
    y = 1.6
    for num, col, head, body in steps:
        hgt = 1.66
        box(s, 8.85, y, 3.9, hgt, fill=WHITE, line=BORDER)
        num_badge(s, 9.05, y + 0.22, 0.46, num, fill=col, size=15)
        text(s, 9.7, y + 0.26, 2.9, 0.35, head, size=13, bold=True, color=col)
        text(s, 9.05, y + 0.8, 3.55, 0.8, body.split("\n"), size=15, color=INK)
        y += hgt + 0.16
    notes(s, "ai")


def slide_competition(prs):
    s = new_slide(prs)
    chrome(s, 3, "The only 360°, gaze-aware system that fits any helmet")
    picture(s, ASSETS / "positioning_map.png", 0.45, 1.65, w=7.4,
            alt="Positioning map: Sightline alone in the high-intelligence, any-helmet corner")
    box(s, 8.2, 1.7, 4.55, 1.9, fill=WHITE, line=AMBER, line_w=1.5)
    text(s, 8.45, 1.85, 4.1, 0.3, "OUR EDGE", size=12, bold=True, color=AMBER)
    text(s, 8.45, 2.15, 4.1, 1.35,
         "Gaze-filtered 360° collision prevention for riders — plus a live near-miss "
         "map for fleets and cities.", size=18, bold=True)
    text(s, 8.2, 3.85, 4.55, 0.3, "HOW WE MAKE MONEY", size=12, bold=True, color=MUTED)
    streams = [
        ("$19/mo", "per rider · fleets & insurers,\n$0 upfront hardware"),
        ("$249", "prosumer edition\nwith brow combiner"),
        ("Data", "near-miss heatmaps\nfor city agencies"),
    ]
    y = 4.2
    for big, label in streams:
        box(s, 8.2, y, 4.55, 0.82, fill=WHITE, line=BORDER)
        text(s, 8.4, y, 1.55, 0.82, big, size=22, bold=True, color=AMBER,
             anchor=MSO_ANCHOR.MIDDLE)
        text(s, 10.0, y, 2.65, 0.82, label.split("\n"), size=13, color=INK,
             anchor=MSO_ANCHOR.MIDDLE)
        y += 0.94
    notes(s, "competition")


# Position of the brow-HUD chevron in pov_alert.png (fractions), set after inspection.
POV_CHEVRON = (0.56, 0.36)


def slide_demo(prs):
    s = new_slide(prs)
    chrome(s, 4, "A red-light runner the rider can't see — caught in time")
    w, h, gap = 5.95, 3.97, 0.25
    left, right = 0.6, 0.6 + w + gap
    y = 1.95
    text(s, left, 1.55, w, 0.3, "WHAT THE RIDER SEES", size=12, bold=True, color=MUTED)
    text(s, right, 1.55, w, 0.3, "WHAT'S REALLY HAPPENING", size=12, bold=True, color=MUTED)
    if photo(s, "pov_alert", left, y, w, h,
             "Concept render: rider's view through the visor with an amber arrow alert"):
        cx, cy = left + POV_CHEVRON[0] * w, y + POV_CHEVRON[1] * h
        lx, ly = left + 0.2, y + 0.2
        pill(s, lx, ly, 2.75, 0.38, "Brow alert: threat on the right", fg=AMBER, fill=WHITE,
             size=12)
        leader(s, lx + 2.75, ly + 0.19, cx - 0.25, cy, color=AMBER, width=1.75)
    aerial = annotate_aerial()
    if photo(s, "aerial_scene", right, y, w, h,
             "Concept render: aerial view of the intersection with sensor zones and the "
             "car running the red light", src=aerial):
        pill(s, right + 0.2, y + 0.2, 2.1, 0.36, "Car runs the red", fg=RED, fill=WHITE,
             size=12)
        pill(s, right + 0.2, y + 0.66, 2.1, 0.36, "Rider stops in time", fg=CYAN, fill=WHITE,
             size=12)
    steps = [
        ("0.0s", "Radar + camera spot the car", CYAN),
        ("0.1s", "AI predicts a red-light run · 1.6s to impact", INK),
        ("< 25ms", "Rider isn't looking → arrow + chime", AMBER),
        ("1.6s", "Rider brakes in time, in full control", CYAN),
    ]
    sw = (12.15 - 3 * 0.15) / 4
    for i, (t, lab, col) in enumerate(steps):
        x = 0.6 + i * (sw + 0.15)
        box(s, x, 6.12, sw, 0.82, fill=WHITE, line=BORDER)
        text(s, x + 0.15, 6.12, 0.95, 0.82, t, size=17, bold=True, color=col,
             anchor=MSO_ANCHOR.MIDDLE)
        text(s, x + 1.1, 6.12, sw - 1.2, 0.82, lab, size=13, color=INK, anchor=MSO_ANCHOR.MIDDLE)
    notes(s, "demo")


def slide_roadmap(prs):
    s = new_slide(prs)
    chrome(s, 5, "12 months from prototype to paying fleets")
    qs = [
        ("Q1", "MONTHS 1–3", "Prototype", "Dev kit + 500 hrs of street data, < 2% false alerts", CYAN),
        ("Q2", "MONTHS 4–6", "150-pod courier pilot", "Prove battery life, gaze accuracy & fewer near-misses", CYAN),
        ("Q3", "MONTHS 7–9", "Paid fleets", "~75g IP65 pod · $19/rider/mo contracts · pre-orders", AMBER),
        ("Q4", "MONTHS 10–12", "Cities + helmet makers", "Near-miss heatmap API + OEM licensing", AMBER),
    ]
    w, step = 2.85, 3.1
    cx0 = 0.6 + w / 2
    leader(s, cx0, 2.85, cx0 + 3 * step, 2.85, color=BORDER, width=3)
    for i, (q, months, head, detail, col) in enumerate(qs):
        cx = cx0 + i * step
        x = cx - w / 2
        text(s, x, 1.85, w, 0.3, months, size=12, bold=True, color=MUTED, align=PP_ALIGN.CENTER)
        num_badge(s, cx - 0.42, 2.43, 0.84, q, fill=col, size=18)
        text(s, x, 3.55, w, 0.85, head, size=20, bold=True, align=PP_ALIGN.CENTER)
        text(s, x + 0.1, 4.2, w - 0.2, 1.1, detail, size=14, color=MUTED, align=PP_ALIGN.CENTER)
    box(s, 3.4, 5.85, 6.53, 0.85, fill=WHITE, line=AMBER, radius=0.5, line_w=1.5)
    text(s, 3.4, 5.85, 6.53, 0.85,
         [[("Thank you", {"bold": True, "color": INK}),
           ("   ·   ", {"color": FAINT}), ("Questions?", {"bold": True, "color": AMBER})]],
         size=22, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    notes(s, "roadmap")


def slide_appendix(prs):
    s = new_slide(prs)
    chrome(s, None, "Technical & safety deep-dive", marker="BACKUP  ·  Q&A REFERENCE")
    qa = [
        ("Why a brow combiner, not the visor?", AMBER,
         "No curved-visor distortion, no 400ms eye refocus, no ruined $30 shields."),
        ("Why not brake the bike automatically?", RED,
         "Auto-braking mid-turn throws riders off balance; 1.5–2s of warning keeps them in control."),
        ("Why an edge chip, not a GPU or cloud?", CYAN,
         "Reflexes in < 25ms with no signal needed; 1–2W fits a helmet battery, a GPU needs 10–25W."),
        ("Why two radars?", AMBER,
         "Each sees ~140°. Front + rear cover where crashes come from; cameras cover the sides."),
        ("Does clipping on affect DOT/ECE certs?", CYAN,
         "No — low-profile breakaway mount, like GoPro and intercom mounts."),
        ("Is 6–8h enough for a courier shift?", RED,
         "For most shifts; tops up from a power bank on breaks. Swappable battery on the roadmap."),
    ]
    w, h, gx, gy = 3.92, 2.3, 0.195, 0.25
    for i, (q, col, a) in enumerate(qa):
        x = 0.6 + (i % 3) * (w + gx)
        y = 1.75 + (i // 3) * (h + gy)
        box(s, x, y, w, h, fill=WHITE, line=BORDER)
        num_badge(s, x + 0.22, y + 0.22, 0.48, f"Q{i + 1}", fill=col, size=13)
        text(s, x + 0.85, y + 0.22, w - 1.05, 0.75, q, size=16, bold=True)
        text(s, x + 0.22, y + 1.08, w - 0.44, 1.25, a, size=14, color=MUTED)
    notes(s, "appendix")


def build_deck():
    prs = Presentation()
    prs.slide_width = Inches(SLIDE_W)
    prs.slide_height = Inches(SLIDE_H)
    prs.core_properties.title = "Sightline AI — Investor Pitch"
    prs.core_properties.author = "Sightline AI"
    for fn in (slide_title, slide_challenge, slide_device, slide_inside, slide_ai,
               slide_competition, slide_demo, slide_roadmap, slide_appendix):
        fn(prs)
    prs.save(OUTPUT)
    print(f"  wrote {OUTPUT.name}")


def main():
    ASSETS.mkdir(exist_ok=True)
    print("Rendering diagrams…")
    draw_coverage_map()
    draw_positioning_map()
    print("Building deck…")
    build_deck()


if __name__ == "__main__":
    main()
