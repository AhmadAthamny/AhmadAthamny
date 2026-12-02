"""Slide 8 of RideGuard_Pitch_v3.pptx: swap in the scene without the dotted data stream, and show the
upload as a callout bubble from the handlebar device instead (so it can't be mistaken for a road path)."""
import sys
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

PATH = sys.argv[1]
TEAL, WHITE, AMBER, INK = RGBColor(0x17, 0x7E, 0x72), RGBColor(0xF4, 0xF6, 0xF8), RGBColor(0xF2, 0xA3, 0x3A), RGBColor(0x1B, 0x28, 0x36)
prs = Presentation(PATH)
slide = prs.slides[7]
shapes = {sh.name: sh for sh in slide.shapes}
if "Cloud callout" in shapes:
    sys.exit("already added")
pic = shapes["Solution scene"]
# 1. replace the picture's image bytes with the cleaned scene (same size and framing)
slide.part.related_part(pic._element.blip_rId)._blob = open("assets/photos/solution_scene_clean.png", "rb").read()
pic._element.nvPicPr.cNvPr.set("descr", "Top-down street scene: a delivery rider about to turn left across the car lane, "
    "while a car, highlighted in red, comes up fast behind and to the left; radar waves spread backward from the bike to the car; "
    "the car's path crosses the rider's turn; the handlebar device glows red and sends the event to the cloud")
X0, Y0, K = pic.left / 914400, pic.top / 914400, (pic.width / 914400) / 1536
px = lambda x, y: (X0 + x * K, Y0 + y * K)

# 2. callout bubble above-right of the rider, its tail pointing at the handlebar device
bx, by = px(975, 385); bw, bh = 1.9, 0.44
tipx, tipy = px(918, 532)
bub = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGULAR_CALLOUT, Inches(bx), Inches(by), Inches(bw), Inches(bh))
bub.name = "Cloud callout"
bub.adjustments[0] = (tipx - (bx + bw / 2)) / bw
bub.adjustments[1] = (tipy - (by + bh / 2)) / bh
bub.fill.solid(); bub.fill.fore_color.rgb = TEAL
bub.line.color.rgb = WHITE; bub.line.width = Pt(1.5)
tf = bub.text_frame; tf.margin_left = Inches(0.46); tf.margin_right = Inches(0.08); tf.margin_top = tf.margin_bottom = 0
tf.vertical_anchor = MSO_ANCHOR.MIDDLE
p = tf.paragraphs[0]; p.alignment = PP_ALIGN.LEFT
r = p.add_run(); r.text = "Sent to cloud"; r.font.size = Pt(13); r.font.bold = True; r.font.color.rgb = WHITE; r.font.name = "Arial"
icon = slide.shapes.add_picture("assets/icon_cloud_up.png", Inches(bx + 0.1), Inches(by + 0.07), Inches(0.3), Inches(0.3))
icon.name = "Cloud callout icon"; icon._element.nvPicPr.cNvPr.set("descr", "")

# 3. move badge C next to the bubble
c = shapes["Badge C"]
c.left = Inches(bx + bw + 0.08); c.top = Inches(by + bh / 2 - 0.19)
prs.save(PATH)
print("swapped image, added cloud callout, moved badge C")
