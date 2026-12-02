"""Slide 8 of RideGuard_Pitch_v3.pptx: draw the car's path, and where it crosses the rider's turn path.
Positions come from solution_scene.png pixel coordinates (1536x1024), mapped onto the placed image."""
import copy, sys
from lxml import etree
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.dml import MSO_LINE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.oxml.ns import qn

PATH = sys.argv[1]
RED, WHITE = RGBColor(0xC0, 0x43, 0x3E), RGBColor(0xF4, 0xF6, 0xF8)
prs = Presentation(PATH)
slide = prs.slides[7]
img = next(sh for sh in slide.shapes if sh.name == "Solution scene")
if any(sh.name == "Car path" for sh in slide.shapes):
    sys.exit("already added")
X0, Y0, K = img.left / 914400, img.top / 914400, (img.width / 914400) / 1536
px = lambda x, y: (X0 + x * K, Y0 + y * K)

# 1. car's path: straight ahead from the car's nose, red dashed, arrowhead at the far end
(x1, y1), (x2, y2) = px(570, 700), px(570, 120)
line = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x1), Inches(y1), Inches(x2), Inches(y2))
line.name = "Car path"
line.line.color.rgb = RED; line.line.width = Pt(3); line.line.dash_style = MSO_LINE.DASH
ln = line.line._get_or_add_ln()
tail = etree.SubElement(ln, qn("a:tailEnd")); tail.set("type", "triangle"); tail.set("w", "med"); tail.set("len", "med")

# 2. collision marker where the car's path meets the rider's dashed turn path
cx, cy = px(570, 184); d = 0.42
mark = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(cx - d / 2), Inches(cy - d / 2), Inches(d), Inches(d))
mark.name = "Collision point"
mark.fill.solid(); mark.fill.fore_color.rgb = RED
mark.line.color.rgb = WHITE; mark.line.width = Pt(2)
tf = mark.text_frame; tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
tf.vertical_anchor = MSO_ANCHOR.MIDDLE
p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
r = p.add_run(); r.text = "!"; r.font.size = Pt(18); r.font.bold = True; r.font.color.rgb = WHITE; r.font.name = "Arial"

# 3. small label, down-left of the marker (over the sidewalk, clear of both paths)
lab = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(cx - 1.37), Inches(cy + 0.2), Inches(1.25), Inches(0.32))
lab.name = "Collision label"
lab.fill.solid(); lab.fill.fore_color.rgb = RED; lab.line.fill.background()
tf = lab.text_frame; tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
tf.vertical_anchor = MSO_ANCHOR.MIDDLE
p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
r = p.add_run(); r.text = "Paths cross"; r.font.size = Pt(13); r.font.bold = True; r.font.color.rgb = WHITE; r.font.name = "Arial"

# speaker notes: one line about the new overlay
notes = slide.notes_slide.notes_text_frame
para = notes.add_paragraph()
para.text = "The red dashed line is the car's path. It crosses exactly where the rider wants to turn: that's the collision RideGuard prevents."
prs.save(PATH)
print("added car path, collision marker and label to slide 8")
