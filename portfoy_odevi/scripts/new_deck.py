"""New presentation, built slide by slide with the user. Output: Term_Paper_Slides.pptx"""
import math, os, re
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.opc.package import Part

OUT = os.path.join(os.path.dirname(__file__), "..", "Term_Paper_Slides.pptx")
NAVY, BLUE, SKY, PALE, BG = "12355B", "2F6DA8", "8DBBE0", "CFE2F3", "F7FAFD"
W, H = 13.333, 7.5
rgb = RGBColor.from_string

prs = Presentation()
prs.slide_width, prs.slide_height = Inches(W), Inches(H)
# keep only the "Title Only" layout, scaled to 16:9, with a blue theme
layouts = prs.slide_layouts
layout = layouts.get_by_name("Title Only")
for l in list(layouts):
    if l is not layout:
        layouts.remove(l)
for holder in (prs.slide_master, layout):
    for sh in list(holder.placeholders):
        if sh.placeholder_format.type in (13, 15, 16):  # number, footer, date
            sh._element.getparent().remove(sh._element)
        else:
            sh.left, sh.width = Inches(0.8), Inches(W - 1.6)
for rel in prs.slide_master.part.rels.values():
    if rel.reltype.endswith("/theme"):
        x = rel.target_part.blob.decode("utf8")
        for name, col in dict(dk2=NAVY, lt2=BG, accent1=NAVY, accent2=BLUE, accent3=SKY, accent4=PALE).items():
            x = re.sub(rf"(<a:{name}>).*?(</a:{name}>)", rf'\1<a:srgbClr val="{col}"/>\2', x, flags=re.S)
        rel.target_part._blob = x.encode("utf8")


def wave(slide, base, amp, phase, periods, color, name):
    pts = [(W * i / 160, base + amp * math.sin(phase + 2 * math.pi * periods * i / 160)) for i in range(161)]
    pts += [(W, H), (0, H)]
    e = [(int(x * 914400), int(y * 914400)) for x, y in pts]
    fb = slide.shapes.build_freeform(*e[0], scale=1.0)
    fb.add_line_segments(e[1:], close=True)
    s = fb.convert_to_shape()
    s.name = name
    s.fill.solid(); s.fill.fore_color.rgb = rgb(color)
    s.line.fill.background(); s.shadow.inherit = False


def cover():
    s = prs.slides.add_slide(layout)
    s.background.fill.solid(); s.background.fill.fore_color.rgb = rgb(BG)
    wave(s, 5.55, 0.32, 0.4, 1.0, PALE, "Wave light")
    wave(s, 6.05, 0.30, 2.3, 1.1, SKY, "Wave middle")
    wave(s, 6.60, 0.24, 4.2, 1.0, NAVY, "Wave dark")
    t = s.shapes.title
    t.left, t.top, t.width, t.height = Inches(1), Inches(1.45), Inches(W - 2), Inches(2.5)
    tf = t.text_frame
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.text = "Financial Management\vTerm Paper"
    p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER; p.line_spacing = 1.0
    for r in p.runs:
        r.font.size, r.font.bold, r.font.color.rgb = Pt(60), True, rgb(NAVY)


cover()
prs.save(OUT)
