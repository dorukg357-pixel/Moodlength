"""New presentation, built slide by slide with the user. Output: Term_Paper_Slides.pptx"""
import math, os, re
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn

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


def flat(shape):
    """Remove the default theme style (shadow)."""
    st = shape._element.find(qn("p:style"))
    if st is not None:
        shape._element.remove(st)


def wave(slide, base, amp, phase, periods, color, name):
    pts = [(W * i / 160, base + amp * math.sin(phase + 2 * math.pi * periods * i / 160)) for i in range(161)]
    pts += [(W, H), (0, H)]
    e = [(int(x * 914400), int(y * 914400)) for x, y in pts]
    fb = slide.shapes.build_freeform(*e[0], scale=1.0)
    fb.add_line_segments(e[1:], close=True)
    s = fb.convert_to_shape()
    s.name = name
    s.fill.solid(); s.fill.fore_color.rgb = rgb(color)
    s.line.fill.background(); flat(s)


def cover():
    s = prs.slides.add_slide(layout)
    s.background.fill.solid(); s.background.fill.fore_color.rgb = rgb(BG)
    wave(s, 5.55, 0.32, 0.4, 1.0, PALE, "Wave light")
    wave(s, 6.05, 0.30, 2.3, 1.1, SKY, "Wave middle")
    wave(s, 6.60, 0.24, 4.2, 1.0, NAVY, "Wave dark")
    t = s.shapes.title
    t.left, t.top, t.width, t.height = Inches(1), Inches(0.9), Inches(W - 2), Inches(2.4)
    tf = t.text_frame
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.text = "Financial Management\vTerm Paper"
    p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER; p.line_spacing = 1.0
    for r in p.runs:
        r.font.size, r.font.bold, r.font.color.rgb = Pt(60), True, rgb(NAVY)
    text(s, 2.67, 3.65, 8, 1.1, ["Student Name  –  Student Number"] * 2, 22, BLUE, name="Students")


def text(slide, x, y, w, h, lines, size, color, bold=False, align=PP_ALIGN.CENTER, name=None):
    b = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    b.name = name or lines[0]
    tf = b.text_frame
    tf.word_wrap, tf.vertical_anchor = True, MSO_ANCHOR.MIDDLE
    for i, line in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        r = p.add_run(); r.text = line
        r.font.size, r.font.bold, r.font.color.rgb = Pt(size), bold, rgb(color)
    return b


def content(title):
    """Content slide: same background, left title, one thin wave at the bottom."""
    s = prs.slides.add_slide(layout)
    s.background.fill.solid(); s.background.fill.fore_color.rgb = rgb(BG)
    wave(s, 7.12, 0.10, 0.4, 1.0, PALE, "Wave light")
    wave(s, 7.27, 0.08, 2.6, 1.0, NAVY, "Wave dark")
    t = s.shapes.title
    t.left, t.top, t.width, t.height = Inches(0.8), Inches(0.5), Inches(W - 1.6), Inches(0.9)
    t.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
    t.text_frame.text = title
    p = t.text_frame.paragraphs[0]; p.alignment = PP_ALIGN.LEFT
    p.runs[0].font.size, p.runs[0].font.bold, p.runs[0].font.color.rgb = Pt(40), True, rgb(NAVY)
    return s


def box(slide, x, y, w, h, fill, name, line=None):
    b = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    b.adjustments[0] = 0.05
    b.name = name
    b.fill.solid(); b.fill.fore_color.rgb = rgb(fill)
    flat(b)
    if line:
        b.line.color.rgb = rgb(line); b.line.width = Pt(1.25)
    else:
        b.line.fill.background()
    return b


def company():
    s = content("Our Company and Our Task")
    text(s, 0.8, 1.45, W - 1.6, 0.6, ["We own a freight forwarder company."], 24, BLUE, align=PP_ALIGN.LEFT)
    # 2 x 2 boxes: the situation on the left, the job on the right
    x1, x2, w, h, gap = 0.8, 6.87, 5.67, 2.1, 0.3
    for i, (label, big, small, job, todo) in enumerate([
        ("We have", "7,000,000 TL", "in the bank", "Job 1", "Invest the money"),
        ("We owe", "30,000 USD", "We must pay it on 6 May 2027", "Job 2", "Be ready to pay\nthe debt in dollars"),
    ]):
        y = 2.25 + i * (h + gap)
        box(s, x1, y, w, h, "FFFFFF", f"Box {i + 1}", PALE)
        text(s, x1, y + 0.15, w, 0.45, [label], 20, BLUE)
        text(s, x1, y + 0.58, w, 0.9, [big], 46, NAVY, True)
        text(s, x1, y + 1.48, w, 0.45, [small], 20, BLUE)
        box(s, x2, y, w, h, PALE, f"Job box {i + 1}")
        text(s, x2, y + 0.15, w, 0.45, [job], 20, BLUE, True)
        text(s, x2, y + 0.6, w, 1.25, todo.split("\n"), 30, NAVY, True)


cover()
company()
prs.save(OUT)
