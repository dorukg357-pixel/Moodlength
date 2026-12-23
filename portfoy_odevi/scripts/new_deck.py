"""New presentation, built slide by slide with the user. Output: Term_Paper_Slides.pptx"""
import math, os, re
import openpyxl
from pptx.oxml import parse_xml
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION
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
    x, w, h, gap = 0.8, W - 1.6, 2.35, 0.35
    for i, (label, big, small) in enumerate([
        ("We have", "7,000,000 TL", "in the bank"),
        ("We owe", "30,000 USD", "We must pay it on 6 May 2027"),
    ]):
        y = 1.7 + i * (h + gap)
        box(s, x, y, w, h, "FFFFFF", f"Box {i + 1}", PALE)
        text(s, x, y + 0.15, w, 0.5, [label], 24, BLUE)
        text(s, x, y + 0.65, w, 1.05, [big], 56, NAVY, True)
        text(s, x, y + 1.7, w, 0.5, [small], 24, BLUE)


def cell(c, value, size=14, color=NAVY, bold=False, align=PP_ALIGN.RIGHT, fill="FFFFFF", line=PALE):
    c.fill.solid(); c.fill.fore_color.rgb = rgb(fill)
    c.vertical_anchor = MSO_ANCHOR.MIDDLE
    c.margin_top = c.margin_bottom = Inches(0.02)
    c.margin_left = c.margin_right = Inches(0.14)
    tf = c.text_frame
    for i, part in enumerate(value if isinstance(value, list) else [value]):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        r = p.add_run(); r.text = part
        r.font.size, r.font.bold, r.font.color.rgb = Pt(size), bold, rgb(color)
    pr = c._tc.get_or_add_tcPr()
    ns = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
    for k, (tag, w) in enumerate([("lnL", 0), ("lnR", 0), ("lnT", 0), ("lnB", 12700 if line else 0)]):
        body = f'<a:solidFill><a:srgbClr val="{line}"/></a:solidFill>' if w else "<a:noFill/>"
        pr.insert(k, parse_xml(f'<a:{tag} {ns} w="{w}">{body}</a:{tag}>'))


def read_portfolio(sheet):
    """[(category, share, [(name, share, price, currency, quantity, value)])], total value"""
    wb = openpyxl.load_workbook(os.path.join(os.path.dirname(__file__), "..", "Portfolio_Term_Paper.xlsx"), data_only=True)
    groups, rows, cat = [], [], None
    on = False
    for r in wb[sheet].iter_rows(max_col=6, values_only=True):
        if r[0] == "Initial investment":
            on = True
        elif not on or r[0] is None:
            continue
        elif r[0] == "TOTAL PORTFOLIO VALUE":
            return groups, r[5]
        elif r[0].startswith("Total "):
            groups.append((cat, r[1], rows)); rows = []
        elif r[1] is None:
            cat = r[0]
        else:
            rows.append(r)


# one colour per category, the same on every slide
CAT = {"Turkish stocks (BIST)": NAVY, "TL fixed income": BLUE, "Foreign currency (USD)": "A9CDEB",
       "Precious metals": "3E9DB0", "US stocks": "6BA3D6"}


def pie_slide():
    s = content("Beginning Portfolio by Category – 14.12.2026")
    groups, total = read_portfolio("Beginning Portfolio")
    share = {c: (sh, sum(x[5] for x in rows)) for c, sh, rows in groups}
    cd = CategoryChartData(number_format="0.00%")
    cd.categories = list(CAT)
    cd.add_series("Share", [share[c][0] for c in CAT])
    gf = s.shapes.add_chart(XL_CHART_TYPE.PIE, Inches(0.8), Inches(1.5), Inches(5.3), Inches(5.3), cd)
    gf.name = "Beginning portfolio pie"
    ch = gf.chart
    ch.has_legend = ch.has_title = False
    plot = ch.plots[0]; plot.has_data_labels = True
    for i, (c, col) in enumerate(CAT.items()):
        pt = plot.series[0].points[i]
        pt.format.fill.solid(); pt.format.fill.fore_color.rgb = rgb(col)
        pt.format.line.color.rgb = rgb("FFFFFF"); pt.format.line.width = Pt(2)
    dl = plot.series[0].data_labels
    dl.show_value, dl.show_percentage, dl.number_format, dl.number_format_is_linked = True, False, "0.00%", False
    dl.position = XL_LABEL_POSITION.INSIDE_END
    dl.font.size, dl.font.bold, dl.font.color.rgb = Pt(18), True, rgb("FFFFFF")
    for i in (2, 4):  # dark text on the light slices
        lab = plot.series[0].points[i].data_label
        lab.font.size, lab.font.bold, lab.font.color.rgb = Pt(18), True, rgb(NAVY)
        lab.position = XL_LABEL_POSITION.INSIDE_END
    x, y, h = 6.75, 1.85, 0.72
    for i, (c, col) in enumerate(CAT.items()):
        yy = y + i * h
        box(s, x, yy + 0.17, 0.32, 0.32, col, f"Colour {c}")
        text(s, x + 0.45, yy, 3.0, 0.66, [c], 20, NAVY, align=PP_ALIGN.LEFT)
        text(s, x + 3.35, yy, 2.43, 0.66, [f"{share[c][1]:,.0f} TL"], 20, NAVY, True, PP_ALIGN.RIGHT, f"Value {c}")
    box(s, x, y + 5 * h + 0.15, 5.78, 0.75, PALE, "Total box")
    text(s, x + 0.1, y + 5 * h + 0.19, 2, 0.66, ["Total"], 22, NAVY, True, PP_ALIGN.LEFT)
    text(s, x + 2.4, y + 5 * h + 0.19, 3.38, 0.66, [f"{total:,.0f} TL"], 22, NAVY, True, PP_ALIGN.RIGHT, "Total value")


def beginning():
    s = content("Beginning Portfolio – 14.12.2026")
    groups, total = read_portfolio("Beginning Portfolio")
    n = sum(len(g[2]) for g in groups) + 2
    cols = [2.6, 3.3, 1.45, 1.5, 1.7, 1.183]
    g = s.shapes.add_table(n, 6, Inches(0.8), Inches(1.45), Inches(sum(cols)), Inches(0.335 * n))
    g.name = "Beginning portfolio table"
    tb = g.table
    g._element.graphic.graphicData.tbl.tblPr.find(qn("a:tableStyleId")).text = "{2D5ABB26-0587-4C30-8999-92F81FD0307C}"
    tb.horz_banding = False
    for i, w in enumerate(cols):
        tb.columns[i].width = Inches(w)
    for r in tb.rows:
        r.height = Inches(0.335)
    for i, h in enumerate(["Category", "Investment", "Price", "Quantity", "Value (TL)", "%"]):
        cell(tb.cell(0, i), h, 14, "FFFFFF", True, PP_ALIGN.LEFT if i < 2 else PP_ALIGN.RIGHT, NAVY, NAVY)
    y = 1
    for k, (cat, share, rows) in enumerate(groups):
        fill, y0 = "FFFFFF", y
        for m, (name, sh, price, cur, qty, val) in enumerate(rows):
            line = SKY if m == len(rows) - 1 else None  # lines only between categories
            deposit, usd = name.startswith("TL "), name.startswith("USD ")  # money: no unit price
            q = f"{qty:,.2f}" if "gram" in name else f"{qty:,.0f}"
            vals = [name, "–" if deposit else ("$ " if cur == "USD" else "") + f"{price:,.2f}",
                    "–" if deposit or usd else q, f"{val:,.2f}", f"{sh:.2%}"]
            for i, v in enumerate(vals, 1):
                cell(tb.cell(y, i), v, fill=fill, align=PP_ALIGN.LEFT if i == 1 else PP_ALIGN.RIGHT, bold=i == 5, line=line)
            y += 1
        short = cat.replace("Foreign currency (USD)", "Foreign currency")
        label = [short, f"{share:.2%}"] if len(rows) > 1 else short
        cell(tb.cell(y0, 0), label, 14, BLUE, True, PP_ALIGN.LEFT, fill, SKY)
        for j in range(y0 + 1, y):
            cell(tb.cell(j, 0), "", fill=fill, line=SKY if j == y - 1 else None)
        if y - y0 > 1:
            tb.cell(y0, 0).merge(tb.cell(y - 1, 0))
    for i, v in enumerate(["Total", "", "", "", f"{total:,.2f}", "100.00%"]):
        cell(tb.cell(y, i), v, 15, NAVY, True, PP_ALIGN.LEFT if i < 2 else PP_ALIGN.RIGHT, PALE)
    text(s, 0.8, 6.55, W - 1.6, 0.34, ["USD/TRY: 51.2330.  Treasury bill: price per 100 TL.  Gold and silver: price per gram."],
         12, BLUE, align=PP_ALIGN.LEFT, name="Note")


cover()
company()
pie_slide()
beginning()
prs.save(OUT)
