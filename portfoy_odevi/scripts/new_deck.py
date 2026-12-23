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
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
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
CAT = {"Turkish stocks (BIST)": "1F4E79", "TL fixed income": "F2C200", "Foreign currency (USD)": "FFE27A",
       "Precious metals": "E08A1E", "US stocks": "3FA9F5"}
DARK = "262626"


def pie_labels(series, size, fmt, white):
    """Labels inside the slices: white text on the dark slices (indexes in `white`), dark text on the others."""
    dl = series.data_labels
    dl.show_value, dl.show_percentage, dl.number_format, dl.number_format_is_linked = True, False, fmt, False
    dl.position = XL_LABEL_POSITION.INSIDE_END
    dl.font.size, dl.font.bold, dl.font.color.rgb = Pt(size), True, rgb(DARK)
    for i in white:
        lab = series.points[i].data_label
        lab.font.size, lab.font.bold, lab.font.color.rgb = Pt(size), True, rgb("FFFFFF")
        lab.position = XL_LABEL_POSITION.INSIDE_END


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
    pie_labels(plot.series[0], 18, "0.00%", {0})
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
            vals = [name, ("$ " if cur == "USD" else "₺ ") + f"{val if deposit else price:,.2f}",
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


def sheet_rows(name):
    wb = openpyxl.load_workbook(os.path.join(os.path.dirname(__file__), "..", "Portfolio_Term_Paper.xlsx"), data_only=True)
    return wb[name]


def icon(slide, name, cx, cy, d, fill, label=None, size=14):
    """Round badge with an icon, centred on (cx, cy)."""
    c = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(cx - d / 2), Inches(cy - d / 2), Inches(d), Inches(d))
    c.name = f"Badge {label or name}"
    c.fill.solid(); c.fill.fore_color.rgb = rgb(fill); c.line.fill.background(); flat(c)
    k = d * 0.52
    pic = slide.shapes.add_picture(os.path.join(os.path.dirname(__file__), "..", "data", "icons", name + ".png"),
                                   Inches(cx - k / 2), Inches(cy - k / 2), Inches(k), Inches(k))
    pic.name = f"Icon {label or name}"
    if label:
        text(slide, cx - 0.75, cy + d / 2, 1.5, 0.36, [label], size, NAVY)


def risks():
    s = content("Risk and Diversification")
    groups, _ = read_portfolio("Beginning Portfolio")
    g = {c: rows for c, _, rows in groups}
    st = g["Turkish stocks (BIST)"] + g["US stocks"]
    beta = next(q[5].value for q in sheet_rows("Beta").iter_rows() if q[0].value == "Stock portfolio average")
    w, y, h, x1, x2 = 5.67, 1.6, 3.55, 0.8, 6.87
    for x, name in ((x1, "Diversification"), (x2, "Market risk")):
        box(s, x, y, w, h, "FFFFFF", f"Box {name}", PALE)
        text(s, x, y + 0.1, w, 0.55, [name], 26, NAVY, True)
    # left picture: our stocks, one badge for each company
    IC = {"ASELS": ("shield-halved", "ASELSAN"), "TUPRS": ("gas-pump", "TÜPRAŞ"), "YKBNK": ("building-columns", "Yapı Kredi"),
          "AKBNK": ("building-columns", "Akbank"), "BIMAS": ("cart-shopping", "BİM"),
          "NVDA": ("microchip", "NVIDIA"), "SPCX": ("rocket", "SpaceX"), "INTC": ("microchip", "Intel")}
    for land, rows, cy in (("Turkey", g["Turkish stocks (BIST)"], y + 1.35), ("USA", g["US stocks"], y + 2.72)):
        text(s, x1 + 0.08, cy - 0.25, 0.95, 0.5, [land], 18, BLUE, True)
        for k, r in enumerate(rows):
            ic, label = IC[r[0].split("(")[1][:-1]]
            icon(s, ic, x1 + 1.45 + k * 0.9, cy, 0.7, PALE, label, 12)
    # right picture: one storm (war, inflation) hits every ship = market risk hits every company
    px, py, pw, ph = x2 + 0.25, y + 0.75, w - 0.5, h - 0.95
    sky = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(px), Inches(py), Inches(pw), Inches(ph))
    sky.name = "Sky"; sky.fill.solid(); sky.fill.fore_color.rgb = rgb("E3EDF7"); sky.line.fill.background(); flat(sky)

    def sea(base, amp, phase, periods, color, name):
        top = [(px + pw * i / 120, py + base + amp * math.sin(phase + 2 * math.pi * periods * i / 120)) for i in range(121)]
        e = [(Inches(a), Inches(b)) for a, b in top + [(px + pw, py + ph), (px, py + ph)]]
        fb = s.shapes.build_freeform(*e[0], scale=1.0)
        fb.add_line_segments(e[1:], close=True)
        q = fb.convert_to_shape(); q.name = name
        q.fill.solid(); q.fill.fore_color.rgb = rgb(color); q.line.fill.background(); flat(q)

    for bx, by in ((1.05, 0.88), (3.9, 0.88)):
        z = s.shapes.add_shape(MSO_SHAPE.LIGHTNING_BOLT, Inches(px + bx), Inches(py + by), Inches(0.42), Inches(0.55))
        z.name = "Lightning"; z.fill.solid(); z.fill.fore_color.rgb = rgb("F2C200"); z.line.fill.background(); flat(z)
    for word, cx, cw in (("War", 0.3, 1.95), ("Inflation", 2.85, 2.05)):
        c = s.shapes.add_shape(MSO_SHAPE.CLOUD, Inches(px + cx), Inches(py + 0.08), Inches(cw), Inches(0.98))
        c.name = f"Cloud {word}"; c.fill.solid(); c.fill.fore_color.rgb = rgb("5B6F86"); c.line.fill.background(); flat(c)
        text(s, px + cx, py + 0.3, cw, 0.5, [word], 20, "FFFFFF", True, name=f"Cloud text {word}")
    sea(1.98, 0.13, 0.5, 2.5, SKY, "Sea back")
    for k, (sx, sy, rot) in enumerate([(0.35, 1.36, -12), (1.55, 1.42, 10), (2.8, 1.36, -10), (4.05, 1.42, 13)]):
        pic = s.shapes.add_picture(os.path.join(os.path.dirname(__file__), "..", "data", "icons", "sailboat.png"),
                                   Inches(px + sx), Inches(py + sy), Inches(0.76), Inches(0.76))
        pic.rotation = rot; pic.name = f"Ship {k + 1}"
    sea(2.14, 0.12, 2.6, 3, BLUE, "Sea front")
    # numbers under the pictures
    left = [(f"{len(st)} stocks", "in 2 countries"), (f"{max(r[1] for r in st):.2%}", "maximum in one stock")]
    right = [(f"{beta:.2f}", "average beta of our stocks"), (f"{sum(r[1] for r in st):.2%}", "of our money is in stocks")]
    for x, stats in ((x1, left), (x2, right)):
        for k, (big, small) in enumerate(stats):
            xx, ww = x + k * (w + 0.2) / 2, (w - 0.2) / 2
            box(s, xx, 5.35, ww, 1.4, PALE, f"Number box {small}")
            text(s, xx, 5.42, ww, 0.75, [big], 34, NAVY, True)
            text(s, xx, 6.15, ww, 0.45, [small], 16, NAVY)


def profiles():
    s = content("Our Portfolio and the Risk Profiles – 14.12.2026")
    ws = sheet_rows("Risk Profiles")
    names, cols = ["Turkish stocks", "Foreign stocks", "Other investments"], ["1F4E79", "3FA9F5", "F2C200"]
    lw, d, row, y0 = 2.6, 1.78, 0.47, 4.2   # label column, pie size, row height, first row
    cw = (W - 1.6 - lw) / 5
    for i, (n, c) in enumerate(zip(names, cols)):
        box(s, 0.9, y0 + i * row + 0.11, 0.25, 0.25, c, f"Colour {n}")
        text(s, 1.2, y0 + i * row, lw - 0.3, row, [n], 18, NAVY, align=PP_ALIGN.LEFT)
    text(s, 1.2, y0 + 3 * row + 0.08, lw - 0.3, 0.5, ["Total stocks"], 20, NAVY, True, PP_ALIGN.LEFT)
    for j in range(5):
        x, name = 0.8 + lw + j * cw, ws.cell(20, 5 + 2 * j).value
        bist, bond, short, metal, us = [ws.cell(i, 5 + 2 * j).value or 0 for i in range(21, 26)]
        v = [bist, us, bond + short + metal]
        assert abs(sum(v) - 1) < 1e-6
        me = name == "Our portfolio"
        fmt = "{:.2%}" if me else "{:.0%}"
        if me:
            box(s, x + 0.02, 1.62, cw - 0.04, 4.72, "FFFFFF", "Our portfolio box", BLUE)
        text(s, x - 0.1, 1.72, cw + 0.2, 0.45, [name], 16, NAVY, True)
        cd = CategoryChartData(number_format="0.00%" if me else "0%")
        cd.categories = names
        cd.add_series(name, v)
        gf = s.shapes.add_chart(XL_CHART_TYPE.PIE, Inches(x + (cw - d) / 2), Inches(2.25), Inches(d), Inches(d), cd)
        gf.name = f"Pie {name}"
        ch = gf.chart
        ch.has_legend = ch.has_title = False
        for i, c in enumerate(cols):
            pt = ch.plots[0].series[0].points[i]
            pt.format.fill.solid(); pt.format.fill.fore_color.rgb = rgb(c)
            pt.format.line.color.rgb = rgb("FFFFFF"); pt.format.line.width = Pt(1.25)
        for i in range(3):
            text(s, x, y0 + i * row, cw, row, [fmt.format(v[i])], 18, NAVY, me, name=f"{name} {names[i]}")
        text(s, x, y0 + 3 * row + 0.08, cw, 0.5, [fmt.format(v[0] + v[1])], 20, NAVY, True, name=f"{name} total stocks")
    ln = s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(0.9), Inches(y0 + 3 * row + 0.04), Inches(W - 0.8), Inches(y0 + 3 * row + 0.04))
    flat(ln); ln.line.color.rgb = rgb(SKY); ln.line.width = Pt(1)
    text(s, 0.8, 6.45, W - 1.6, 0.36, ["Other investments: bonds, short-term investments, gold and silver."], 13, BLUE, align=PP_ALIGN.LEFT, name="Note")


cover()
company()
pie_slide()
beginning()
risks()
profiles()
prs.save(OUT)
