"""New presentation, built slide by slide with the user. Output: Term_Paper_Slides.pptx"""
import math, os, re
import openpyxl
from pptx.oxml import parse_xml
from pptx.chart.data import CategoryChartData, XyChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_MARKER_STYLE, XL_TICK_LABEL_POSITION
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from pptx.oxml.ns import qn

OUT = os.path.join(os.path.dirname(__file__), "..", "Term_Paper_Slides.pptx")
# --names: real names from data/students.txt, saved to a separate file. Both files stay out of the public repository.
NAMES = "--names" in __import__("sys").argv
if NAMES:
    OUT = OUT.replace(".pptx", "_Final.pptx")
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


def big_title(words):
    """First and last slide: large centred title and three waves."""
    s = prs.slides.add_slide(layout)
    s.background.fill.solid(); s.background.fill.fore_color.rgb = rgb(BG)
    wave(s, 5.55, 0.32, 0.4, 1.0, PALE, "Wave light")
    wave(s, 6.05, 0.30, 2.3, 1.1, SKY, "Wave middle")
    wave(s, 6.60, 0.24, 4.2, 1.0, NAVY, "Wave dark")
    t = s.shapes.title
    t.left, t.top, t.width, t.height = Inches(1), Inches(0.9), Inches(W - 2), Inches(2.4)
    tf = t.text_frame
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.text = words
    p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER; p.line_spacing = 1.0
    for r in p.runs:
        r.font.size, r.font.bold, r.font.color.rgb = Pt(60), True, rgb(NAVY)
    return s


def cover():
    s = big_title("Financial Management\vTerm Paper")
    s.shapes.title.top = Inches(0.6)
    rows = [("Student Name", "Student Number")] * 5
    if NAMES:
        with open(os.path.join(os.path.dirname(__file__), "..", "data", "students.txt"), encoding="utf-8") as f:
            rows = [q.strip().rsplit(" ", 1) for q in f if q.strip()]
    # names and numbers in two straight columns; the block is centred
    text(s, 3.2, 3.15, 5.2, 1.85, [q[0] for q in rows], 20, BLUE, align=PP_ALIGN.LEFT, name="Student names")
    text(s, 8.13, 3.15, 2.0, 1.85, [q[1] for q in rows], 20, BLUE, align=PP_ALIGN.RIGHT, name="Student numbers")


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


SHADOW = ('<a:effectLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
          '<a:outerShdw blurRad="127000" dist="50800" dir="5400000" algn="t" rotWithShape="0">'
          f'<a:srgbClr val="{NAVY}"><a:alpha val="32000"/></a:srgbClr></a:outerShdw></a:effectLst>')


def box(slide, x, y, w, h, fill, name, line=None, shade=None):
    """Rounded box. Large boxes get a soft shadow; small labels and colour squares do not."""
    b = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    b.adjustments[0] = 0.05
    b.name = name
    b.fill.solid(); b.fill.fore_color.rgb = rgb(fill)
    flat(b)
    if line:
        b.line.color.rgb = rgb(line); b.line.width = Pt(1.25)
    else:
        b.line.fill.background()
    if h > 0.6 if shade is None else shade:
        b._element.spPr.append(parse_xml(SHADOW))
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


def cell(c, value, size=14, color=NAVY, bold=False, align=PP_ALIGN.RIGHT, fill="FFFFFF", line=PALE, margin=0.14):
    c.fill.solid(); c.fill.fore_color.rgb = rgb(fill)
    c.vertical_anchor = MSO_ANCHOR.MIDDLE
    c.margin_top = c.margin_bottom = Inches(0.02)
    c.margin_left = c.margin_right = Inches(margin)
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
    s = content("Beginning Portfolio – 14.12.2026")
    box(s, 0.8, 1.5, 5.5, 5.25, "FFFFFF", "Pie box", PALE)
    box(s, 6.55, 1.5, 5.98, 5.25, "FFFFFF", "List box", PALE)
    groups, total = read_portfolio("Beginning Portfolio")
    share = {c: (sh, sum(x[5] for x in rows)) for c, sh, rows in groups}
    cd = CategoryChartData(number_format="0.00%")
    cd.categories = list(CAT)
    cd.add_series("Share", [share[c][0] for c in CAT])
    gf = s.shapes.add_chart(XL_CHART_TYPE.PIE, Inches(1.1), Inches(1.675), Inches(4.9), Inches(4.9), cd)
    gf.name = "Beginning portfolio pie"
    ch = gf.chart
    ch.has_legend = ch.has_title = False
    plot = ch.plots[0]; plot.has_data_labels = True
    for i, (c, col) in enumerate(CAT.items()):
        pt = plot.series[0].points[i]
        pt.format.fill.solid(); pt.format.fill.fore_color.rgb = rgb(col)
        pt.format.line.color.rgb = rgb("FFFFFF"); pt.format.line.width = Pt(2)
    pie_labels(plot.series[0], 18, "0.00%", {0})
    x, y, h = 6.8, 1.75, 0.72
    for i, (c, col) in enumerate(CAT.items()):
        yy = y + i * h
        box(s, x, yy + 0.17, 0.32, 0.32, col, f"Colour {c}")
        text(s, x + 0.45, yy, 3.0, 0.66, [c], 20, NAVY, align=PP_ALIGN.LEFT)
        text(s, x + 3.05, yy, 2.43, 0.66, [f"{share[c][1]:,.0f} TL"], 20, NAVY, True, PP_ALIGN.RIGHT, f"Value {c}")
    box(s, x, y + 5 * h + 0.15, 5.48, 0.75, PALE, "Total box", shade=False)
    text(s, x + 0.1, y + 5 * h + 0.19, 2, 0.66, ["Total"], 22, NAVY, True, PP_ALIGN.LEFT)
    text(s, x + 2.1, y + 5 * h + 0.19, 3.38, 0.66, [f"{total:,.0f} TL"], 22, NAVY, True, PP_ALIGN.RIGHT, "Total value")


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
    g._element.graphic.graphicData.tbl.tblPr.insert(0, parse_xml(SHADOW))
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
    box(s, x1, y, w, h, "FFFFFF", "Box Diversification", PALE)
    text(s, x1, y + 0.1, w, 0.55, ["Diversification"], 26, NAVY, True)
    # left picture: our stocks, one badge for each company
    IC = {"ASELS": ("shield-halved", "ASELSAN"), "TUPRS": ("gas-pump", "TÜPRAŞ"), "YKBNK": ("building-columns", "Yapı Kredi"),
          "AKBNK": ("building-columns", "Akbank"), "BIMAS": ("cart-shopping", "BİM"),
          "NVDA": ("microchip", "NVIDIA"), "SPCX": ("rocket", "SpaceX"), "INTC": ("microchip", "Intel")}
    for land, rows, cy in (("Turkey", g["Turkish stocks (BIST)"], y + 1.35), ("USA", g["US stocks"], y + 2.72)):
        text(s, x1 + 0.08, cy - 0.25, 0.95, 0.5, [land], 18, BLUE, True)
        for k, r in enumerate(rows):
            ic, label = IC[r[0].split("(")[1][:-1]]
            icon(s, ic, x1 + 1.45 + k * 0.9, cy, 0.7, PALE, label, 12)
    # right: the two kinds of risk
    hh = (h - 0.2) / 2
    for k, (name, examples) in enumerate([
        ("Systematic risk", "War, inflation, politics"),
        ("Unsystematic risk", "Strikes, lawsuits, bad profit reports"),
    ]):
        yy = y + k * (hh + 0.2)
        box(s, x2, yy, w, hh, "FFFFFF", f"Box {name}", PALE)
        text(s, x2, yy + 0.24, w, 0.6, [name], 26, NAVY, True)
        text(s, x2, yy + 0.86, w, 0.5, [examples], 20, BLUE)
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
    names = [ws.cell(i, 2).value for i in range(21, 26)]
    cols = ["1F4E79", "5B8C2A", "F2C200", "E08A1E", "3FA9F5"]
    rw, gap, lab, top, h, row, y0 = 3.8, 0.2, 2.2, 1.5, 4.6, 0.36, 3.84
    lw = W - 1.6 - rw - gap
    cw, rx = (lw - lab - 0.05) / 4, 0.8 + lw + gap
    L, R = PP_ALIGN.LEFT, PP_ALIGN.RIGHT
    box(s, 0.8, top, lw, h, "FFFFFF", "Profiles box", PALE)
    box(s, rx, top, rw, h, "FFFFFF", "Our portfolio box", PALE)

    def pie(name, v, x, y, d, fmt):
        keep = [i for i in range(5) if v[i]]
        cd = CategoryChartData(number_format=fmt)
        cd.categories = [names[i] for i in keep]
        cd.add_series(name, [v[i] for i in keep])
        gf = s.shapes.add_chart(XL_CHART_TYPE.PIE, Inches(x - d / 2), Inches(y), Inches(d), Inches(d), cd)
        gf.name = f"Pie {name}"
        gf.chart.has_legend = gf.chart.has_title = False
        for k, i in enumerate(keep):
            pt = gf.chart.plots[0].series[0].points[k]
            pt.format.fill.solid(); pt.format.fill.fore_color.rgb = rgb(cols[i])
            pt.format.line.color.rgb = rgb("FFFFFF"); pt.format.line.width = Pt(1.25)

    def labels(x, wanted):
        """Colour squares and category names; the same in both boxes."""
        for r, i in enumerate(wanted):
            box(s, x, y0 + r * row + 0.08, 0.2, 0.2, cols[i], f"Colour {names[i]}")
            text(s, x + 0.19, y0 + r * row, 2.6, row, [names[i]], 16, NAVY, align=L)
        text(s, x + 0.19, y0 + 5 * row + 0.02, 2.0, 0.4, ["Total stocks"], 16, NAVY, True, L)

    labels(0.93, range(5)); labels(rx + 0.2, range(5))
    j = 0
    for c in range(5, 14, 2):
        name = ws.cell(20, c).value
        v = [ws.cell(i, c).value or 0 for i in range(21, 26)]
        if name == "Our portfolio":
            text(s, rx, top + 0.05, rw, 0.45, [name], 20, NAVY, True)
            pie(name, v, rx + rw / 2, 1.95, 1.95, "0.00%")
            x, w, al, fmt = rx + rw - 1.4, 1.25, R, "{:.2%}"
        else:
            x, w, al, fmt = 0.8 + lab + j * cw, cw, PP_ALIGN.CENTER, "{:.0%}"; j += 1
            text(s, x - 0.05, top + 0.05, w + 0.1, 0.66, name.split(" "), 16, NAVY, True, name=f"Name {name}")
            pie(name, v, x + w / 2, 2.24, 1.5, "0%")
        for i in range(5):
            text(s, x, y0 + i * row, w, row, [fmt.format(v[i]).replace(".00%", "%") if v[i] else "–"], 16, NAVY, align=al, name=f"{name} {names[i]}")
        text(s, x, y0 + 5 * row + 0.02, w, 0.4, [fmt.format(v[0] + v[4])], 16, NAVY, True, al, f"{name} total stocks")
    box(s, 0.8, 6.27, W - 1.6, 0.5, PALE, "Result box", shade=True)
    text(s, 0.8, 6.27, W - 1.6, 0.5, ["Our portfolio is closest to Balanced"], 20, NAVY, name="Result")


def axis_style(ax, size, fmt, title=None):
    ax.tick_labels.font.size, ax.tick_labels.font.color.rgb = Pt(size), rgb(NAVY)
    ax.tick_labels.number_format, ax.tick_labels.number_format_is_linked = fmt, False
    ax.format.line.color.rgb = rgb(SKY)
    if title:
        ax.has_title = True
        ax.axis_title.text_frame.text = title
        f = ax.axis_title.text_frame.paragraphs[0].runs[0].font
        f.size, f.bold, f.color.rgb = Pt(15), True, rgb(BLUE)


def beta_method():
    s = content("How We Calculated Beta")
    ws = sheet_rows("Weekly Returns")
    head = {c.value: c.column - 1 for c in ws[2]}
    pts = [(r[head["BIST 100"]], r[head["ASELS"]]) for r in ws.iter_rows(min_row=4, values_only=True)
           if isinstance(r[head["ASELS"]], float) and isinstance(r[head["BIST 100"]], float)]
    beta = next(q[5].value for q in sheet_rows("Beta").iter_rows() if q[1].value == "ASELS")
    mx, my = (sum(q[i] for q in pts) / len(pts) for i in (0, 1))
    slope = sum((a - mx) * (b - my) for a, b in pts) / sum((a - mx) ** 2 for a, _ in pts)
    assert abs(slope - beta) < 1e-9, (slope, beta)
    # left: four steps
    for i, step in enumerate(["Weekly prices", "Weekly returns", "Market index", "Beta = slope of the line"]):
        y = 1.6 + i * 1.3
        box(s, 0.8, y, 4.9, 1.15, "FFFFFF", f"Step {i + 1}", PALE)
        c = s.shapes.add_shape(MSO_SHAPE.OVAL, Inches(1.05), Inches(y + 0.275), Inches(0.6), Inches(0.6))
        c.name = f"Step number {i + 1}"; c.fill.solid(); c.fill.fore_color.rgb = rgb(NAVY); c.line.fill.background(); flat(c)
        text(s, 1.0, y + 0.275, 0.7, 0.6, [str(i + 1)], 20, "FFFFFF", True, name=f"Number {i + 1}")
        text(s, 1.8, y + 0.275, 3.85, 0.6, [step], 24, NAVY, True, PP_ALIGN.LEFT)
    # right: example, every point is one week
    x, w = 6.0, 6.53
    box(s, x, 1.6, w, 5.05, "FFFFFF", "Example box", PALE)
    text(s, x + 0.15, 1.68, 3.6, 0.55, ["Example: ASELSAN"], 22, NAVY, True, PP_ALIGN.LEFT)
    box(s, x + w - 2.15, 1.75, 1.95, 0.55, PALE, "Beta box")
    text(s, x + w - 2.15, 1.75, 1.95, 0.55, [f"Beta = {beta:.2f}"], 22, NAVY, True)
    cd = XyChartData(number_format="0%")
    ser = cd.add_series("ASELSAN")
    for a, b in pts:
        ser.add_data_point(a, b)
    gf = s.shapes.add_chart(XL_CHART_TYPE.XY_SCATTER, Inches(x + 0.1), Inches(2.35), Inches(w - 0.25), Inches(4.25), cd)
    gf.name = "ASELSAN and BIST 100"
    ch = gf.chart
    ch.has_legend = ch.has_title = False
    q = ch.plots[0].series[0]
    q.format.line.fill.background()
    q.marker.style, q.marker.size = XL_MARKER_STYLE.CIRCLE, 6
    q.marker.format.fill.solid(); q.marker.format.fill.fore_color.rgb = rgb(SKY)
    q.marker.format.line.color.rgb = rgb(BLUE)
    q._element.find(qn("c:xVal")).addprevious(parse_xml(
        '<c:trendline xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
        f'<c:spPr><a:ln w="38100" cap="rnd"><a:solidFill><a:srgbClr val="{NAVY}"/></a:solidFill><a:prstDash val="solid"/></a:ln></c:spPr>'
        '<c:trendlineType val="linear"/><c:dispRSqr val="0"/><c:dispEq val="0"/></c:trendline>'))
    for ax, title in ((ch.category_axis, "BIST 100 weekly return"), (ch.value_axis, "ASELSAN weekly return")):
        axis_style(ax, 12, "0%", title)
        ax.has_major_gridlines = False
        ax.tick_label_position = XL_TICK_LABEL_POSITION.LOW
    lim = lambda k: (math.floor(min(q[k] for q in pts) * 20) / 20, math.ceil(max(q[k] for q in pts) * 20) / 20)
    for ax, k, step in ((ch.category_axis, 0, 0.05), (ch.value_axis, 1, 0.1)):
        ax.minimum_scale, ax.maximum_scale = (math.floor(lim(k)[0] / step + 1e-9) * step, math.ceil(lim(k)[1] / step - 1e-9) * step)
        ax.major_unit = step


def beta_chart():
    s = content("Stock Betas – 14.12.2026")
    rows = [q for q in sheet_rows("Beta").iter_rows(min_row=5, max_col=8, values_only=True)]
    nm = {"ASELS": "ASELSAN", "TUPRS": "TÜPRAŞ", "YKBNK": "Yapı Kredi", "AKBNK": "Akbank", "BIMAS": "BİM",
          "NVDA": "NVIDIA", "SPCX": "SpaceX", "INTC": "Intel"}
    st = sorted([(q[5], nm[q[1]], q[2]) for q in rows if q[1] in nm])
    avg = {q[0]: q[5] for q in rows if q[0] and "average" in q[0]}
    cd = CategoryChartData(number_format="0.00")
    cd.categories = [n for _, n, _ in st]
    cd.add_series("Beta", [b for b, _, _ in st])
    box(s, 0.8, 1.6, 8.5, 5.05, "FFFFFF", "Chart box", PALE)
    gf = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(0.9), Inches(2.15), Inches(8.3), Inches(4.45), cd)
    gf.name = "Beta chart"
    ch = gf.chart
    ch.has_legend = ch.has_title = False
    pl = ch.plots[0]; pl.gap_width = 45; pl.has_data_labels = True
    pie_labels(pl.series[0], 18, "0.00", {i for i, q in enumerate(st) if q[2] == "BIST 100"})
    tr, us = CAT["Turkish stocks (BIST)"], CAT["US stocks"]
    for i, (_, _, idx) in enumerate(st):
        f = pl.series[0].points[i].format.fill
        f.solid(); f.fore_color.rgb = rgb(tr if idx == "BIST 100" else us)
    axis_style(ch.category_axis, 14, "General")
    va = ch.value_axis
    axis_style(va, 14, '[=1]"Market = 1";0')
    va.minimum_scale, va.maximum_scale, va.major_unit = 0, 2.5, 1
    va.has_major_gridlines = True
    va.major_gridlines.format.line.color.rgb = rgb(SKY); va.major_gridlines.format.line.width = Pt(1.5)
    va.format.line.fill.background()
    for x, c, n in ((1.1, tr, "Turkish stocks (BIST 100)"), (4.4, us, "US stocks (S&P 500)")):
        box(s, x, 1.82, 0.24, 0.24, c, f"Colour {n}")
        text(s, x + 0.27, 1.71, 2.9, 0.46, [n], 16, NAVY, align=PP_ALIGN.LEFT)
    for i, (k, lab, fill, col) in enumerate([("Stock portfolio average", "Average beta", NAVY, "FFFFFF"),
                                             ("Turkish stocks average", "Turkish stocks", PALE, NAVY),
                                             ("US stocks average", "US stocks", PALE, NAVY)]):
        y = 1.6 + i * 1.75
        box(s, 9.6, y, 2.93, 1.55, fill, f"Box {lab}")
        text(s, 9.6, y + 0.12, 2.93, 0.85, [f"{avg[k]:.2f}"], 44, col, True)
        text(s, 9.6, y + 0.95, 2.93, 0.45, [lab], 18, col)


def developments():
    s = content("Recent Developments in Our Companies")
    # (icon, company, number, what it is, our expectation); sources: last slide of scripts/deck.js
    data = [("shield-halved", "ASELSAN", "$30.7 billion", "record order backlog", "More sales"),
            ("gas-pump", "TÜPRAŞ", "₺68.7 billion", "Q3 net profit", "Strong profit"),
            ("cart-shopping", "BİM", "+52%", "Q3 net profit", "Stable demand for food"),
            ("building-columns", "Yapı Kredi", "+10%", "9-month profit", "Low price can rise"),
            ("building-columns", "Akbank", "+18%", "9-month profit", "Low price can rise"),
            ("microchip", "NVIDIA", "+103%", "Q3 sales", "More demand for AI chips"),
            ("rocket", "SpaceX", "+161%", "Q3 sales", "Fast growth"),
            ("microchip", "Intel", "–29%", "price after Q3 report", "Price recovery")]
    w, h, gx, gy = 2.76, 2.45, 0.23, 0.2
    for i, (ic, name, big, small, exp) in enumerate(data):
        x, y = 0.8 + (i % 4) * (w + gx), 1.6 + (i // 4) * (h + gy)
        box(s, x, y, w, h, "FFFFFF", f"Card {name}", PALE)
        icon(s, ic, x + 0.48, y + 0.43, 0.58, PALE)
        text(s, x + 0.8, y + 0.15, w - 0.85, 0.56, [name], 20, NAVY, True, PP_ALIGN.LEFT)
        text(s, x, y + 0.8, w, 0.6, [big], 28, NAVY, True)
        text(s, x, y + 1.35, w, 0.4, [small], 15, BLUE)
        box(s, x + 0.12, y + 1.88, w - 0.24, 0.45, PALE, f"Expectation box {name}")
        text(s, x + 0.12, y + 1.88, w - 0.24, 0.45, [exp], 15, NAVY, True)


def choices():
    s = content("Financial Markets and Our Choices")
    groups, _ = read_portfolio("Beginning Portfolio")
    sh = {c: v for c, v, _ in groups}
    pc = lambda *k: f"{sum(sh[c] for c in k):.2%}".replace(".00%", "%")
    # (share, name, sentences); *...* = bold
    data = [(pc("TL fixed income"), "TL fixed income",
             "The Turkish policy rate is 36%, so we expect TL interest to beat inflation. "
             "That is why we chose *a Treasury bill and a TL deposit.*"),
            (pc("Foreign currency (USD)"), "USD",
             "The US interest rate went up, so we expect the USD to rise against the TL. "
             "That is why we chose *a USD account.*"),
            (pc("Precious metals"), "Precious metals",
             "Inflation in Turkey is about 30%, so we want to protect our money. "
             "That is why we chose *gold and silver.*"),
            (pc("Turkish stocks (BIST)", "US stocks"), "Stocks",
             "Most of our companies reported growth, so we expect stock prices to rise. "
             "That is why we chose *5 Turkish and 3 US stocks.*")]
    h, lw = 1.16, 2.5
    for i, (share, name, words) in enumerate(data):
        y = 1.6 + i * (h + 0.14)
        box(s, 0.8, y, W - 1.6, h, "FFFFFF", f"Row {name}", PALE)
        text(s, 0.85, y + 0.12, lw, 0.58, [share], 30, NAVY, True)
        text(s, 0.85, y + 0.66, lw, 0.38, [name], 16, BLUE)
        b = text(s, 0.8 + lw + 0.2, y, W - 1.6 - lw - 0.4, h, [""], 20, NAVY, align=PP_ALIGN.LEFT, name=f"Reason {name}")
        first, second = words.split(" That is why ")
        for j, line in enumerate((first, "That is why " + second)):
            q = b.text_frame.paragraphs[0] if j == 0 else b.text_frame.add_paragraph()
            for old in q.runs:
                q._p.remove(old._r)
            for k, part in enumerate(line.split("*")):
                if part:
                    r = q.add_run(); r.text = part
                    r.font.size, r.font.bold, r.font.color.rgb = Pt(20), k % 2 == 1, rgb(NAVY)


def read_ratios():
    """Fiscal year 2025: company names, {ratio: [values]}"""
    ws = sheet_rows("Financial Ratios")
    top = next(q[0].row for q in ws.iter_rows(max_col=1) if q[0].value == "Ratios – fiscal year 2025")
    names = [ws.cell(top, c).value for c in range(2, 10)]
    return names, {ws.cell(k, 1).value: [ws.cell(k, c).value for c in range(2, 10)] for k in range(top + 1, top + 11)}


def ratios():
    s = content("Financial Ratios of Our Companies")
    names, R = read_ratios()
    pct, one, two = "{:.1%}", "{:.1f}", "{:.2f}"
    G = [("Liquidity", [("Current ratio", two), ("Quick ratio", two)]),
         ("Activity", [("Inventory turnover", one)]),
         ("Debt", [("Debt ratio", pct), ("Times interest earned", one)]),
         ("Profitability", [("Gross profit margin", pct), ("Net profit margin", pct), ("Return on assets (ROA)", pct), ("Return on equity (ROE)", pct)]),
         ("Market", [("Price / earnings (P/E)", one)])]
    assert sorted(x for _, v in G for x, _ in v) == sorted(R)
    cols = [1.5, 2.45] + [0.973] * 8
    g = s.shapes.add_table(11, 10, Inches(0.8), Inches(1.5), Inches(sum(cols)), Inches(0.44 * 11))
    g.name = "Ratio table"
    tb = g.table
    g._element.graphic.graphicData.tbl.tblPr.find(qn("a:tableStyleId")).text = "{2D5ABB26-0587-4C30-8999-92F81FD0307C}"
    tb.horz_banding = False
    g._element.graphic.graphicData.tbl.tblPr.insert(0, parse_xml(SHADOW))
    for i, w in enumerate(cols):
        tb.columns[i].width = Inches(w)
    for q in tb.rows:
        q.height = Inches(0.44)
    L, C = PP_ALIGN.LEFT, PP_ALIGN.CENTER
    for i, h in enumerate(["", "Ratio"] + names):
        cell(tb.cell(0, i), h, 14, "FFFFFF", True, L if i < 2 else C, NAVY, NAVY, 0.1 if i < 2 else 0.02)
    y = 1
    for group, items in G:
        y0 = y
        for m, (name, fmt) in enumerate(items):
            line = SKY if m == len(items) - 1 else None
            cell(tb.cell(y, 0), group if m == 0 else "", 14, BLUE, True, L, line=line if len(items) == 1 or m else SKY, margin=0.1)
            cell(tb.cell(y, 1), name, 14, align=L, line=line, margin=0.1)
            for i, v in enumerate(R[name]):
                v = fmt.format(v).replace("-", "–") if isinstance(v, (int, float)) else v
                cell(tb.cell(y, 2 + i), v, 14, align=C, line=line, margin=0.02)
            y += 1
        if y - y0 > 1:
            tb.cell(y0, 0).merge(tb.cell(y - 1, 0))
    text(s, 0.8, 6.42, W - 1.6, 0.34, ["Year 2025 (NVIDIA: year to January 2026).  P/E: price on 14.12.2026.  Some ratios are not used for banks (–)."], 12, BLUE, align=L, name="Note")


def roe_chart():
    s = content("Return on Equity (ROE) – 2025")
    names, R = read_ratios()
    us_names = {"NVIDIA", "SpaceX", "Intel"}
    st = sorted(zip(R["Return on equity (ROE)"], names), reverse=True)
    tr, us = CAT["Turkish stocks (BIST)"], CAT["US stocks"]
    cd = CategoryChartData(number_format="0.0%")
    cd.categories = [n for _, n in st]
    cd.add_series("ROE", [v for v, _ in st])
    box(s, 0.8, 1.6, W - 1.6, 5.05, "FFFFFF", "Chart box", PALE)
    gf = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(0.9), Inches(2.15), Inches(W - 1.8), Inches(4.45), cd)
    gf.name = "ROE chart"
    ch = gf.chart
    ch.has_legend = ch.has_title = False
    pl = ch.plots[0]; pl.gap_width = 45; pl.has_data_labels = True
    pie_labels(pl.series[0], 20, "0.0%", set())
    pl.series[0].data_labels.position = XL_LABEL_POSITION.OUTSIDE_END
    pl.series[0].data_labels.font.color.rgb = rgb(NAVY)
    pl.series[0].invert_if_negative = False
    for i, (_, n) in enumerate(st):
        f = pl.series[0].points[i].format.fill
        f.solid(); f.fore_color.rgb = rgb(us if n in us_names else tr)
    axis_style(ch.category_axis, 18, "General")
    ch.category_axis.tick_label_position = XL_TICK_LABEL_POSITION.LOW
    ch.value_axis.visible = False
    ch.value_axis.has_major_gridlines = False
    ch.value_axis.minimum_scale, ch.value_axis.maximum_scale = -0.25, 0.9
    for x, c, n in ((1.1, tr, "Turkish stocks"), (3.4, us, "US stocks")):
        box(s, x, 1.82, 0.24, 0.24, c, f"Colour {n}")
        text(s, x + 0.27, 1.71, 2.0, 0.46, [n], 16, NAVY, align=PP_ALIGN.LEFT)


def debt():
    s = content("How Will We Pay Our Debt on May 6th?")
    v = {q[0]: q[3] for q in sheet_rows("USD Debt Plan").iter_rows(max_col=5, values_only=True) if q[0]}
    acc, total, owe = v["USD bank account"], v["Total USD assets"], v["Debt to pay on 06.05.2027 ($)"]
    fall = v["US stock drop that ends the surplus"]
    # left: pie of our USD assets
    parts = [("USD account", acc, "FFE27A"), ("Intel", v["Intel (INTC)"], "3FA9F5"),
             ("NVIDIA", v["NVIDIA (NVDA)"], "7FC6F9"), ("SpaceX", v["SpaceX (SPCX)"], "B9DFFB")]
    assert abs(sum(q[1] for q in parts) - total) < 1e-6
    bw = 4.9
    box(s, 0.8, 1.6, bw, 5.05, "FFFFFF", "Pie box", PALE)
    text(s, 0.8, 1.68, bw, 0.5, ["Our USD assets"], 22, NAVY, True)
    cd = CategoryChartData(number_format='"$"#,##0')
    cd.categories = [q[0] for q in parts]
    cd.add_series("USD assets", [q[1] for q in parts])
    d = 3.4
    gf = s.shapes.add_chart(XL_CHART_TYPE.PIE, Inches(0.8 + (bw - d) / 2), Inches(2.2), Inches(d), Inches(d), cd)
    gf.name = "USD assets pie"
    ch = gf.chart
    ch.has_legend = ch.has_title = False
    pl = ch.plots[0]; pl.has_data_labels = True
    for i, q in enumerate(parts):
        pt = pl.series[0].points[i]
        pt.format.fill.solid(); pt.format.fill.fore_color.rgb = rgb(q[2])
        pt.format.line.color.rgb = rgb("FFFFFF"); pt.format.line.width = Pt(2)
    pie_labels(pl.series[0], 14, '"$"#,##0', set())
    dl = pl.series[0].data_labels
    dl.show_category_name, dl.position = True, XL_LABEL_POSITION.CENTER
    sep = dl._element.find(qn("c:showBubbleSize"))
    sep.addnext(parse_xml('<c:separator xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart">\n</c:separator>'))
    for x, lab, val in ((0.8, "We have", total), (0.8 + bw / 2, "We owe", owe)):
        text(s, x, 5.62, bw / 2, 0.36, [lab], 16, BLUE)
        text(s, x, 5.93, bw / 2, 0.55, [f"${val:,.0f}"], 26, NAVY, True, name=f"{lab} value")
    # right: the three questions
    rows = [("Do we have enough USD right now?", [f"Yes, on paper. Our USD assets are ${total:,.0f}.", f"But only ${acc:,.0f} is cash. The rest is in US stocks."]),
            ("Which security will be sold for USD?", ["NVIDIA, SpaceX and Intel, before May 6th.", "They are in USD, so we do not need to change TL."]),
            ("Will we buy USD later?", [f"Only if US stocks fall more than {fall:.1%}.", "Then we will buy the missing USD with our TL deposit."])]
    x, w, h = 0.8 + bw + 0.25, W - 1.6 - bw - 0.25, 1.55
    for i, (quest, ans) in enumerate(rows):
        y = 1.6 + i * (h + 0.2)
        box(s, x, y, w, h, "FFFFFF", f"Row {i + 1}", PALE)
        text(s, x + 0.15, y + 0.12, w - 0.3, 0.48, [quest], 20, BLUE, align=PP_ALIGN.LEFT)
        text(s, x + 0.15, y + 0.6, w - 0.3, 0.8, ans, 18, NAVY, align=PP_ALIGN.LEFT, name=f"Answer {i + 1}")


def future():
    s = content("Our Future Expectations")
    rows = [("USD", "We expect the USD to gain value against the TL in general, because inflation in Turkey is higher than "
                    "in the US. Our debt is also in USD, so holding USD now protects us."),
            ("Stocks", "We expect our stocks to rise, because most of our companies are growing. If our US stocks rise, "
                       "we will have more USD than we need for the debt."),
            ("Gold and silver", "We hold gold and silver to protect our money from inflation. We do not expect a quick profit "
                                "from them, and we do not plan to sell them for the debt."),
            ("TL fixed income", "We expect TL interest to stay above inflation. We will renew the TL deposit, because it is our "
                                "backup for the debt. We will keep the Treasury bill until 06.10.2027.")]
    h = 1.16
    for i, (name, words) in enumerate(rows):
        y = 1.6 + i * (h + 0.14)
        box(s, 0.8, y, W - 1.6, h, "FFFFFF", f"Row {name}", PALE)
        text(s, 1.0, y, 2.4, h, [name], 22, BLUE, align=PP_ALIGN.LEFT)
        text(s, 3.4, y, W - 4.35, h, [words], 18, NAVY, align=PP_ALIGN.LEFT, name=f"Expectation {name}")


def thanks():
    s = big_title("Thank You for Listening")
    s.shapes.title.top = Inches(1.45)   # centred above the waves


cover()
company()
pie_slide()
beginning()
risks()
profiles()
beta_method()
beta_chart()
developments()
choices()
ratios()
roe_chart()
debt()
future()
thanks()

# Speaker notes in slide order, one line per sentence (Presenter View). About 6 minutes in total.
NOTES = [
    """Hello everyone.
Today we will present our Financial Management term paper.""",
    """We own a freight forwarder company.
We have 7 million TL in the bank.
We also have a debt of 30,000 dollars, and we must pay it on May 6th, 2027.
Our task is to invest our money and plan this payment.""",
    """We bought our portfolio on December 14th.
The biggest part is TL fixed income, about 36 percent.
Turkish stocks are about 21 percent, and US stocks are about 14 percent.
Gold and silver are 20 percent, and US dollars are about 9 percent.""",
    """This table shows everything we bought, with the price, quantity and value. The total is 7 million TL.
We put the most money in the Treasury bill, about 29 percent, because its return is fixed.
We put about 300,000 TL in almost every stock. That is why most of them are about 4.3 percent.
We did not want to depend on one company.
Intel is a little higher, 5.7 percent, because we expect its price to recover.""",
    """We chose eight stocks from two countries and from different sectors.
No stock is more than 6 percent of our portfolio, so one bad company cannot hurt us too much.
War and inflation can affect all our investments, but not in the same way.
That is why we also have fixed income, dollars, gold and silver.""",
    """Here we compare our portfolio with four risk profiles.
Our portfolio is closest to the balanced profile.
Our safer part is 44 percent, and in the balanced profile it is 50 percent.
We have fewer stocks, but we also have 20 percent in gold and silver.""",
    """We calculated the betas ourselves in Excel, with weekly prices.
We compared the weekly returns of each stock with the weekly returns of its market index.
We used the BIST 100 for Turkish stocks and the S&P 500 for US stocks.
The slope of the line gives us the beta.
We put the ASELSAN chart here as an example. Its beta is 0.93.""",
    """Our average beta is 1.38, so our stocks are riskier than the market.
This risk comes mostly from our US stocks. Their average is 1.92.
Our Turkish stocks are close to the market, with 1.02.
TÜPRAŞ is our safest stock here, and Intel is the riskiest.""",
    """These are the recent developments in our companies.
ASELSAN has a record order backlog, so we expect more sales.
BİM, TÜPRAŞ and the two banks reported good profits.
NVIDIA and SpaceX are growing very fast. Of course, we looked at their sales, not at the personal lives of their CEOs.
NVIDIA and Intel both make chips, but we chose them for different reasons.
We chose NVIDIA for its growth. Intel's price fell 29 percent after its report, so we chose it for a recovery.""",
    """Now, the financial markets and our choices.
Interest rates in Turkey are high, so we chose a Treasury bill and a TL deposit.
We expect the dollar to rise, and our debt is in dollars, so we opened a dollar account.
Inflation is high, so we chose gold and silver to protect our money.
Most of our companies are growing, so we chose these stocks.""",
    """These are the financial ratios of our companies for 2025.
NVIDIA is the strongest one. It has high profit and low debt.
BİM and TÜPRAŞ have low profit margins, but they sell their inventory fast.
Our banks look cheap, with a P/E of about 5.
SpaceX and Intel made a loss. We chose them because we expect growth and recovery.""",
    """Here we compare all our companies with one ratio.
NVIDIA is far ahead with 76 percent.
Akbank and Yapı Kredi are the best Turkish stocks, with about 18 percent.
Intel and SpaceX are negative, so they are our risky choices.""",
    """How will we pay our debt?
We have about 31,000 dollars in total, and we owe 30,000 dollars.
But only about 12,000 dollars is cash. The rest is in US stocks.
So we will sell NVIDIA, SpaceX and Intel before May 6th.
If their prices fall too much, we will use our TL deposit to buy the missing dollars.""",
    """These are our future expectations.
We expect the dollar to rise against the TL. We already have dollars, so we are protected.
We also expect our stocks to rise.
We will keep gold and silver to protect our money.
We will renew the TL deposit, because it is our backup for the debt.""",
    """Thank you for listening.""",
]
assert len(NOTES) == len(prs.slides)
for s, note in zip(prs.slides, NOTES):
    s.notes_slide.notes_text_frame.text = note
prs.save(OUT)
