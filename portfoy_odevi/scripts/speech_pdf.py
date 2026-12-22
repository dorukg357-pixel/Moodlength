"""Writes the speaker notes of the deck to a separate PDF (speech text only)."""
import json, pathlib, subprocess
from xml.sax.saxutils import escape
from pptx import Presentation
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle as PS
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import KeepTogether, Paragraph, SimpleDocTemplate
H = pathlib.Path(__file__).resolve().parent.parent
def font(st): return subprocess.run(["fc-match", "-f", "%{file}", f"Carlito:style={st}"], capture_output=True, text=True).stdout
pdfmetrics.registerFont(TTFont("R", font("Regular"))); pdfmetrics.registerFont(TTFont("B", font("Bold")))
T = PS("t", fontName="B", fontSize=20, leading=26, spaceAfter=10, textColor="#12344D")
HD = PS("h", fontName="B", fontSize=13, leading=17, spaceBefore=10, spaceAfter=3, textColor="#1F4E79")
P = PS("p", fontName="R", fontSize=12.5, leading=17.5)
final = json.load(open(H / "data/end_prices.json"))["final"]
out = [Paragraph("Portfolio Term Paper – Speech", T)]
for i, s in enumerate(Presentation(H / "Portfolio_Term_Paper.pptx").slides, 1):
    t = next(x for x in s.placeholders if "TITLE" in str(x.placeholder_format.type)).text_frame.text
    if t == "Sources": continue
    n = s.notes_slide.notes_text_frame.text
    ask = 'Use this slide only if the professor asks. '
    if ask in n: n = n.replace(ask, ''); t += '  [only if the professor asks]'
    if not final and any(k in n for k in ("18.12.2026", "It is now")): t += "  [numbers change on 28.12]"
    out.append(KeepTogether([Paragraph(escape(f"{i}. {t}"), HD), Paragraph(escape(n), P)]))
def num(c, d): c.setFont("R", 10); c.drawCentredString(A4[0] / 2, 28, str(d.page))
SimpleDocTemplate(str(H / "Speech.pdf"), pagesize=A4, leftMargin=57, rightMargin=57, topMargin=50, bottomMargin=50, title="Portfolio Term Paper - Speech").build(out, onFirstPage=num, onLaterPages=num)
