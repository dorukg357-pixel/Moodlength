"""Stores calculated results next to each formula, so previews and Protected View show real numbers.
Usage: python3 add_cached_values.py <workbook.xlsx> <same workbook recalculated by LibreOffice>"""
import sys, re, zipfile, shutil, html, datetime
from openpyxl import load_workbook
src, calc = sys.argv[1], sys.argv[2]
vals = load_workbook(calc, data_only=True)
names = load_workbook(src).sheetnames
EPOCH = datetime.datetime(1899, 12, 30)
cell_re = re.compile(r'<c r="([A-Z]+\d+)"([^>]*)><f>(.*?)</f><v></v></c>', re.S)
tmp = src + ".tmp"; filled = 0; missing = []; cached = 0

# Charts keep a copy of their data (numCache / strCache). Desktop Excel rebuilds it, but phone and
# quick-look previews draw charts only from this copy, so without it the charts look empty.
from lxml import etree
from openpyxl.utils.cell import range_boundaries
CNS = "http://schemas.openxmlformats.org/drawingml/2006/chart"
def _c(tag): return f"{{{CNS}}}{tag}"
def _values(ref):
    sheet, rng = ref.rsplit("!", 1)
    ws = vals[sheet.strip("'").replace("''", "'")]
    c1, r1, c2, r2 = range_boundaries(rng.replace("$", ""))
    return [ws.cell(r, c).value for r in range(r1, r2 + 1) for c in range(c1, c2 + 1)]
def add_chart_cache(data):
    global cached
    root = etree.fromstring(data)
    for nf in root.iter(_c("numFmt")):  # use our label format, not the cell format
        if nf.get("sourceLinked") is None: nf.set("sourceLinked", "0")
    for ref in root.iter(_c("numRef"), _c("strRef")):
        f = ref.find(_c("f")); v = _values(f.text)
        for old in ref.findall(_c("numCache")) + ref.findall(_c("strCache")): ref.remove(old)
        is_text = any(isinstance(x, str) for x in v)
        if is_text and ref.tag == _c("numRef"):
            ref.tag = _c("strRef")  # text categories belong in a string reference
        cache = etree.Element(_c("strCache" if ref.tag == _c("strRef") else "numCache"))
        if cache.tag == _c("numCache"):
            etree.SubElement(cache, _c("formatCode")).text = "General"
        etree.SubElement(cache, _c("ptCount")).set("val", str(len(v)))
        for i, x in enumerate(v):
            if x is None or (isinstance(x, str) and cache.tag == _c("numCache")): continue
            pt = etree.SubElement(cache, _c("pt")); pt.set("idx", str(i))
            etree.SubElement(pt, _c("v")).text = (str(x) if isinstance(x, str) else repr(float(x)))
        f.addnext(cache); cached += 1
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
with zipfile.ZipFile(src) as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
    for item in zin.infolist():
        data = zin.read(item.filename)
        m = re.fullmatch(r"xl/worksheets/sheet(\d+)\.xml", item.filename)
        if m:
            ws = vals[names[int(m.group(1)) - 1]]
            def fill(mo):
                global filled
                ref, attrs, f = mo.groups(); v = ws[ref].value
                if v is None: v = ""
                if isinstance(v, datetime.datetime): v = (v - EPOCH).days
                if isinstance(v, bool): v = int(v)
                if isinstance(v, str):
                    if v.startswith("#"):
                        if v != "#N/A": missing.append((ws.title, ref, v))
                        filled += 1
                        return f'<c r="{ref}"{attrs} t="e"><f>{f}</f><v>{v}</v></c>'
                    filled += 1
                    return f'<c r="{ref}"{attrs} t="str"><f>{f}</f><v>{html.escape(v, quote=False)}</v></c>'
                filled += 1
                return f'<c r="{ref}"{attrs}><f>{f}</f><v>{repr(float(v))}</v></c>'
            text = data.decode("utf-8"); before = filled
            text = cell_re.sub(fill, text)
            assert filled - before == text.count("<f>"), item.filename  # every formula handled
            data = text.encode("utf-8")
        elif re.fullmatch(r"xl/charts/chart\d+\.xml", item.filename):
            data = add_chart_cache(data)
        zout.writestr(item, data)
shutil.move(tmp, src)
print("formula cells filled:", filled, "errors:", missing, "| chart data copies added:", cached)
