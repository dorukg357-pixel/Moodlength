"""Stores calculated results next to each formula, so previews and Protected View show real numbers.
Usage: python3 add_cached_values.py <workbook.xlsx> <same workbook recalculated by LibreOffice>"""
import sys, re, zipfile, shutil, html, datetime
from openpyxl import load_workbook
src, calc = sys.argv[1], sys.argv[2]
vals = load_workbook(calc, data_only=True)
names = load_workbook(src).sheetnames
EPOCH = datetime.datetime(1899, 12, 30)
cell_re = re.compile(r'<c r="([A-Z]+\d+)"([^>]*)><f>(.*?)</f><v></v></c>', re.S)
tmp = src + ".tmp"; filled = 0; missing = []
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
        zout.writestr(item, data)
shutil.move(tmp, src)
print("formula cells filled:", filled, "errors:", missing)
