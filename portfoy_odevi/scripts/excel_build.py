"""Builds the assignment workbook with live Excel formulas and native Excel charts."""
import json, pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.chart import PieChart, BarChart, Reference
from openpyxl.chart.label import DataLabelList, DataLabel
from openpyxl.chart.series import DataPoint
from openpyxl.utils import get_column_letter as L

import pathlib, datetime
HERE = pathlib.Path(__file__).resolve().parent.parent
D = str(HERE / "data/weekly") + "/"
OUT = str(HERE / "Portfolio_Term_Paper.xlsx")
DATE = "14.12.2026"
GREEN = PatternFill("solid", fgColor="3DAE2B"); GREY = PatternFill("solid", fgColor="D9D9D9")
LIGHT = PatternFill("solid", fgColor="F2F2F2"); YELLOW = PatternFill("solid", fgColor="FFF2CC")
thin, med = Side(style="thin"), Side(style="medium")
B = Font(bold=True); WH = Font(bold=True, color="FFFFFF", size=13)
NUM, PCT, PRICE = "#,##0.00", "0.00%", "#,##0.00##"

wb = Workbook()
# =====================================================================
# Sheet 1: Beginning portfolio
# =====================================================================
ws = wb.active; ws.title = "Beginning Portfolio"
ws.merge_cells("A1:F1"); ws["A1"] = f"Beginning Portfolio – {DATE}"
ws["A1"].fill = GREEN; ws["A1"].font = WH; ws["A1"].alignment = Alignment(horizontal="center")
info = [("USD/TRY (selling rate, 14.12.2026)", 51.2330, "#,##0.0000"),
        ("Total budget (TL)", 7000000, NUM),
        ("USD debt due 06.05.2027 ($)", 30000, NUM)]
for i, (k, v, f) in enumerate(info, 2):
    ws.cell(i, 1, k).font = B; c = ws.cell(i, 3, v); c.number_format = f; c.fill = YELLOW
FX = "$C$2"
hdr = ["Initial investment", "%", "Price", "Currency", "Quantity", "Value (TL)"]
HR = 6
for i, h in enumerate(hdr, 1):
    c = ws.cell(HR, i, h); c.font = B; c.border = Border(top=thin, bottom=med)
    c.alignment = Alignment(horizontal="left" if i == 1 else "center")

A = [
 ("TL fixed income", [
   ("Treasury bill TRB061027T19", 75.83, "TRY", 26370, "Zero-coupon, matures 06.10.2027. Price per 100 TL face value; 2,637,000 TL face value in total."),
   ("TL time deposit (32 days)", 1, "TRY", 500000, "Example rate: Akbank 32-day deposit, 38.50% (6.12.2026)."),
 ]),
 ("Foreign currency (USD)", [
   ("USD bank account", 1, "USD", 11711, "Saved for the 30,000 USD debt."),
 ]),
 ("Precious metals", [
   ("Gold (gram)", 6058.00, "TRY", 165.07, "Grand Bazaar gram gold price, 14.12.2026."),
   ("Silver (gram)", 70.86, "TRY", 5644.93, "Gram silver price, 14.12.2026."),
 ]),
 ("Turkish stocks (BIST)", [
   ("ASELSAN (ASELS)", 354.50, "TRY", 846, "Closing price 14.12.2026."),
   ("TÜPRAŞ (TUPRS)", 323.25, "TRY", 928, "Closing price 14.12.2026."),
   ("Yapı Kredi (YKBNK)", 31.22, "TRY", 9609, "Closing price 14.12.2026."),
   ("Akbank (AKBNK)", 56.05, "TRY", 5352, "Closing price 14.12.2026."),
   ("BİM (BIMAS)", 388.00, "TRY", 773, "Closing price 14.12.2026."),
 ]),
 ("US stocks", [
   ("NVIDIA (NVDA)", 123.62, "USD", 47, "Nasdaq closing price 14.12.2026 (USD)."),
   ("SpaceX (SPCX)", 146.95, "USD", 39, "Nasdaq closing price 14.12.2026 (USD)."),
   ("Intel (INTC)", 51.86, "USD", 150, "Closing price 14.12.2026 (USD)."),
 ]),
 ("Cash", [
   ("TL cash (leftover)", 1, "TRY", 10768.57, "Money left after buying whole shares."),
 ]),
]
r = HR + 1; first_row = r; sub_rows = {}; asset_rows = {}
# total row position is needed for % formulas -> compute it first
n_rows = sum(len(x[1]) + 3 for x in A)
TOT = first_row + n_rows
for cat, items in A:
    ws.cell(r, 1, cat).font = B
    for col in range(1, 7): ws.cell(r, col).fill = GREY
    r += 1; start = r
    for name, price, cur, qty, note in items:
        ws.cell(r, 1, name).alignment = Alignment(indent=2)
        ws.cell(r, 3, price).number_format = PRICE
        ws.cell(r, 4, cur).alignment = Alignment(horizontal="center")
        ws.cell(r, 5, qty).number_format = "#,##0.##"
        ws.cell(r, 6, f'=ROUND(C{r}*E{r}*IF(D{r}="USD",{FX},1),2)').number_format = NUM
        ws.cell(r, 2, f"=F{r}/$F${TOT}").number_format = PCT
        asset_rows[name] = r; r += 1
    end = r - 1
    ws.cell(r, 1, f"Total {cat}")
    ws.cell(r, 2, f"=SUM(B{start}:B{end})").number_format = PCT
    ws.cell(r, 6, f"=SUM(F{start}:F{end})").number_format = NUM
    for col in range(1, 7):
        ws.cell(r, col).font = B; ws.cell(r, col).border = Border(top=thin, bottom=med)
    sub_rows[cat] = r; r += 2
assert r == TOT, (r, TOT)
ws.cell(TOT, 1, "TOTAL PORTFOLIO VALUE")
ws.cell(TOT, 2, "=" + "+".join(f"B{x}" for x in sub_rows.values())).number_format = PCT
ws.cell(TOT, 6, "=" + "+".join(f"F{x}" for x in sub_rows.values())).number_format = NUM
for col in range(1, 7):
    ws.cell(TOT, col).font = B; ws.cell(TOT, col).border = Border(top=med, bottom=med)
ws.cell(TOT + 1, 1, "Check: budget minus total (should be 0)").font = Font(italic=True, size=9)
ws.cell(TOT + 1, 6, f"=$C$3-F{TOT}").number_format = NUM
for col, w in zip("ABCDEF", [32, 9, 12, 10, 13, 16]): ws.column_dimensions[col].width = w
for name, rr in asset_rows.items():
    for c in (3, 5): ws.cell(rr, c).fill = YELLOW

# category summary + pie chart (to the right)
ws["I6"] = "Category"; ws["J6"] = "Value (TL)"; ws["K6"] = "%"
for c in ("I6", "J6", "K6"): ws[c].font = B; ws[c].border = Border(bottom=med)
# same slice order and colours as the example graph in the assignment; the short-term investments are shades of yellow
PIE = [("Turkish stocks (BIST)", "1F4E79"), ("TL fixed income", "F2C200"), ("Foreign currency (USD)", "FFE27A"),
       ("Cash", "FFF3C4"), ("Precious metals", "E08A1E"), ("US stocks", "3FA9F5")]
assert {c for c, _ in PIE} == set(sub_rows)
for i, (cat, rr) in enumerate([(c, sub_rows[c]) for c, _ in PIE], 7):
    ws.cell(i, 9, cat); ws.cell(i, 10, f"=F{rr}").number_format = NUM
    ws.cell(i, 11, f"=B{rr}").number_format = PCT
last = 6 + len(sub_rows)
ws.cell(last + 1, 9, "Total").font = B
ws.cell(last + 1, 10, f"=SUM(J7:J{last})").number_format = NUM; ws.cell(last + 1, 10).font = B
ws.cell(last + 1, 11, f"=SUM(K7:K{last})").number_format = PCT; ws.cell(last + 1, 11).font = B
ws.column_dimensions["I"].width = 24; ws.column_dimensions["J"].width = 15; ws.column_dimensions["K"].width = 9

pie = PieChart()
pie.title = f"Beginning Portfolio – {DATE}"
pie.add_data(Reference(ws, min_col=10, min_row=6, max_row=last), titles_from_data=True)
pie.set_categories(Reference(ws, min_col=9, min_row=7, max_row=last))
cols = [c for _, c in PIE]
s = pie.series[0]
for i, cc in enumerate(cols):
    pt = DataPoint(idx=i); pt.graphicalProperties.solidFill = cc
    pt.graphicalProperties.line.solidFill = "FFFFFF"; s.dPt.append(pt)
s.dLbls = DataLabelList(); s.dLbls.showPercent = True; s.dLbls.showVal = False
s.dLbls.showCatName = False; s.dLbls.showSerName = False; s.dLbls.showLeaderLines = True
s.dLbls.dLblPos = "outEnd"; s.dLbls.numFmt = "0.00%"; s.dLbls.showLegendKey = False
s.dLbls.dLbl = [DataLabel(idx=3, showVal=False, showPercent=False, showCatName=False, showSerName=False, showLegendKey=False)]  # hide the tiny 0.15% cash label
pie.legend.position = "b"; pie.height = 11; pie.width = 15
ws.add_chart(pie, f"I{last + 3}")

# =====================================================================
# Sheets 3-4: weekly prices and returns (data for beta)
# =====================================================================
END = pd.Timestamp("2026-12-14"); START = pd.Timestamp("2024-12-14")
def load(sym):
    res = json.load(open(D + sym + ".json"))["chart"]["result"][0]
    q = res["indicators"]
    c = q["adjclose"][0]["adjclose"] if "adjclose" in q else q["quote"][0]["close"]
    tz = res["meta"]["exchangeTimezoneName"]  # exchange local time so weeks line up
    idx = pd.to_datetime(res["timestamp"], unit="s", utc=True).tz_convert(tz).tz_localize(None).normalize()
    x = pd.Series(c, idx).dropna()
    x = x[x.index <= END]; x.index = x.index.to_period("W")
    return x[~x.index.duplicated(keep="last")]
series = [("ASELS", "ASELS.IS"), ("TUPRS", "TUPRS.IS"), ("YKBNK", "YKBNK.IS"), ("AKBNK", "AKBNK.IS"),
          ("BIMAS", "BIMAS.IS"), ("BIST 100", "XU100.IS"), ("NVDA", "NVDA"), ("SPCX", "SPCX"),
          ("INTC", "INTC"), ("S&P 500", "%5EGSPC")]
px = pd.concat({k: load(s) for k, s in series}, axis=1)
px = px[px.index.start_time >= START].sort_index()
px.iloc[-1] = pd.Series(json.load(open(HERE / 'data/close_2026-12-14.json')))  # last week ends on 14.12.2026
wp = wb.create_sheet("Weekly Prices"); wr = wb.create_sheet("Weekly Returns")
for sh, t in ((wp, "Weekly closing prices (Yahoo Finance, adjusted). Week = Monday of that week."),
              (wr, "Weekly returns: (this week's price - last week's price) / last week's price")):
    sh["A1"] = t; sh["A1"].font = Font(italic=True)
    sh.cell(2, 1, "Week").font = B
    for j, (k, _) in enumerate(series, 2): sh.cell(2, j, k).font = B
    sh.column_dimensions["A"].width = 12
    sh.freeze_panes = "B3"
for i, (per, row) in enumerate(px.iterrows(), 3):
    wp.cell(i, 1, per.start_time.date()).number_format = "dd.mm.yyyy"
    wr.cell(i, 1, f"='Weekly Prices'!A{i}").number_format = "dd.mm.yyyy"
    for j, (k, _) in enumerate(series, 2):
        v = row[k]
        if pd.notna(v): wp.cell(i, j, float(v)).number_format = "#,##0.00"
        if i > 3:
            col = L(j)
            wr.cell(i, j, f"=IF(OR('Weekly Prices'!{col}{i-1}=\"\",'Weekly Prices'!{col}{i}=\"\"),\"\","
                          f"'Weekly Prices'!{col}{i}/'Weekly Prices'!{col}{i-1}-1)").number_format = "0.00%"
LAST = 2 + len(px)
first_ret = {}
for j, (k, _) in enumerate(series, 2):
    col = px[k]; ok = col.notna().values
    # first row whose price and previous price both exist; check no gaps after it
    idx = [n for n in range(1, len(col)) if ok[n] and ok[n - 1]]
    assert all(ok[idx[0] - 1:]), f"gap in {k}"
    first_ret[k] = 3 + idx[0]

# =====================================================================
# Sheet 2: Beta
# =====================================================================
wb_ = wb.create_sheet("Beta", 1)
wb_.merge_cells("A1:H1"); wb_["A1"] = f"Stock Betas and Average Beta – {DATE}"
wb_["A1"].fill = GREEN; wb_["A1"].font = WH; wb_["A1"].alignment = Alignment(horizontal="center")
h = ["Stock", "Ticker", "Market index", "Value (TL)", "Weight in stocks", "Beta", "Weeks of data", "Comment"]
for i, x in enumerate(h, 1):
    c = wb_.cell(4, i, x); c.font = B; c.border = Border(top=thin, bottom=med)
stocks = [("ASELSAN (ASELS)", "ASELS", "BIST 100"), ("TÜPRAŞ (TUPRS)", "TUPRS", "BIST 100"),
          ("Yapı Kredi (YKBNK)", "YKBNK", "BIST 100"), ("Akbank (AKBNK)", "AKBNK", "BIST 100"),
          ("BİM (BIMAS)", "BIMAS", "BIST 100"), ("NVIDIA (NVDA)", "NVDA", "S&P 500"),
          ("SpaceX (SPCX)", "SPCX", "S&P 500"), ("Intel (INTC)", "INTC", "S&P 500")]
colof = {k: L(j) for j, (k, _) in enumerate(series, 2)}
r0 = 5; rN = r0 + len(stocks) - 1
for i, (name, tk, idx) in enumerate(stocks, r0):
    fr = first_ret[tk]
    y = f"'Weekly Returns'!{colof[tk]}{fr}:{colof[tk]}{LAST}"
    x = f"'Weekly Returns'!{colof[idx]}{fr}:{colof[idx]}{LAST}"
    wb_.cell(i, 1, name); wb_.cell(i, 2, tk); wb_.cell(i, 3, idx)
    wb_.cell(i, 4, f"='Beginning Portfolio'!F{asset_rows[name]}").number_format = NUM
    wb_.cell(i, 5, f"=D{i}/SUM($D${r0}:$D${rN})").number_format = "0.0%"
    wb_.cell(i, 6, f"=SLOPE({y},{x})").number_format = "0.00"
    wb_.cell(i, 7, f"=COUNT({y})").alignment = Alignment(horizontal="center")
    wb_.cell(i, 8, f'=IF(F{i}>1,"More volatile than the market","Less volatile than the market")')
bist = (r0, r0 + 4); us = (r0 + 5, rN)
avg = [("Turkish stocks average", "BIST 100", bist), ("US stocks average", "S&P 500", us),
       ("Stock portfolio average", "", (r0, rN))]
r = rN + 1
for k, (lab, idx, (a, b)) in enumerate(avg):
    wb_.cell(r, 1, lab); wb_.cell(r, 3, idx)
    wb_.cell(r, 4, f"=SUM(D{a}:D{b})").number_format = NUM
    wb_.cell(r, 6, f"=SUMPRODUCT(D{a}:D{b},F{a}:F{b})/SUM(D{a}:D{b})").number_format = "0.00"
    for col in range(1, 9):
        wb_.cell(r, col).font = B
        if k == 0: wb_.cell(r, col).border = Border(top=med)
    r += 1
for col in range(1, 9): wb_.cell(r - 1, col).border = Border(bottom=med)
BR = r
for col, w in zip("ABCDEFGH", [26, 8, 13, 14, 17, 8, 14, 30]): wb_.column_dimensions[col].width = w

bar = BarChart(); bar.type = "bar"; bar.style = 10
bar.title = f"Stock Betas – {DATE}"
bar.add_data(Reference(wb_, min_col=6, min_row=4, max_row=rN), titles_from_data=True)
bar.set_categories(Reference(wb_, min_col=1, min_row=r0, max_row=rN))
bs = bar.series[0]
for i in range(len(stocks)):
    pt = DataPoint(idx=i); pt.graphicalProperties.solidFill = "1F4E79" if i < 5 else "3FA9F5"
    pt.graphicalProperties.line.noFill = True; bs.dPt.append(pt)
bs.dLbls = DataLabelList(); bs.dLbls.showVal = True; bs.dLbls.numFmt = "0.00"
for a in ("showSerName", "showCatName", "showLegendKey", "showPercent"): setattr(bs.dLbls, a, False)
bar.legend = None; bar.gapWidth = 60
bar.y_axis.title = "Beta (1 = market)"; bar.y_axis.scaling.min = 0
bar.y_axis.majorGridlines = None; bar.x_axis.scaling.orientation = "maxMin"
bar.x_axis.delete = False; bar.y_axis.delete = False
bar.height = 9; bar.width = 17
wb_.add_chart(bar, "J4")

# =====================================================================
# Sheet 3: USD Debt Plan (item 6)
# =====================================================================
ud = wb.create_sheet("USD Debt Plan", 2)
BP = "'Beginning Portfolio'!"
ud.merge_cells("A1:E1"); ud["A1"] = "USD Debt Payment Plan – due 06.05.2027"
ud["A1"].fill = GREEN; ud["A1"].font = WH; ud["A1"].alignment = Alignment(horizontal="center")
ud["A3"] = "Debt to pay on 06.05.2027 ($)"; ud["D3"] = f"={BP}$C$4"; ud["D3"].number_format = NUM
ud["A4"] = "USD/TRY on 14.12.2026"; ud["D4"] = f"={BP}$C$2"; ud["D4"].number_format = "#,##0.0000"
ud["A5"] = "Days left until payment"; ud["D5"] = "=DATE(2027,5,6)-DATE(2026,12,14)"; ud["D5"].number_format = "0"
for c in ("A3", "A4", "A5"): ud[c].font = B

def header(row, labels):
    for i, x in enumerate(labels, 1):
        c = ud.cell(row, i, x); c.font = B; c.border = Border(top=thin, bottom=med)
        c.alignment = Alignment(horizontal="left" if i == 1 else "center")

# USD assets today
header(7, ["USD assets on 14.12.2026", "Quantity", "Price ($)", "Value ($)", "% of debt"])
usd_src = [("USD bank account", "USD bank account", None),
           ("NVIDIA (NVDA)", "NVIDIA (NVDA)", "C"), ("SpaceX (SPCX)", "SpaceX (SPCX)", "C"),
           ("Intel (INTC)", "Intel (INTC)", "C")]
r = 8
for label, name, pcol in usd_src:
    ar = asset_rows[name]
    ud.cell(r, 1, label)
    ud.cell(r, 2, f"={BP}E{ar}").number_format = "#,##0"
    ud.cell(r, 3, f"={BP}C{ar}" if pcol else 1).number_format = "#,##0.00"
    ud.cell(r, 4, f"=B{r}*C{r}").number_format = NUM
    ud.cell(r, 5, f"=D{r}/$D$3").number_format = "0.0%"
    r += 1
TU = r
ud.cell(TU, 1, "Total USD assets"); ud.cell(TU, 4, f"=SUM(D8:D{TU-1})").number_format = NUM
ud.cell(TU, 5, f"=D{TU}/$D$3").number_format = "0.0%"
ud.cell(TU + 1, 1, "Surplus (+) / shortfall (–)"); ud.cell(TU + 1, 4, f"=D{TU}-$D$3").number_format = NUM
ud.cell(TU + 2, 1, "USD still needed after the bank account"); ud.cell(TU + 2, 4, "=$D$3-D8").number_format = NUM
ud.cell(TU + 3, 1, "US stock drop that ends the surplus"); ud.cell(TU + 3, 4, f"=D{TU+1}/SUM(D9:D{TU-1})").number_format = "0.0%"
for rr in range(TU, TU + 4):
    for col in range(1, 6):
        ud.cell(rr, col).font = B
        if rr == TU: ud.cell(rr, col).border = Border(top=med)
for col in range(1, 6): ud.cell(TU + 3, col).border = Border(bottom=med)

# Scenarios: what if US stocks fall before May?
S0 = TU + 6
header(S0, ["If US stocks change by", "US stocks ($)", "Total USD ($)", "Surplus / shortfall ($)", "TL needed to buy missing USD"])
for k, chg in enumerate([-0.30, -0.20, -0.10, 0, 0.10], S0 + 1):
    c = ud.cell(k, 1, chg); c.number_format = "+0%;-0%;0%"; c.alignment = Alignment(horizontal="left"); c.fill = YELLOW
    ud.cell(k, 2, f"=SUM($D$9:$D${TU-1})*(1+A{k})").number_format = NUM
    ud.cell(k, 3, f"=$D$8+B{k}").number_format = NUM
    ud.cell(k, 4, f"=C{k}-$D$3").number_format = NUM
    ud.cell(k, 5, f"=MAX(0,-D{k})*$D$4").number_format = NUM
SE = S0 + 5
for col in range(1, 6): ud.cell(SE, col).border = Border(bottom=med)

# Backup source
B0 = SE + 3
header(B0, ["Backup source", "Value (TL)", "", "Value ($) at 51.2330", ""])
dep = asset_rows["TL time deposit (32 days)"]
ud.cell(B0 + 1, 1, "TL time deposit (32 days)")
ud.cell(B0 + 1, 2, f"={BP}F{dep}").number_format = NUM
ud.cell(B0 + 1, 4, f"=B{B0+1}/$D$4").number_format = NUM
for col in range(1, 6): ud.cell(B0 + 1, col).border = Border(bottom=med)
for col, w in zip("ABCDE", [40, 14, 14, 22, 28]): ud.column_dimensions[col].width = w


# =====================================================================
# Sheet: Risk Profiles – our portfolio next to the example profiles of item 2
# =====================================================================
rp = wb.create_sheet("Risk Profiles", 1)
rp.merge_cells("A1:T1"); rp["A1"] = f"Our Portfolio vs the Example Risk Profiles – {DATE}"
rp["A1"].fill = GREEN; rp["A1"].font = WH; rp["A1"].alignment = Alignment(horizontal="center")
for c in range(1, 21): rp.column_dimensions[L(c)].width = 10
cats_rp = [("Turkish stock (BIST)", "1F4E79"), ("Bond", "5B8C2A"), ("Short-term investments", "F2C200"),
           ("Precious metals", "E08A1E"), ("Foreign stock (US)", "3FA9F5")]  # order of the example graph
sr = {k: f"{BP}$B${v}" for k, v in sub_rows.items()}
ours = [f"={sr['Turkish stocks (BIST)']}", None,
        f"={sr['TL fixed income']}+{sr['Foreign currency (USD)']}+{sr['Cash']}",
        f"={sr['Precious metals']}", f"={sr['US stocks']}"]
profiles = [("Conservative", [.14, .50, .30, None, .06]), ("Our portfolio", ours),
            ("Balanced", [.35, .40, .10, None, .15]), ("Growth", [.49, .25, .05, None, .21]),
            ("Aggressive growth", [.60, .15, None, None, .25])]  # None = empty cell (0%, no slice)
T0 = 20  # table under the charts
rp.merge_cells(start_row=T0, start_column=1, end_row=T0, end_column=4)
rp.cell(T0, 1, "Asset class").font = B
for j, (pname, _) in enumerate(profiles):
    c = rp.cell(T0, 5 + 2 * j, pname); c.font = B; c.alignment = Alignment(horizontal="center")
    rp.merge_cells(start_row=T0, start_column=5 + 2 * j, end_row=T0, end_column=6 + 2 * j)
for col in range(1, 15): rp.cell(T0, col).border = Border(top=thin, bottom=med)
for i, (cname, color) in enumerate(cats_rp, T0 + 1):
    rp.cell(i, 1).fill = PatternFill("solid", fgColor=color)
    rp.merge_cells(start_row=i, start_column=2, end_row=i, end_column=4); rp.cell(i, 2, cname)
    for j, (pname, vals) in enumerate(profiles):
        c = rp.cell(i, 5 + 2 * j, vals[i - T0 - 1]); c.number_format = "0.00%" if pname == "Our portfolio" else "0%"
        c.alignment = Alignment(horizontal="center")
        rp.merge_cells(start_row=i, start_column=5 + 2 * j, end_row=i, end_column=6 + 2 * j)
        if pname == "Our portfolio": c.font = B
TS = T0 + len(cats_rp) + 1
rp.merge_cells(start_row=TS, start_column=2, end_row=TS, end_column=4); rp.cell(TS, 2, "Total stocks").font = B
for j in range(len(profiles)):
    colL = L(5 + 2 * j)
    c = rp.cell(TS, 5 + 2 * j, f"={colL}{T0+1}+{colL}{T0+5}"); c.number_format = "0.00%" if j == 1 else "0%"; c.font = B
    c.alignment = Alignment(horizontal="center")
    rp.merge_cells(start_row=TS, start_column=5 + 2 * j, end_row=TS, end_column=6 + 2 * j)
for col in range(1, 15): rp.cell(TS, col).border = Border(top=thin, bottom=med)

for j, (pname, _) in enumerate(profiles):
    pc_ = PieChart(); pc_.title = pname; pc_.legend = None
    pc_.add_data(Reference(rp, min_col=5 + 2 * j, min_row=T0 + 1, max_row=T0 + len(cats_rp)))
    pc_.set_categories(Reference(rp, min_col=2, min_row=T0 + 1, max_row=T0 + len(cats_rp)))
    s_ = pc_.series[0]
    for i, (_, color) in enumerate(cats_rp):
        pt = DataPoint(idx=i); pt.graphicalProperties.solidFill = color
        pt.graphicalProperties.line.solidFill = "FFFFFF"; s_.dPt.append(pt)
    # same simple label setup as the main pie chart; zero classes are empty cells, so they get no slice or label
    s_.dLbls = DataLabelList(); s_.dLbls.showPercent = True; s_.dLbls.showVal = False
    s_.dLbls.showCatName = False; s_.dLbls.showSerName = False; s_.dLbls.showLegendKey = False
    s_.dLbls.numFmt = "0.00%" if pname == "Our portfolio" else "0%"; s_.dLbls.dLblPos = "outEnd"
    pc_.height = 7.5; pc_.width = 7.6
    rp.add_chart(pc_, f"{L(1 + 4 * j)}3")


# correlation between the two stock markets (diversification)
wb_.cell(BR + 1, 1, "Correlation of BIST 100 and S&P 500 (weekly returns)").font = B
wb_.cell(BR + 1, 6, f"=CORREL('Weekly Returns'!{colof['BIST 100']}4:{colof['BIST 100']}{LAST},'Weekly Returns'!{colof['S&P 500']}4:{colof['S&P 500']}{LAST})").number_format = "0.00"

# =====================================================================
# Sheet: Financial Ratios (item 4)
# =====================================================================
fr_ = wb.create_sheet("Financial Ratios")
FD = HERE / "data/financials"
def fin(sym):
    res = json.load(open(FD / f"{sym}.json"))["timeseries"]["result"]; o = {}
    for x in res:
        t = x["meta"]["type"][0]; o[t] = {e["asOfDate"][:4]: e["reportedValue"]["raw"] for e in x.get(t, []) if e}
        if o[t]: o[t]["last"] = [e for e in x[t] if e][-1]["reportedValue"]["raw"]
    return o
firms = [("ASELSAN", "ASELS.IS", "ASELSAN (ASELS)", 0), ("TÜPRAŞ", "TUPRS.IS", "TÜPRAŞ (TUPRS)", 0), ("BİM", "BIMAS.IS", "BİM (BIMAS)", 0),
         ("NVIDIA", "NVDA", "NVIDIA (NVDA)", 1), ("SpaceX", "SPCX", "SpaceX (SPCX)", 0), ("Intel", "INTC", "Intel (INTC)", 0),
         ("Yapı Kredi", "YKBNK.IS", "Yapı Kredi (YKBNK)", 0), ("Akbank", "AKBNK.IS", "Akbank (AKBNK)", 0)]
BANK = {"Yapı Kredi", "Akbank"}
fr_.merge_cells("A1:I1"); fr_["A1"] = "Financial Statement Analysis – Financial Ratios"
fr_["A1"].fill = GREEN; fr_["A1"].font = WH; fr_["A1"].alignment = Alignment(horizontal="center")
RAT = ["Current ratio", "Quick ratio", "Inventory turnover", "Debt ratio", "Times interest earned", "Gross profit margin", "Net profit margin", "Return on assets (ROA)", "Return on equity (ROE)", "Price / earnings (P/E)"]
FORM = ["Current assets / current liabilities", "(Current assets - inventory) / current liabilities", "Cost of goods sold / inventory", "Total liabilities / total assets", "EBIT / interest expense", "Gross profit / sales", "Net income / sales", "Net income / total assets", "Net income / equity", "Price per share / earnings per share"]
RF = ["0.00", "0.00", "0.0", "0.0%", "0.0", "0.0%", "0.0%", "0.0%", "0.0%", "0.0"]
ACC = [("Sales", None), ("Cost of goods sold", "annualCostOfRevenue"), ("Gross profit", "annualGrossProfit"), ("EBIT", "annualEBIT"), ("Interest expense", "annualInterestExpense"),
       ("Net income", "annualNetIncomeCommonStockholders"), ("Current assets", "annualCurrentAssets"), ("Inventory", "annualInventory"), ("Current liabilities", "annualCurrentLiabilities"),
       ("Total assets", "annualTotalAssets"), ("Total liabilities", None), ("Equity", "annualStockholdersEquity")]
def heads(row, first, extra=None):
    for i, x in enumerate([first] + [f[0] for f in firms] + ([extra] if extra else []), 1):
        c = fr_.cell(row, i, x); c.font = B; c.border = Border(top=thin, bottom=med); c.alignment = Alignment(horizontal="left" if i in (1, 10) else "center")
FINS = {f[1]: fin(f[1]) for f in firms}
IN0 = {2025: 33, 2024: 49}   # first data rows of the statement blocks
PE0 = 65
for yr, top in ((2025, 4), (2024, 18)):
    heads(top, f"Ratios – fiscal year {yr}", "Formula")
    b = IN0[yr]; row = {a[0]: b + i for i, a in enumerate(ACC)}
    for i, (nm, fm, nf) in enumerate(zip(RAT, FORM, RF)):
        if i == 9 and yr == 2024: continue
        rr = top + 1 + i; fr_.cell(rr, 1, nm); fr_.cell(rr, 10, fm)
        for j, (f, sym, pn, off) in enumerate(firms, 2):
            c = L(j); R = lambda a: f"{c}{row[a]}"
            bank_na = f in BANK and i in (0, 1, 2, 4, 5, 6)
            miss = yr == 2024 and i == 99
            fx_ = [f"={R('Current assets')}/{R('Current liabilities')}", f"=({R('Current assets')}-{R('Inventory')})/{R('Current liabilities')}",
                   f"={R('Cost of goods sold')}/{R('Inventory')}", f"={R('Total liabilities')}/{R('Total assets')}", f"={R('EBIT')}/{R('Interest expense')}",
                   f"={R('Gross profit')}/{R('Sales')}", f"={R('Net income')}/{R('Sales')}", f"={R('Net income')}/{R('Total assets')}", f"={R('Net income')}/{R('Equity')}",
                   f'=IF({c}{PE0+4}>0,{c}{PE0+1}/{c}{PE0+4},"loss")'][i]
            x = fr_.cell(rr, j, "–" if bank_na else fx_); x.number_format = nf; x.alignment = Alignment(horizontal="center")
    for col in range(1, 11): fr_.cell(rr if yr == 2025 else top + 9, col).border = Border(bottom=med)
    heads(b - 1, f"Statement data {yr} (billion, TL or $)")
    for a, key in ACC:
        fr_.cell(row[a], 1, a)
        for j, (f, sym, pn, off) in enumerate(firms, 2):
            o = FINS[sym]; y = str(yr + off); c = L(j)   # NVIDIA fiscal year ends in January of the next year
            if a == "Sales": v = None if f in BANK else f"={c}{row['Cost of goods sold']}+{c}{row['Gross profit']}"
            elif a == "Total liabilities":
                v = o["annualTotalLiabilitiesNetMinorityInterest"].get(y)
                if v is None: v = o["annualTotalAssets"][y] - o["annualStockholdersEquity"][y]
            else: v = None if f in BANK and a in ("EBIT", "Interest expense") else o[key].get(y)
            if isinstance(v, (int, float)): v = v / 1e9
            x = fr_.cell(row[a], j, v if v is not None else "–"); x.number_format = "#,##0.00"; x.alignment = Alignment(horizontal="center")
heads(PE0, "P/E data (price 14.12.2026)")
SH = {"TUPRS.IS": 1926795598}   # Yahoo's last value is 100 times too high
for k, lab in enumerate(["Price per share", "Net income, last 12 months (billion)", "Number of shares (billion)", "Earnings per share (EPS)"], 1):
    fr_.cell(PE0 + k, 1, lab)
    for j, (f, sym, pn, off) in enumerate(firms, 2):
        c = L(j); o = FINS[sym]
        v = [f"={BP}C{asset_rows[pn]}", o["trailingNetIncomeCommonStockholders"]["last"] / 1e9, SH.get(sym, o["quarterlyOrdinarySharesNumber"]["last"]) / 1e9, f"={c}{PE0+2}/{c}{PE0+3}"][k - 1]
        x = fr_.cell(PE0 + k, j, v); x.number_format = "#,##0.00"; x.alignment = Alignment(horizontal="center")
fr_.column_dimensions["A"].width = 38; fr_.column_dimensions["J"].width = 46
for c in "BCDEFGHI": fr_.column_dimensions[c].width = 12
fr_.freeze_panes = "B4"

# =====================================================================
# Sheet: Ending Portfolio (item 5)
# =====================================================================
EP = json.load(open(HERE / "data/end_prices.json")); ed = datetime.date.fromisoformat(EP["date"]); EDS = ed.strftime("%d.%m.%Y")
en = wb.create_sheet("Ending Portfolio")
en.merge_cells("A1:I1"); en["A1"] = f"Ending Portfolio – {EDS}" + ("" if EP["final"] else "  (INTERIM – final prices on 28.12.2026)")
en["A1"].fill = GREEN; en["A1"].font = WH; en["A1"].alignment = Alignment(horizontal="center")
for i, (k, v, f) in enumerate([("Date", ed, "dd.mm.yyyy"), (f"USD/TRY ({EDS})", EP["fx"], "#,##0.0000"), ("Treasury bill yearly compound yield", 0.4065, PCT), ("TL deposit yearly interest rate", 0.385, PCT)], 2):
    en.cell(i, 1, k).font = B; c = en.cell(i, 3, v); c.number_format = f; c.fill = YELLOW
for i, h_ in enumerate(["Investment", "%", "Price", "Currency", "Quantity", "Value (TL)", "Beginning value (TL)", "Gain / loss (TL)", "Return"], 1):
    c = en.cell(7, i, h_); c.font = B; c.border = Border(top=thin, bottom=med); c.alignment = Alignment(horizontal="left" if i == 1 else "center")
KEY = {"Gold (gram)": "GOLD", "Silver (gram)": "SILVER"}
OFF = 1; ET = TOT + OFF     # same rows as the beginning sheet, one lower
for cat, items in A:
    rows = [asset_rows[x[0]] + OFF for x in items]
    en.cell(rows[0] - 1, 1, cat).font = B
    for col in range(1, 10): en.cell(rows[0] - 1, col).fill = GREY
    for (name, price, cur, qty, _), rr in zip(items, rows):
        b = rr - OFF
        en.cell(rr, 1, name).alignment = Alignment(indent=2)
        tk = KEY.get(name) or (name.split("(")[-1].rstrip(")") if name.split("(")[-1].rstrip(")") in EP["price"] else None)
        if name.startswith("Treasury"): v = "=ROUND(100/(1+$C$4)^((DATE(2027,10,6)-$C$2)/365),2)"
        elif name.startswith("TL time"): v = "=1+$C$5*($C$2-DATE(2026,12,14))/365"
        else: v = EP["price"][tk] if tk else 1
        x = en.cell(rr, 3, v); x.number_format = "0.0000" if name.startswith("TL time") else PRICE
        if tk: x.fill = YELLOW
        en.cell(rr, 4, cur).alignment = Alignment(horizontal="center")
        en.cell(rr, 5, f"={BP}E{b}").number_format = "#,##0.##"
        en.cell(rr, 6, f'=ROUND(C{rr}*E{rr}*IF(D{rr}="USD",$C$3,1),2)').number_format = NUM
        en.cell(rr, 7, f"={BP}F{b}").number_format = NUM
    s_, e_ = rows[0], rows[-1]; t_ = e_ + 1
    en.cell(t_, 1, f"Total {cat}")
    for col in (6, 7): en.cell(t_, col, f"=SUM({L(col)}{s_}:{L(col)}{e_})").number_format = NUM
    for rr in rows + [t_]:
        en.cell(rr, 2, f"=F{rr}/$F${ET}").number_format = PCT
        en.cell(rr, 8, f"=F{rr}-G{rr}").number_format = "+#,##0.00;-#,##0.00;0.00"
        en.cell(rr, 9, f"=H{rr}/G{rr}").number_format = "+0.00%;-0.00%;0.00%"
    for col in range(1, 10): en.cell(t_, col).font = B; en.cell(t_, col).border = Border(top=thin, bottom=med)
en.cell(ET, 1, "TOTAL PORTFOLIO VALUE")
subs = [v + OFF for v in sub_rows.values()]
for col in (6, 7): en.cell(ET, col, "=" + "+".join(f"{L(col)}{x}" for x in subs)).number_format = NUM
en.cell(ET, 2, f"=F{ET}/$F${ET}").number_format = PCT
en.cell(ET, 8, f"=F{ET}-G{ET}").number_format = "+#,##0.00;-#,##0.00;0.00"; en.cell(ET, 9, f"=H{ET}/G{ET}").number_format = "+0.00%;-0.00%;0.00%"
for col in range(1, 10): en.cell(ET, col).font = B; en.cell(ET, col).border = Border(top=med, bottom=med)
en.cell(ET + 2, 1, "USD assets ($)").font = B
en.cell(ET + 2, 6, "=" + "+".join(f"C{asset_rows[n]+OFF}*E{asset_rows[n]+OFF}" for n in ("USD bank account", "NVIDIA (NVDA)", "SpaceX (SPCX)", "Intel (INTC)"))).number_format = NUM
en.cell(ET + 3, 1, "USD assets / 30,000 $ debt").font = B; en.cell(ET + 3, 6, f"=F{ET+2}/{BP}$C$4").number_format = "0.0%"
for col, w in zip("ABCDEFGHI", [36, 9, 12, 10, 13, 16, 20, 17, 10]): en.column_dimensions[col].width = w
en["K7"] = "Category"; en["L7"] = "Gain / loss (TL)"
for c in ("K7", "L7"): en[c].font = B; en[c].border = Border(bottom=med)
for i, (cat, rr) in enumerate(sub_rows.items(), 8):
    en.cell(i, 11, cat); en.cell(i, 12, f"=H{rr+OFF}").number_format = "+#,##0;-#,##0;0"
en.column_dimensions["K"].width = 24; en.column_dimensions["L"].width = 16
gb = BarChart(); gb.type = "col"; gb.style = 10; gb.title = f"Gain / Loss by Category – {EDS}"
gb.add_data(Reference(en, min_col=12, min_row=7, max_row=13), titles_from_data=True); gb.set_categories(Reference(en, min_col=11, min_row=8, max_row=13))
gb.legend = None; gb.gapWidth = 60; gb.x_axis.delete = False; gb.y_axis.delete = False; gb.x_axis.tickLblPos = "low"
gs = gb.series[0]; gs.graphicalProperties.solidFill = "1F4E79"; gs.invertIfNegative = False
gs.dLbls = DataLabelList(); gs.dLbls.showVal = True
for a in ("showSerName", "showCatName", "showLegendKey", "showPercent"): setattr(gs.dLbls, a, False)
gb.height = 9; gb.width = 18; en.add_chart(gb, "K16")

ORDER = ["Beginning Portfolio", "Risk Profiles", "Beta", "Financial Ratios", "Ending Portfolio", "USD Debt Plan", "Weekly Prices", "Weekly Returns"]
wb._sheets = [wb[n] for n in ORDER]
for sh in wb.worksheets:
    sh.page_setup.orientation = "landscape"; sh.page_setup.fitToWidth = 1; sh.page_setup.fitToHeight = 0
    sh.sheet_properties.pageSetUpPr.fitToPage = True
wb.save(OUT); print("saved", OUT, "prices rows", len(px), first_ret)
