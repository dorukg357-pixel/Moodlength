"""Builds the assignment workbook with live Excel formulas and native Excel charts."""
import json, pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.chart import PieChart, BarChart, LineChart, ScatterChart, Reference, Series
from openpyxl.chart.trendline import Trendline
import numpy as np
from openpyxl.chart.label import DataLabelList, DataLabel
from openpyxl.chart.series import DataPoint
from openpyxl.utils import get_column_letter as L

D = "/tmp/claude-0/s/955201227762/scratchpad/data/"
OUT = "/home/user/Moodlength/portfoy_odevi/Portfolio_Term_Paper.xlsx"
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
for i, (cat, rr) in enumerate(sub_rows.items(), 7):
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
cols = ["5B8C2A", "F2C200", "E08A1E", "1F4E79", "3FA9F5", "9E9E9E"]
s = pie.series[0]
for i, cc in enumerate(cols):
    pt = DataPoint(idx=i); pt.graphicalProperties.solidFill = cc
    pt.graphicalProperties.line.solidFill = "FFFFFF"; s.dPt.append(pt)
s.dLbls = DataLabelList(); s.dLbls.showPercent = True; s.dLbls.showVal = False
s.dLbls.showCatName = False; s.dLbls.showSerName = False; s.dLbls.showLeaderLines = True
s.dLbls.numFmt = "0.0%"; s.dLbls.showLegendKey = False
s.dLbls.dLbl = [DataLabel(idx=5, showVal=False, showPercent=False, showCatName=False, showSerName=False, showLegendKey=False)]  # hide the tiny 0.15% cash label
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
wp = wb.create_sheet("Weekly Prices"); wr = wb.create_sheet("Weekly Returns")
for sh, t in ((wp, "Weekly closing prices (Yahoo Finance, adjusted). Week = Monday of that week."),
              (wr, "Weekly log returns: =LN(this week's price / last week's price)")):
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
                          f"LN('Weekly Prices'!{col}{i}/'Weekly Prices'!{col}{i-1}))").number_format = "0.0000"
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
wb_.merge_cells("A1:I1"); wb_["A1"] = f"Stock Betas and Average Beta – {DATE}"
wb_["A1"].fill = GREEN; wb_["A1"].font = WH; wb_["A1"].alignment = Alignment(horizontal="center")
h = ["Stock", "Ticker", "Market index", "Value (TL)", "Weight in stocks", "Beta", "R²", "Weeks of data", "Comment"]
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
    wb_.cell(i, 7, f"=RSQ({y},{x})").number_format = "0.00"
    wb_.cell(i, 8, f"=COUNT({y})")
    wb_.cell(i, 9, f'=IF(F{i}>1.2,"Aggressive (beta > 1.2)",IF(F{i}>=0.8,"Close to market","Defensive (beta < 0.8)"))')
bist = (r0, r0 + 4); us = (r0 + 5, rN)
avg = [("Turkish stocks average", "BIST 100", bist), ("US stocks average", "S&P 500", us),
       ("Stock portfolio average", "", (r0, rN))]
r = rN + 1
for k, (lab, idx, (a, b)) in enumerate(avg):
    wb_.cell(r, 1, lab); wb_.cell(r, 3, idx)
    wb_.cell(r, 4, f"=SUM(D{a}:D{b})").number_format = NUM
    wb_.cell(r, 6, f"=SUMPRODUCT(D{a}:D{b},F{a}:F{b})/SUM(D{a}:D{b})").number_format = "0.00"
    for col in range(1, 10):
        wb_.cell(r, col).font = B
        if k == 0: wb_.cell(r, col).border = Border(top=med)
    r += 1
for col in range(1, 10): wb_.cell(r - 1, col).border = Border(bottom=med)
SPA = r - 1
r += 1
wb_.cell(r, 1, "Share of stocks in the whole portfolio").font = B
wb_.cell(r, 6, f"=D{SPA}/'Beginning Portfolio'!F{TOT}").number_format = "0.0%"
wb_.cell(r + 1, 1, "Whole portfolio beta (approx.)").font = B
wb_.cell(r + 1, 6, f"=F{SPA}*F{r}").number_format = "0.00"; wb_.cell(r + 1, 6).font = B
for col, w in zip("ABCDEFGHI", [26, 8, 13, 14, 17, 8, 8, 14, 24]): wb_.column_dimensions[col].width = w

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
bar.y_axis.title = "Beta (1 = moves like the market)"; bar.y_axis.scaling.min = 0
bar.y_axis.majorGridlines = None; bar.x_axis.scaling.orientation = "maxMin"
bar.x_axis.delete = False; bar.y_axis.delete = False
bar.height = 9; bar.width = 17
wb_.add_chart(bar, "K4")


# =====================================================================
# Sheet: Price Charts (prices indexed to 100) and Beta Charts (scatter)
# =====================================================================
pc = wb.create_sheet("Price Charts", 2)
pc.merge_cells("A1:R1"); pc["A1"] = "Weekly Prices – Indexed (start = 100)"
pc["A1"].fill = GREEN; pc["A1"].font = WH; pc["A1"].alignment = Alignment(horizontal="center")
DC = 20  # data table starts at column T, right of the charts
pc.cell(2, DC, "Week").font = B
for j, (k, _) in enumerate(series):
    pc.cell(2, DC + 1 + j, k).font = B
for i in range(3, LAST + 1):
    pc.cell(i, DC, f"='Weekly Prices'!A{i}").number_format = "dd.mm.yyyy"
    for j, (k, _) in enumerate(series):
        col = colof[k]; base = first_ret[k] - 1
        pc.cell(i, DC + 1 + j, f"=IF(ISNUMBER('Weekly Prices'!{col}{i}),'Weekly Prices'!{col}{i}/'Weekly Prices'!{col}${base}*100,NA())").number_format = "0.0"
pc.column_dimensions[L(DC)].width = 11

def line_chart(title, keys, colors, anchor):
    # scatter chart with lines and a date axis: each series uses only the weeks it has data for
    ch = ScatterChart(); ch.title = title; ch.height = 9.5; ch.width = 22; ch.scatterStyle = "line"
    d0 = (px.index[0].start_time - pd.Timestamp("1899-12-30")).days
    d1 = (px.index[-1].start_time - pd.Timestamp("1899-12-30")).days
    for k, c in zip(keys, colors):
        j = DC + 1 + [x for x, _ in series].index(k)
        r1 = first_ret[k] - 1
        xs = Reference(pc, min_col=DC, min_row=r1, max_row=LAST)
        ys = Reference(pc, min_col=j, min_row=r1, max_row=LAST)
        ser = Series(ys, xs, title=k)
        ser.graphicalProperties.line.solidFill = c; ser.smooth = False; ser.marker.symbol = "none"
        ser.graphicalProperties.line.width = 28000 if k in ("BIST 100", "S&P 500") else 15000
        if k in ("BIST 100", "S&P 500"): ser.graphicalProperties.line.dashStyle = "dash"
        ch.series.append(ser)
    ch.x_axis.number_format = "mmm yy"; ch.x_axis.scaling.min = d0; ch.x_axis.scaling.max = d1
    ch.x_axis.majorUnit = 91; ch.x_axis.majorGridlines = None
    ch.y_axis.title = "Value (start = 100)"; ch.y_axis.majorGridlines = None
    ch.x_axis.delete = False; ch.y_axis.delete = False; ch.legend.position = "r"
    ch.x_axis.tickLblPos = "low"
    pc.add_chart(ch, anchor)

line_chart("Turkish Stocks vs BIST 100 (14.12.2024 = 100)",
           ["ASELS", "TUPRS", "YKBNK", "AKBNK", "BIMAS", "BIST 100"],
           ["C00000", "E08A1E", "7030A0", "2E75B6", "5B8C2A", "000000"], "A3")
line_chart("US Stocks vs S&P 500 (14.12.2024 = 100; SpaceX: IPO = 100)",
           ["NVDA", "SPCX", "INTC", "S&P 500"],
           ["5B8C2A", "C00000", "2E75B6", "000000"], "A23")

bc = wb.create_sheet("Beta Charts", 3)
bc.merge_cells("A1:P1"); bc["A1"] = "Weekly Returns – Stock vs Market (slope of the line = beta)"
bc["A1"].fill = GREEN; bc["A1"].font = WH; bc["A1"].alignment = Alignment(horizontal="center")
wret = np.log(px).diff()
for n, (name, tk, idx) in enumerate(stocks):
    fr = first_ret[tk]
    y = wret[tk].iloc[fr - 3:].values; x = wret[idx].iloc[fr - 3:].values
    beta = np.cov(y, x)[0, 1] / np.var(x, ddof=1)
    ch = ScatterChart(); ch.title = f"{name}: beta = {beta:.2f}"; ch.style = 13
    ch.height = 7.5; ch.width = 12.5; ch.legend = None
    xs = Reference(wr, min_col=[k for k, _ in series].index(idx) + 2, min_row=fr, max_row=LAST)
    ys = Reference(wr, min_col=[k for k, _ in series].index(tk) + 2, min_row=fr, max_row=LAST)
    ser = Series(ys, xs, title=name)
    ser.marker.symbol = "circle"; ser.marker.size = 5
    col = "1F4E79" if idx == "BIST 100" else "3FA9F5"
    ser.marker.graphicalProperties.solidFill = col; ser.marker.graphicalProperties.line.solidFill = col
    ser.graphicalProperties.line.noFill = True
    ser.trendline = Trendline(trendlineType="linear", dispEq=False, dispRSqr=False)
    ser.trendline.spPr = None
    ch.series.append(ser)
    ch.x_axis.title = f"{idx} weekly return"; ch.y_axis.title = f"{tk} weekly return"
    ch.x_axis.number_format = "0%"; ch.y_axis.number_format = "0%"
    ch.x_axis.majorGridlines = None
    ch.x_axis.delete = False; ch.y_axis.delete = False
    ch.x_axis.tickLblPos = "low"; ch.y_axis.tickLblPos = "low"
    bc.add_chart(ch, f"{'A' if n % 2 == 0 else 'I'}{3 + (n // 2) * 16}")

for sh in wb.worksheets:
    sh.page_setup.orientation = "landscape"; sh.page_setup.fitToWidth = 1; sh.page_setup.fitToHeight = 0
    sh.sheet_properties.pageSetUpPr.fitToPage = True
wb.save(OUT); print("saved", OUT, "prices rows", len(px), first_ret)
