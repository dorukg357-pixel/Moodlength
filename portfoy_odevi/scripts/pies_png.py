"""The two pie images (beginning portfolio, risk profiles). All values and colours come from the workbook."""
import matplotlib; matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.patches import Patch
import pathlib
from openpyxl import load_workbook
H = pathlib.Path(__file__).resolve().parent.parent
wb = load_workbook(H / "Portfolio_Term_Paper.xlsx", data_only=True)
bp, rp = wb["Beginning Portfolio"], wb["Risk Profiles"]
def pie(ax, vals, cols, fmt, fs):
    k = [(v, c) for v, c in zip(vals, cols) if v]
    _, t, lab = ax.pie([v for v, _ in k], colors=[c for _, c in k], startangle=90, counterclock=False, pctdistance=0.7,
        autopct=lambda p: fmt.format(p) if p >= 1 else "", wedgeprops=dict(edgecolor="white", linewidth=1.5), textprops=dict(fontsize=fs, fontweight="bold"))
    for l, (_, c) in zip(lab, k): l.set_color("white" if c in ("#1F4E79", "#5B8C2A") else "#262626")
    ax.set_aspect("equal"); return k
rows = [(bp.cell(r, 9).value, bp.cell(r, 10).value, bp.cell(r, 11).value) for r in range(7, 13)]
cols = ["#1F4E79", "#F2C200", "#FFE27A", "#FFF3C4", "#E08A1E", "#3FA9F5"]
assert [r[0] for r in rows] == ["Turkish stocks (BIST)", "TL fixed income", "Foreign currency (USD)", "Cash", "Precious metals", "US stocks"]
fig, ax = plt.subplots(figsize=(10, 6.2), dpi=200); pie(ax, [r[1] for r in rows], cols, "{:.2f}%", 13)
ax.legend(handles=[Patch(color=c, label=f"{n}: {v:,.0f} TL ({p*100:.2f}%)") for (n, v, p), c in zip(rows, cols)], loc="center left", bbox_to_anchor=(1, 0.5), frameon=False, fontsize=11, title="Yellow colours = short-term investments", title_fontsize=10)
fig.suptitle("Beginning Portfolio – 14.12.2026", fontsize=18, fontweight="bold"); ax.set_title("Total: 7,000,000 TL  |  USD/TRY 51.2330", fontsize=11, color="#555")
fig.tight_layout(); fig.savefig(H / "2_pie_chart_14.12.2026.png", bbox_inches="tight")
names = [rp.cell(r, 2).value for r in range(21, 26)]; RC = ["#1F4E79", "#5B8C2A", "#F2C200", "#E08A1E", "#3FA9F5"]
fig, axes = plt.subplots(1, 5, figsize=(16, 4.6), dpi=200)
for j, ax in enumerate(axes):
    n = rp.cell(20, 5 + 2 * j).value; v = [rp.cell(r, 5 + 2 * j).value or 0 for r in range(21, 26)]; me = n == "Our portfolio"
    pie(ax, v, RC, "{:.2f}%" if me else "{:.0f}%", 11)
    ax.set_title(f"{n}\nstocks: " + (f"{(v[0]+v[4])*100:.2f}%" if me else f"{(v[0]+v[4])*100:.0f}%"), fontsize=13, fontweight="bold" if me else "normal")
    if me: ax.add_patch(plt.Rectangle((-1.2, -1.2), 2.4, 2.4, fill=False, lw=2, ec="#333333"))
fig.legend(handles=[Patch(color=c, label=n) for n, c in zip(names, RC)], loc="lower center", ncol=5, frameon=False, fontsize=11)
fig.suptitle("Our Portfolio vs the Example Risk Profiles – 14.12.2026", fontsize=16, fontweight="bold")
fig.tight_layout(rect=(0, 0.08, 1, 0.95)); fig.savefig(H / "2_risk_profiles_14.12.2026.png", bbox_inches="tight")
