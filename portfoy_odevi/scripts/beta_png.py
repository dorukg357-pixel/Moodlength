"""Beta bar chart as a PNG for the slides. Values are read from the Beta sheet of the workbook."""
import matplotlib; matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.patches import Patch
from openpyxl import load_workbook
XL = "/home/user/Moodlength/portfoy_odevi/Portfolio_Term_Paper.xlsx"
OUT = "/home/user/Moodlength/portfoy_odevi/1_beta_chart_14.12.2026.png"
ws = load_workbook(XL, data_only=True)["Beta"]
rows, avg = [], {}
for r in ws.iter_rows(min_row=5, max_row=20, max_col=7, values_only=True):
    if r[0] is None: continue
    if r[1]: rows.append((r[0], r[2], r[5], r[6]))       # stock, index, beta, weeks
    elif "average" in r[0]: avg[r[0]] = r[5]
bist = sorted([x for x in rows if x[1] == "BIST 100"], key=lambda x: x[2])
us = sorted([x for x in rows if x[1] == "S&P 500"], key=lambda x: x[2])
order = bist + us
y = [len(order) - i + (0.6 if x[1] == "BIST 100" else 0) for i, x in enumerate(order)]
fig, ax = plt.subplots(figsize=(10, 5.8), dpi=200)
cols = ["#1F4E79" if x[1] == "BIST 100" else "#3FA9F5" for x in order]
ax.barh(y, [x[2] for x in order], color=cols, height=0.7)
for yi, x in zip(y, order):
    ax.text(x[2] + 0.03, yi, f"{x[2]:.2f}" + ("  (*)" if x[3] < 52 else ""), va="center", fontsize=12,
            bbox=dict(facecolor="white", edgecolor="none", pad=1), zorder=3)
ax.set_yticks(y); ax.set_yticklabels([x[0] for x in order], fontsize=12)
ax.axvline(1, color="#444444", ls="--", lw=1, zorder=0)
ax.text(1.02, min(y) - 0.75, "β = 1 (market)", ha="left", fontsize=10, color="#444444")
ax.set_xlim(0, 2.6); ax.set_ylim(min(y) - 0.9, max(y) + 0.6)
ax.set_xlabel("Beta", fontsize=12)
for s in ("top", "right"): ax.spines[s].set_visible(False)
ax.legend(handles=[Patch(color="#1F4E79", label=f"Turkish stocks vs BIST 100 (average {avg['Turkish stocks average']:.2f})"),
                   Patch(color="#3FA9F5", label=f"US stocks vs S&P 500 (average {avg['US stocks average']:.2f})")],
          loc="upper right", frameon=False, fontsize=11)
fig.suptitle("Stock Betas – 14.12.2026", fontsize=18, fontweight="bold", x=0.02, ha="left")
ax.set_title(f"Average beta of our stock portfolio: {avg['Stock portfolio average']:.2f}",
             fontsize=13, color="#333333", loc="left")
fig.text(0.01, 0.005, "Weekly returns, 14.12.2024 – 14.12.2026. Source: Yahoo Finance. "
         "(*) SpaceX: only 27 weeks of data since it was listed in June 2026.", fontsize=9, color="#555555")
fig.tight_layout(rect=(0, 0.03, 1, 1)); fig.savefig(OUT, bbox_inches="tight")
print([(x[0], round(x[2], 2)) for x in order], {k: round(v, 2) for k, v in avg.items()})
