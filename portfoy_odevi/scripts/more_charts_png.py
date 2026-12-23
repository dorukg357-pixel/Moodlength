"""ROE and gain/loss charts as PNG. All values come from the workbook."""
import matplotlib; matplotlib.use("Agg")
import matplotlib.pyplot as plt, json, pathlib
from openpyxl import load_workbook
H = pathlib.Path(__file__).resolve().parent.parent
wb = load_workbook(H / "Portfolio_Term_Paper.xlsx", data_only=True)
def clean(ax, keep):
    for s in ("top", "right", "left", "bottom"): ax.spines[s].set_visible(s == keep)
# 4: return on equity
ws = wb["Financial Ratios"]; heads = [(r, str(ws.cell(r, 1).value)) for r in range(1, 32)]
def roe(y):
    top = next(r for r, t in heads if t == f"Ratios – fiscal year {y}")
    r = next(r for r, t in heads if r > top and t.startswith("Return on equity"))
    return {ws.cell(top, c).value: ws.cell(r, c).value for c in range(2, 10)}
a, b = roe(2024), roe(2025); n = sorted(b, key=lambda k: -b[k])
fig, ax = plt.subplots(figsize=(11, 5.8), dpi=200)
for off, d, col, y in ((-.2, a, "#3FA9F5", "2024"), (.2, b, "#1F4E79", "2025")):
    ax.bar([i + off for i in range(8)], [d[k] * 100 for k in n], .38, color=col, label=y)
    for i, k in enumerate(n):
        v = d[k] * 100; ax.text(i + off, v + (1 if v >= 0 else -1), f"{v:.1f}%", ha="center", va="bottom" if v >= 0 else "top", fontsize=10)
ax.axhline(0, color="#444", lw=.8); ax.set_xticks(range(8)); ax.set_xticklabels(n, fontsize=12); ax.tick_params(length=0); ax.set_yticks([]); ax.set_ylim(-26, 100); clean(ax, None)
ax.legend(frameon=False, fontsize=12, loc="upper right"); ax.set_title("Return on Equity (ROE) – 2024 and 2025", fontsize=16, fontweight="bold", pad=12)
fig.tight_layout(); fig.savefig(H / "4_roe_chart.png", bbox_inches="tight")
# 5: gain / loss of each asset
ep = json.load(open(H / "data/end_prices.json")); date = ".".join(reversed(ep["date"].split("-"))); ws = wb["Ending Portfolio"]; it = []
for r in ws.iter_rows(min_row=8, max_col=9, values_only=True):
    if r[0] == "TOTAL PORTFOLIO VALUE": tot = r; break
    if r[0] and r[5] is not None and not r[0].startswith(("Total", "TL cash")): it.append((r[0].replace(" TRB061027T19", "").split(" (")[0], r[8] * 100))
it.sort(key=lambda x: x[1]); lo, hi = min(0, it[0][1]), it[-1][1]; pad = (hi - lo) * .01
fig, ax = plt.subplots(figsize=(11, 6.2), dpi=200)
ax.barh([x[0] for x in it], [x[1] for x in it], color=["#B3261E" if x[1] < 0 else "#5B8C2A" for x in it], height=.65)
for i, (_, v) in enumerate(it): ax.text(v + (pad if v >= 0 else -pad), i, f"{v:+.1f}%", va="center", ha="left" if v >= 0 else "right", fontsize=11)
ax.axvline(0, color="#444", lw=.8); ax.set_xlim(lo - (hi - lo) * .09, hi + (hi - lo) * .09); ax.set_xticks([]); ax.tick_params(length=0, labelsize=12); clean(ax, None)
fig.suptitle(f"Return of Each Asset: 14.12.2026 – {date}" + ("" if ep["final"] else "  (INTERIM)"), fontsize=16, fontweight="bold")
ax.set_title(f"Total portfolio: 7,000,000 TL → {tot[5]:,.0f} TL ({tot[8]*100:+.2f}%)", fontsize=12, color="#555")
fig.tight_layout(); fig.savefig(H / "5_gain_loss_chart.png", bbox_inches="tight")
