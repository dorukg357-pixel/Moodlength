"""Risk profile pies (our portfolio next to the example profiles of item 2) as a PNG for the slides."""
import matplotlib; matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.patches import Patch
OUT = "/home/user/Moodlength/portfoy_odevi/2_risk_profiles_14.12.2026.png"
cats = [("Turkish stock (BIST)", "#1F4E79"), ("Foreign stock (US)", "#3FA9F5"), ("Bond", "#5B8C2A"),
        ("Short-term investments", "#F2C200"), ("Precious metals", "#E08A1E")]
V = 7_000_000
ours = [1499779.58 / V, 989831.29 / V, 0, (2499637.10 + 599989.66 + 10768.57) / V, 1399993.80 / V]
profiles = [("Conservative", [.14, .06, .50, .30, 0]), ("Our portfolio", ours),
            ("Balanced", [.35, .15, .40, .10, 0]), ("Growth", [.49, .21, .25, .05, 0]),
            ("Aggressive", [.60, .25, .15, 0, 0])]
fig, axes = plt.subplots(1, 5, figsize=(16, 4.6), dpi=200)
for ax, (name, vals) in zip(axes, profiles):
    keep = [(v, c) for v, (_, c) in zip(vals, cats) if v > 0]
    _, _, labels = ax.pie([v for v, _ in keep], colors=[c for _, c in keep], startangle=90, counterclock=False,
           autopct=lambda p: f"{p:.0f}%", pctdistance=0.72,
           wedgeprops=dict(edgecolor="white", linewidth=1.5),
           textprops=dict(color="white", fontsize=11, fontweight="bold"))
    for lab, (_, c) in zip(labels, keep):  # dark text on the light slices
        if c in ("#F2C200", "#3FA9F5"): lab.set_color("#262626")
    stocks = (vals[0] + vals[1]) * 100
    ax.set_title(f"{name}\nstocks: {stocks:.1f}%" if name == "Our portfolio" else f"{name}\nstocks: {stocks:.0f}%",
                 fontsize=13, fontweight="bold" if name == "Our portfolio" else "normal")
    if name == "Our portfolio":
        ax.add_patch(plt.Rectangle((-1.25, -1.25), 2.5, 2.5, fill=False, lw=2, ec="#333333"))
    ax.set_aspect("equal")
fig.legend(handles=[Patch(color=c, label=n) for n, c in cats], loc="lower center", ncol=5,
           frameon=False, fontsize=11)
fig.suptitle("Our Portfolio vs the Example Risk Profiles – 14.12.2026", fontsize=16, fontweight="bold")
fig.tight_layout(rect=(0, 0.08, 1, 0.95)); fig.savefig(OUT, bbox_inches="tight")
print(OUT)
