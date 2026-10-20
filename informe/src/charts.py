import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np

BLUE = "#0B3C8C"; LIGHT = "#7FA3D6"; GREY = "#9AA3AE"; DARK = "#2E3A4A"; RED = "#B23A3A"; GREEN = "#2E7D4F"
plt.rcParams.update({"font.family": "DejaVu Sans", "font.size": 9, "axes.spines.top": False, "axes.spines.right": False,
                     "axes.edgecolor": "#444", "axes.titleweight": "bold", "axes.titlesize": 10})

def save(fig, name):
    fig.tight_layout(); fig.savefig(name, dpi=200); plt.close(fig)

# Fig 1 - operating income composition 2022-2025 (restated series, EUR m)
years = ["2022", "2023", "2024", "2025"]
turnover = [25.930, 12.585, 8.614, 2.298]
other = [2.436, 5.875, 1.698, 1.448]
gains = [71.038, 12.323, 78.206, 18.006]
otherres = [0, 0, 0.801, 3.396]
fig, ax = plt.subplots(figsize=(6.4, 3.6))
x = np.arange(4)
b1 = ax.bar(x, turnover, color=BLUE, label="Net turnover")
b2 = ax.bar(x, other, bottom=turnover, color=LIGHT, label="Other operating income")
bot = np.array(turnover) + np.array(other)
b3 = ax.bar(x, gains, bottom=bot, color=GREY, label="Gains on asset disposals")
bot2 = bot + np.array(gains)
b4 = ax.bar(x, otherres, bottom=bot2, color=DARK, label="Other results")
tot = bot2 + np.array(otherres)
for i, t in enumerate(tot):
    ax.text(i, t + 1.5, f"{t:.1f}", ha="center", fontsize=8.5, fontweight="bold")
ax.set_xticks(x); ax.set_xticklabels(years); ax.set_ylabel("EUR million"); ax.set_ylim(0, 110)
ax.set_title("Composition of reported income (economic value generated), 2022-2025 (EUR m)")
ax.legend(frameon=False, fontsize=8, loc="upper right", ncol=2)
save(fig, "fig1_income.png")

# Fig 2 - net result 2021-2025
yrs = ["2021", "2022", "2023", "2024", "2025"]
nr = [-40.629, 3.914, -62.166, 21.574, -22.239]
fig, ax = plt.subplots(figsize=(6.4, 3.2))
cols = [RED if v < 0 else BLUE for v in nr]
ax.bar(yrs, nr, color=cols)
ax.axhline(0, color="#444", lw=0.8)
for i, v in enumerate(nr):
    ax.text(i, v + (2 if v >= 0 else -5), f"{v:+.1f}", ha="center", fontsize=8.5)
ax.set_ylabel("EUR million"); ax.set_title("Reported net result, 2021-2025 (EUR m)"); ax.set_ylim(-75, 35)
save(fig, "fig2_netresult.png")

# Fig 3 - headcount
hy = ["2022", "2023", "2024", "2025"]; hc = [355, 367, 172, 147]
fig, ax = plt.subplots(figsize=(6.4, 3.0))
ax.plot(hy, hc, marker="o", color=BLUE, lw=2)
for i, v in enumerate(hc):
    ax.text(i, v + 12, str(v), ha="center", fontsize=9, fontweight="bold")
ax.set_ylim(0, 420); ax.set_ylabel("Employees at year-end"); ax.set_title("Group headcount at year-end, 2022-2025")
ax.annotate("Quantum carve-out (2024)\nand perimeter change", xy=(2, 172), xytext=(1.3, 280), fontsize=8,
            arrowprops=dict(arrowstyle="->", color="#444"))
save(fig, "fig3_headcount.png")

# Fig 4 - cumulative MW sold to Equitix platform
deals = ["Jun-Jul 2024\nMareas I+II\n(100 MW, 100%)", "Jul 2024\nLas Tadeas +\nLa Herrada\n(~91 MW, 90%)",
         "Oct-Dec 2025\nEl Castillar +\nJoluga\n(87 MW, maj.)", "Apr 2026\nCanales Sur\n(91 MW, maj.)"]
mw = [100, 91, 87, 91]; cum = np.cumsum(mw)
fig, ax = plt.subplots(figsize=(6.4, 3.4))
ax.bar(range(4), mw, color=LIGHT, label="MW in transaction")
ax.plot(range(4), cum, marker="o", color=BLUE, lw=2, label="Cumulative MW transferred")
for i, c in enumerate(cum):
    ax.text(i, c + 10, f"{c}", ha="center", fontsize=9, fontweight="bold", color=BLUE)
ax.set_xticks(range(4)); ax.set_xticklabels(deals, fontsize=7.5); ax.set_ylabel("MW (wind)"); ax.set_ylim(0, 430)
ax.set_title("Wind MW transferred to the Equitix platform, 2024-2026")
ax.legend(frameon=False, fontsize=8, loc="upper left")
save(fig, "fig4_equitix.png")

# Fig 5 - key ratios
fig, ax = plt.subplots(figsize=(6.4, 3.0))
labels = ["Disposal gains /\noperating income", "Net turnover /\noperating income", "Net result /\noperating income"]
v24 = [88.4, 9.7, 24.4]; v25 = [82.8, 10.6, -102.2]
xx = np.arange(3); w = 0.36
ax.bar(xx - w/2, v24, w, color=LIGHT, label="2024"); ax.bar(xx + w/2, v25, w, color=BLUE, label="2025")
ax.axhline(0, color="#444", lw=0.8)
for i in range(3):
    ax.text(xx[i]-w/2, v24[i] + (3 if v24[i] >= 0 else -9), f"{v24[i]:.1f}%", ha="center", fontsize=8)
    ax.text(xx[i]+w/2, v25[i] + (3 if v25[i] >= 0 else -9), f"{v25[i]:.1f}%", ha="center", fontsize=8)
ax.set_xticks(xx); ax.set_xticklabels(labels, fontsize=8); ax.set_ylabel("%"); ax.set_ylim(-125, 110)
ax.set_title("Income quality ratios, 2024 vs 2025"); ax.legend(frameon=False, fontsize=8)
save(fig, "fig5_ratios.png")
print("ok")
