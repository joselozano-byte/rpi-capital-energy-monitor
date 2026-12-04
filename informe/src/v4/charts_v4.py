import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np

BLUE = "#0B3C8C"; LIGHT = "#7FA3D6"; GREY = "#9AA3AE"; DARK = "#2E3A4A"; RED = "#B23A3A"
plt.rcParams.update({"font.family": "DejaVu Sans", "font.size": 9, "axes.spines.top": False, "axes.spines.right": False,
                     "axes.edgecolor": "#444", "axes.titleweight": "bold", "axes.titlesize": 10})

# Figure 7 — components of the FY2024 consolidated result (EUR m)
items = [("Gains on disposal of assets", 78.206), ("Net turnover", 8.614), ("Other operating income", 1.698),
         ("Other results", 0.801), ("Financial income", 3.078), ("Supplies", -1.918), ("Personnel expenses", -6.583),
         ("Other operating expenses", -12.009), ("D&A and impairment (net)", -3.152), ("Equity-method result", -0.169),
         ("Financial expenses", -61.656), ("Income tax (income)", 14.725), ("Net result 2024", 21.574)]
fig, ax = plt.subplots(figsize=(7.0, 3.9))
names = [i[0] for i in items][::-1]; v = [i[1] for i in items][::-1]
cols = [BLUE if n == "Net result 2024" else (LIGHT if val >= 0 else RED) for n, val in zip(names, v)]
ax.barh(names, v, color=cols)
for i, val in enumerate(v):
    ax.text(val + (1.2 if val >= 0 else -1.2), i, f"{val:+.1f}" if names[i] != "Net result 2024" else f"{val:.1f}",
            va="center", ha="left" if val >= 0 else "right", fontsize=8)
ax.axvline(0, color="#444", lw=0.8); ax.set_xlim(-75, 95); ax.set_xlabel("EUR million")
ax.set_title("Components of the FY2024 consolidated result (EUR m)")
fig.tight_layout(); fig.savefig("fig7_bridge.png", dpi=200); plt.close(fig)

# Figure 8 — debt, net debt, equity and cash 2023 vs 2024 (EUR m)
cats = ["Gross financial debt", "Net financial debt", "Total liabilities", "Net equity", "Cash and equivalents"]
v23 = [383.305, 353.523, 482.009, -59.850, 29.782]
v24 = [300.950, 299.222, 338.998, -18.919, 1.728]
fig, ax = plt.subplots(figsize=(7.0, 3.3))
xx = np.arange(len(cats)); w = 0.36
ax.bar(xx - w/2, v23, w, color=LIGHT, label="31 Dec 2023"); ax.bar(xx + w/2, v24, w, color=BLUE, label="31 Dec 2024")
for i in range(len(cats)):
    for dx, v in ((-w/2, v23[i]), (w/2, v24[i])):
        ax.text(xx[i] + dx, v + (6 if v >= 0 else -22), f"{v:.1f}", ha="center", fontsize=7.5)
ax.axhline(0, color="#444", lw=0.8)
ax.set_xticks(xx); ax.set_xticklabels(cats, fontsize=8); ax.set_ylabel("EUR million"); ax.set_ylim(-90, 540)
ax.set_title("Consolidated balance-sheet aggregates, 2023 vs 2024 (EUR m)"); ax.legend(frameon=False, fontsize=8)
fig.tight_layout(); fig.savefig("fig8_balance.png", dpi=200); plt.close(fig)
print("ok")
