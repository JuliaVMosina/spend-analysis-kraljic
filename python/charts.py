"""Portfolio chart: labelled Kraljic matrix (run analysis.py first)."""
import os

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import pandas as pd

HERE = os.path.dirname(__file__)
k = pd.read_csv(os.path.join(HERE, "..", "data", "processed", "category_kraljic.csv"))
OUT = os.path.join(HERE, "..", "assets")
os.makedirs(OUT, exist_ok=True)
COL = {"Strategic": "#1A4A9A", "Leverage": "#0F766E", "Bottleneck": "#B91C1C", "Non-critical": "#94A3B8"}

POS = {  # label positions (x, y, ha) chosen by hand so that labels do not overlap
    "PCBA / EMS": (3.55, 4.5, "center"), "Chipsets (SoC)": (4.65, 4.7, "center"),
    "Memory (DRAM / eMMC)": (3.95, 4.0, "left"),
    "Power supplies": (2.15, 4.92, "center"), "Logistics & freight": (2.45, 4.58, "left"),
    "IT hardware & software": (1.8, 3.9, "center"), "Remote controls": (2.15, 3.48, "center"),
    "Plastic enclosures": (2.48, 3.86, "left"),
    "Wi-Fi / RF modules": (4.18, 2.9, "left"), "Tuner modules": (3.88, 2.6, "left"),
    "Certification & testing": (3.28, 2.2, "left"),
    "Marketing & events": (1.04, 2.86, "left"), "Packaging": None,
    "Consulting & services": (1.3, 2.5, "left"), "Cables": (1.78, 2.7, "left"),
    "Facilities & maintenance (MRO)": (1.03, 2.17, "left"), "Temporary staff": (1.38, 1.86, "left"),
    "Metal parts": (1.8, 2.0, "left"), "Connectors": (2.22, 2.0, "left"),
    "Travel": (1.27, 1.7, "left"), "Office supplies": (1.07, 1.0, "left"),
}
fig, ax = plt.subplots(figsize=(11, 7.2), dpi=150)
for x0, x1, y0, y1, q in [(1, 3, 3, 5.25, "Leverage"), (3, 5, 3, 5.25, "Strategic"),
                          (1, 3, 0.75, 3, "Non-critical"), (3, 5, 0.75, 3, "Bottleneck")]:
    ax.add_patch(plt.Rectangle((x0, y0), x1 - x0, y1 - y0, color=COL[q], alpha=0.06, lw=0))
TAG = [(1.04, 3.06, "left", "bottom", "LEVERAGE — use buying power", "Leverage"),
       (3.04, 3.06, "left", "bottom", "STRATEGIC — partnership & continuity", "Strategic"),
       (2.96, 0.8, "right", "bottom", "NON-CRITICAL — simplify", "Non-critical"),
       (4.96, 0.8, "right", "bottom", "BOTTLENECK — secure supply", "Bottleneck")]
for x, y, ha, va, lbl, q in TAG:
    ax.text(x, y, lbl, color=COL[q], fontsize=9, fontweight="bold", ha=ha, va=va, alpha=0.9)
ax.axhline(3, color="#64748B", lw=1, ls="--"); ax.axvline(3, color="#64748B", lw=1, ls="--")
for _, r in k.iterrows():
    ax.scatter(r.supply_risk, r.profit_impact, s=max(r.spend / 18000, 25), color=COL[r.quadrant],
               alpha=0.85, edgecolor="white", lw=1.2, zorder=3)
    if POS[r.category] is None:
        continue
    x, y, ha = POS[r.category]
    txt = "Marketing & events · Packaging" if r.category == "Marketing & events" else r.category
    ax.text(x, y, txt, fontsize=7.8, ha=ha, va="center", color="#1E293B", zorder=4)
ax.set_xlim(0.75, 5.25); ax.set_ylim(0.75, 5.25)
ax.set_xlabel("Supply risk  (market concentration, switching cost, lead time, geography, price volatility)", fontsize=9)
ax.set_ylabel("Profit impact  (spend band + criticality)", fontsize=9)
ax.set_title("Kraljic matrix — 21 categories, bubble = annual spend", fontsize=12, fontweight="bold", loc="left")
for s in ("top", "right"):
    ax.spines[s].set_visible(False)
ax.tick_params(labelsize=8)
fig.tight_layout()
fig.savefig(os.path.join(OUT, "kraljic-matrix-labelled.png"))
print("saved")
