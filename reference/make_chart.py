"""README chart of the expected weekly report (from the Python reference)."""
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.ticker import PercentFormatter
import pandas as pd

ROOT = Path(__file__).resolve().parents[1]
INK, INK2, GRID, GRAY = "#191919", "#666666", "#e6e6e6", "#9c9c9c"
COLORS = {"DC01": "#257de0", "DC02": "#f47230", "DC03": "#00b894", "Network": INK}
plt.rcParams.update({"font.size": 10, "axes.edgecolor": GRID, "axes.labelcolor": INK2, "xtick.color": INK2,
                     "ytick.color": INK2, "axes.spines.top": False, "axes.spines.right": False})

r = pd.read_csv(ROOT / "samples" / "expected" / "weekly_report.csv", parse_dates=["Week ending"])
fig, ax = plt.subplots(figsize=(9, 4.2))
ax.axhline(0.97, color=GRAY, ls="--", lw=1.2)
ax.text(r["Week ending"].iloc[0], 0.9715, "Target 97%", color=INK2, fontsize=9, va="bottom")
for c, col in COLORS.items():
    ax.plot(r["Week ending"], r[c], color=col, lw=2.4 if c == "Network" else 2, ls="--" if c == "Network" else "-",
            marker="o", ms=4)
    ax.text(r["Week ending"].iloc[-1], r[c].iloc[-1], f"  {c} {r[c].iloc[-1]:.1%}", va="center", color=INK, fontsize=9)
ax.yaxis.set_major_formatter(PercentFormatter(1, decimals=0))
ax.set_ylim(0.92, 1.0)
ax.set_xlim(r["Week ending"].iloc[0] - pd.Timedelta(days=2), r["Week ending"].iloc[-1] + pd.Timedelta(days=9))
ax.grid(axis="y", color=GRID, lw=0.8)
ax.set_title("What BuildWeeklyReport shows for the sample files: DC03 slips below target", loc="left", color=INK)
fig.tight_layout()
fig.savefig(ROOT / "images" / "weekly_report.png", dpi=150)
