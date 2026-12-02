"""Static PNG charts for the README / takeaway (matplotlib)."""

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt  # noqa: E402
import numpy as np  # noqa: E402

from config import CHART_DIR, FIRST_FY, LAST_FY  # noqa: E402

BLUE, ORANGE, AQUA, YELLOW = "#257de0", "#f47230", "#00b894", "#f2a600"
INK, INK2, GRID, BASE, MUTED = "#191919", "#666666", "#e7e7e7", "#c2c2c2", "#c9c9c9"

plt.rcParams.update({
    "font.family": "Arial", "font.size": 10, "axes.edgecolor": BASE, "axes.labelcolor": INK2,
    "xtick.color": INK2, "ytick.color": INK2, "axes.spines.top": False, "axes.spines.right": False,
    "axes.titlesize": 12, "axes.titleweight": "bold", "axes.titlecolor": INK, "axes.titlelocation": "left",
})


def _save(fig, name):
    CHART_DIR.mkdir(parents=True, exist_ok=True)
    fig.savefig(CHART_DIR / name, dpi=200, bbox_inches="tight", facecolor="white")
    plt.close(fig)


def margin_dumbbell(m):
    """Operating margin FY2019 vs latest FY, sorted by latest."""
    a = m[m.fiscal_year == FIRST_FY].set_index("ticker")["operating_margin"]
    b = m[m.fiscal_year == LAST_FY].set_index("ticker")["operating_margin"]
    order = b.sort_values().index
    fig, ax = plt.subplots(figsize=(8, 5))
    y = np.arange(len(order))
    ax.hlines(y, a[order] * 100, b[order] * 100, color=MUTED, lw=2, zorder=1)
    ax.scatter(a[order] * 100, y, s=60, color=MUTED, zorder=2, label=f"FY{FIRST_FY}", edgecolor="white", lw=1.5)
    ax.scatter(b[order] * 100, y, s=60, color=BLUE, zorder=3, label=f"FY{LAST_FY}", edgecolor="white", lw=1.5)
    for yi, t in zip(y, order):
        ax.text(b[t] * 100 + (0.6 if b[t] >= a[t] else -0.6), yi, f"{b[t]:.1%}", va="center",
                ha="left" if b[t] >= a[t] else "right", fontsize=8.5, color=INK)
    ax.set_yticks(y, order)
    ax.set_xlim(min(b.min(), a.min()) * 100 - 4, max(b.max(), a.max()) * 100 + 2)
    ax.axvline(0, color=BASE, lw=1)
    ax.xaxis.grid(True, color=GRID, lw=0.8)
    ax.set_axisbelow(True)
    ax.set_xlabel("Operating margin (%)")
    ax.set_title(f"Every carrier is still below its FY{FIRST_FY} operating margin", fontsize=11)
    ax.legend(frameon=False, loc="lower right")
    _save(fig, "operating_margin_2019_vs_latest.png")


def revenue_index(m):
    highlight = {"DAL": BLUE, "UAL": ORANGE, "LUV": AQUA, "JBLU": YELLOW}
    fig, ax = plt.subplots(figsize=(8, 5))
    labels = []  # (y, text, is_highlight)
    for t, g in m.groupby("ticker"):
        g = g.sort_values("fiscal_year")
        if t in highlight:
            continue
        ax.plot(g.fiscal_year, g.revenue_index_2019, color=MUTED, lw=1.2, zorder=1)
        labels.append([g.revenue_index_2019.iloc[-1], t, False])
    for t, c in highlight.items():
        g = m[m.ticker == t].sort_values("fiscal_year")
        ax.plot(g.fiscal_year, g.revenue_index_2019, color=c, lw=2.2, marker="o", ms=4, zorder=3, label=t)
        labels.append([g.revenue_index_2019.iloc[-1], t, True])
    # Nudge end-of-line labels apart so none overlap (min gap in index points).
    labels.sort(key=lambda x: x[0])
    for _ in range(100):  # relax: push overlapping neighbours apart symmetrically
        for i in range(1, len(labels)):
            gap = labels[i][0] - labels[i - 1][0]
            if gap < 3.6:
                labels[i][0] += (3.6 - gap) / 2
                labels[i - 1][0] -= (3.6 - gap) / 2
    for y, t, hi in labels:
        ax.text(LAST_FY + 0.1, y, t, va="center", fontsize=8.5 if hi else 7.5,
                color=INK if hi else INK2, fontweight="bold" if hi else "normal")
    ax.axhline(100, color=BASE, lw=1, ls="--")
    ax.yaxis.grid(True, color=GRID, lw=0.8)
    ax.set_axisbelow(True)
    ax.set_xticks(range(FIRST_FY, LAST_FY + 1))
    ax.set_xlim(FIRST_FY - 0.2, LAST_FY + 0.7)
    ax.set_ylabel(f"Revenue index (FY{FIRST_FY} = 100)")
    ax.set_title("Everyone recovered revenue; not everyone recovered profit", fontsize=11)
    ax.legend(frameon=False, loc="upper left", ncol=4)
    _save(fig, "revenue_index.png")


def leverage_vs_margin(m):
    d = m[m.fiscal_year == LAST_FY].set_index("ticker")
    order = d["fcf_margin"].sort_values().index
    fig, ax = plt.subplots(figsize=(8, 4.6))
    vals = d.loc[order, "fcf_margin"] * 100
    colors = [BLUE if v >= 0 else ORANGE for v in vals]
    ax.barh(order, vals, color=colors, height=0.6)
    for i, v in enumerate(vals):
        ax.text(v + (0.4 if v >= 0 else -0.4), i, f"{v:.1f}%", va="center", ha="left" if v >= 0 else "right",
                fontsize=8.5, color=INK)
    ax.set_xlim(vals.min() - 4, vals.max() + 2.5)
    ax.axvline(0, color=BASE, lw=1)
    ax.xaxis.grid(True, color=GRID, lw=0.8)
    ax.set_axisbelow(True)
    ax.set_xlabel("Free cash flow / revenue (%)")
    ax.set_title(f"FY{LAST_FY} free cash flow margin: 6 of 10 carriers burned cash", fontsize=11)
    _save(fig, "fcf_margin_latest.png")


def make_all(m):
    margin_dumbbell(m)
    revenue_index(m)
    leverage_vs_margin(m)
