"""Static dashboard previews (PNG) for the README.

They mirror the two Power BI report pages (Sales overview, Inventory health),
so anyone can see the result on GitHub without opening Power BI.
"""
from __future__ import annotations

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt  # noqa: E402
import matplotlib.dates as mdates  # noqa: E402
import numpy as np  # noqa: E402
import pandas as pd  # noqa: E402
from matplotlib.gridspec import GridSpec  # noqa: E402
from matplotlib.ticker import FuncFormatter  # noqa: E402

import config  # noqa: E402

plt.rcParams.update({
    "font.family": ["Inter", "DejaVu Sans"], "font.size": 10,
    "axes.edgecolor": "#D0D5DD", "axes.labelcolor": "#666666",
    "xtick.color": "#666666", "ytick.color": "#666666",
    "axes.spines.top": False, "axes.spines.right": False,
})
INK, INK2, GRID = "#191919", "#666666", "#E5E7EB"
NAVY, PAGE = "#1F2A44", "#F3F5F9"
BRANCH_COLORS = {"Lima": "#257DE0", "Arequipa": "#F47230", "Trujillo": "#00B894"}
STATUS_COLORS = {"Reorder now": "#DC3C3D", "Dead stock": "#F18A59", "Overstock": "#FBB315", "Healthy": "#0AAC23"}
BLUES = ["#F3F5F9", "#CCE3FD", "#9DC8F7", "#6AABF1", "#338CED", "#2370CD", "#1757AC"]

usd_k = FuncFormatter(lambda v, _: f"${v / 1e3:,.0f}K" if abs(v) < 1e6 else f"${v / 1e6:,.1f}M")


def _usd(v: float) -> str:
    return f"${v / 1e6:,.2f}M" if abs(v) >= 1e6 else f"${v / 1e3:,.0f}K"


def _card(fig, rect, label, value, note=None, accent=NAVY):
    ax = fig.add_axes(rect)
    ax.set_facecolor("white")
    ax.set_xticks([]), ax.set_yticks([])
    for s in ax.spines.values():
        s.set_visible(True)
        s.set_color(GRID)
    ax.add_patch(plt.Rectangle((0, 0), 0.018, 1, transform=ax.transAxes, color=accent, clip_on=False))
    ax.text(0.07, 0.72, label, transform=ax.transAxes, color=INK2, fontsize=10)
    ax.text(0.07, 0.30, value, transform=ax.transAxes, color=NAVY, fontsize=21, fontweight="bold")
    if note:
        ax.text(0.07, 0.08, note, transform=ax.transAxes, color=INK2, fontsize=8)


def _panel(ax, title):
    ax.set_title(title, loc="left", fontsize=12, color=NAVY, fontweight="semibold", pad=10)
    ax.grid(axis="y", color=GRID, linewidth=0.8)
    ax.set_axisbelow(True)


def _frame(fig, title, subtitle):
    fig.patch.set_facecolor(PAGE)
    fig.text(0.02, 0.962, title, fontsize=19, fontweight="bold", color=NAVY)
    fig.text(0.02, 0.935, subtitle, fontsize=10, color=INK2)
    fig.text(0.98, 0.012, "Preview rendered with Python (matplotlib) from the Power BI data model. "
             "Fictional company, simulated data.", ha="right", fontsize=8, color=INK2)


def page_overview(monthly, scorecard, categories, abc, f, path):
    fig = plt.figure(figsize=(16, 9), dpi=110)
    _frame(fig, f"{config.COMPANY} · Sales overview", "Jan 2024 – Dec 2025 · 3 branches · 101 SKUs")
    cards = [("Revenue 2025", _usd(f["revenue_2025"]), f"{f['revenue_growth']:+.1%} vs 2024"),
             ("Gross margin 2025", f"{f['gross_margin_2025']:.1%}", "after 5% list-price increase"),
             ("Fastest-growing branch", f["fastest_branch"], f"{f['fastest_growth']:+.1%} YoY"),
             ("Slowest-growing branch", f["slowest_branch"], f"{f['slowest_growth']:+.1%} YoY"),
             ("A-class SKUs", f"{f['a_sku_count']} of {len(abc)}", f"drive {f['a_revenue_share']:.0%} of revenue")]
    for i, (lab, val, note) in enumerate(cards):
        _card(fig, [0.02 + i * 0.196, 0.79, 0.18, 0.115], lab, val, note)

    gs = GridSpec(2, 3, left=0.05, right=0.98, top=0.72, bottom=0.07, hspace=0.45, wspace=0.28)

    # Monthly revenue by branch, direct-labelled
    ax = fig.add_subplot(gs[0, :2])
    _panel(ax, "Monthly revenue by branch")
    for b in config.BRANCHES:
        d = monthly[monthly["branch"] == b]
        ax.plot(d["month"], d["revenue"], color=BRANCH_COLORS[b], linewidth=2)
        ax.text(d["month"].iloc[-1] + pd.Timedelta(days=8), d["revenue"].iloc[-1], b,
                color=INK, fontsize=9, va="center")
    ax.yaxis.set_major_formatter(usd_k)
    ax.xaxis.set_major_locator(mdates.MonthLocator(bymonth=[1, 4, 7, 10]))
    ax.xaxis.set_major_formatter(mdates.DateFormatter("%b %y"))
    ax.set_xlim(monthly["month"].min(), monthly["month"].max() + pd.Timedelta(days=60))
    ax.set_ylim(0, None)

    # Category bars
    ax = fig.add_subplot(gs[0, 2])
    _panel(ax, "Revenue by category, 2025")
    c = categories.sort_values("revenue")
    ax.barh(c["category"], c["revenue"], color="#257DE0", height=0.62)
    for y, v in enumerate(c["revenue"]):
        ax.text(v, y, f"  {_usd(v)}", va="center", fontsize=8, color=INK)
    ax.xaxis.set_major_formatter(usd_k)
    ax.grid(axis="y", visible=False)
    ax.grid(axis="x", color=GRID)
    ax.set_xlim(0, c["revenue"].max() * 1.25)

    # Branch 2024 vs 2025
    ax = fig.add_subplot(gs[1, 0])
    _panel(ax, "Revenue by branch, 2024 vs 2025")
    x = np.arange(len(scorecard))
    sc = scorecard.set_index("branch").loc[config.BRANCHES]
    ax.bar(x - 0.2, sc["revenue_2024"], 0.38, color="#9DC8F7", label="2024")
    ax.bar(x + 0.2, sc["revenue_2025"], 0.38, color="#1757AC", label="2025")
    for i, (b, row) in enumerate(sc.iterrows()):
        ax.text(i + 0.2, row["revenue_2025"], f"{row['yoy_growth']:+.1%}", ha="center", va="bottom",
                fontsize=9, color=INK)
    ax.set_xticks(x, config.BRANCHES)
    ax.yaxis.set_major_formatter(usd_k)
    ax.legend(frameon=False, loc="upper right", fontsize=9)

    # Gross margin by month (total)
    ax = fig.add_subplot(gs[1, 1])
    _panel(ax, "Gross margin by month, all branches")
    tot = monthly.groupby("month")[["revenue", "gross_profit"]].sum()
    gm = tot["gross_profit"] / tot["revenue"]
    ax.plot(gm.index, gm.values, color="#257DE0", linewidth=2)
    ax.yaxis.set_major_formatter(FuncFormatter(lambda v, _: f"{v:.0%}"))
    ax.set_ylim(0.28, 0.38)
    ax.xaxis.set_major_locator(mdates.MonthLocator(bymonth=[1, 7]))
    ax.xaxis.set_major_formatter(mdates.DateFormatter("%b %y"))
    ax.annotate("5% list-price\nincrease", xy=(pd.Timestamp("2025-01-01"), gm.loc["2025-01-01"]),
                xytext=(pd.Timestamp("2024-06-01"), 0.355), fontsize=8.5, color=INK2,
                arrowprops=dict(arrowstyle="->", color=INK2, lw=0.8))

    # Pareto
    ax = fig.add_subplot(gs[1, 2])
    _panel(ax, "Pareto: share of revenue by share of SKUs")
    a = abc.sort_values("revenue_12m", ascending=False)
    xs = np.arange(1, len(a) + 1) / len(a)
    ax.plot(xs, a["revenue_share"].cumsum().values, color="#257DE0", linewidth=2)
    ax.axhline(0.8, color=INK2, linewidth=0.8, linestyle="--")
    share_a = f["a_sku_share_of_skus"]
    ax.axvline(share_a, color=INK2, linewidth=0.8, linestyle="--")
    ax.text(share_a + 0.02, 0.45, f"{share_a:.0%} of SKUs →\n80% of revenue", fontsize=9, color=INK)
    ax.xaxis.set_major_formatter(FuncFormatter(lambda v, _: f"{v:.0%}"))
    ax.yaxis.set_major_formatter(FuncFormatter(lambda v, _: f"{v:.0%}"))
    ax.set_ylim(0, 1.02), ax.set_xlim(0, 1)

    fig.savefig(path, facecolor=PAGE)
    plt.close(fig)


def page_inventory(health, abc, f, path):
    fig = plt.figure(figsize=(16, 9), dpi=110)
    _frame(fig, f"{config.COMPANY} · Inventory health",
           f"Stock count 31 Dec 2025 · {config.SERVICE_LEVEL:.0%} service level · demand from last "
           f"{config.DEMAND_WINDOW_DAYS} days")
    cards = [("Inventory at cost", _usd(f["inventory_value"]), "3 branches"),
             ("Excess & dead stock", _usd(f["excess_value"]), f"{f['excess_share']:.0%} of inventory value",
              "#FBB315"),
             ("Yearly cost of carrying excess", _usd(f["holding_cost_excess"]),
              f"at {config.HOLDING_COST_RATE:.0%} holding cost rate", "#FBB315"),
             ("Lines to reorder now", f"{f['reorder_lines']}", f"{f['a_reorder_lines']} are A-class SKUs",
              "#DC3C3D"),
             ("Revenue at risk", _usd(f["revenue_at_risk"]), f"if not ordered · order cost {_usd(f['reorder_cost'])}",
              "#DC3C3D")]
    for i, card in enumerate(cards):
        lab, val, note = card[:3]
        _card(fig, [0.02 + i * 0.196, 0.79, 0.18, 0.115], lab, val, note, card[3] if len(card) > 3 else NAVY)

    gs = GridSpec(2, 3, left=0.06, right=0.98, top=0.72, bottom=0.06, hspace=0.45, wspace=0.32,
                  width_ratios=[1.15, 0.85, 1.25])

    # Inventory value by status and branch (stacked horizontal)
    ax = fig.add_subplot(gs[0, 0])
    _panel(ax, "Inventory value by status and branch")
    p = health.pivot_table(index="branch", columns="status", values="inventory_value", aggfunc="sum")
    p = p.reindex(index=config.BRANCHES[::-1], columns=list(STATUS_COLORS)).fillna(0)
    left = np.zeros(len(p))
    for s in STATUS_COLORS:
        ax.barh(p.index, p[s], left=left, color=STATUS_COLORS[s], label=s, height=0.6,
                edgecolor="white", linewidth=2)
        left += p[s].values
    ax.xaxis.set_major_formatter(usd_k)
    ax.grid(axis="y", visible=False)
    ax.grid(axis="x", color=GRID)
    ax.legend(frameon=False, ncol=4, fontsize=8, loc="upper center", bbox_to_anchor=(0.5, -0.12))

    # ABC-XYZ heatmap
    ax = fig.add_subplot(gs[0, 1])
    _panel(ax, "ABC-XYZ: share of revenue")
    ax.grid(False)
    m = abc.pivot_table(index="abc", columns="xyz", values="revenue_share", aggfunc="sum") \
        .reindex(index=list("ABC"), columns=list("XYZ")).fillna(0)
    n = abc.pivot_table(index="abc", columns="xyz", values="sku", aggfunc="count") \
        .reindex(index=list("ABC"), columns=list("XYZ")).fillna(0)
    from matplotlib.colors import LinearSegmentedColormap
    cmap = LinearSegmentedColormap.from_list("b", BLUES)
    ax.imshow(m.values, cmap=cmap, vmin=0, vmax=max(0.6, m.values.max()))
    for i in range(3):
        for j in range(3):
            v = m.values[i, j]
            k = int(n.values[i, j])
            ax.text(j, i, f"{v:.0%}\n{k} SKU{'s' if k != 1 else ''}", ha="center", va="center", fontsize=9,
                    color="white" if v > 0.35 else INK)
    ax.set_xticks(range(3), ["X steady", "Y variable", "Z erratic"])
    ax.set_yticks(range(3), ["A", "B", "C"])
    for s in ax.spines.values():
        s.set_visible(False)

    # Reorder table: top A-class lines by revenue at risk
    ax = fig.add_subplot(gs[:, 2])
    ax.axis("off")
    ax.set_title("Reorder now: top lines by revenue at risk", loc="left", fontsize=12, color=NAVY,
                 fontweight="semibold", pad=10)
    t = health.merge(abc[["sku", "abc"]], on="sku")
    t = t[t["status"] == "Reorder now"].sort_values("revenue_at_risk", ascending=False).head(16)
    rows = [[r.branch, r.sku, r.description[:22], r.abc, f"{r.on_hand:,.0f}", f"{r.reorder_point:,.0f}",
             f"{r.suggested_order_qty:,.0f}", _usd(r.revenue_at_risk) if r.revenue_at_risk >= 1000
             else f"${r.revenue_at_risk:,.0f}"] for r in t.itertuples()]
    tbl = ax.table(cellText=rows, colLabels=["Branch", "SKU", "Item", "ABC", "Stock", "ROP", "Order",
                                             "At risk"],
                   loc="upper left", cellLoc="left", colLoc="left",
                   colWidths=[0.13, 0.12, 0.31, 0.07, 0.11, 0.08, 0.09, 0.11])
    tbl.auto_set_font_size(False)
    tbl.set_fontsize(8.5)
    tbl.scale(1, 1.95)
    for (r, c), cell in tbl.get_celld().items():
        cell.set_edgecolor(GRID)
        if r == 0:
            cell.set_facecolor(NAVY)
            cell.get_text().set_color("white")
            cell.get_text().set_fontweight("bold")
        else:
            cell.set_facecolor("white")

    # Excess value by category
    ax = fig.add_subplot(gs[1, :2])
    _panel(ax, "Excess & dead stock value by category")
    e = health.groupby(["category", "status"])["excess_value"].sum().unstack().reindex(
        columns=["Overstock", "Dead stock"]).fillna(0)
    e = e.loc[e.sum(axis=1).sort_values(ascending=False).index]
    x = np.arange(len(e))
    ax.bar(x, e["Overstock"], color=STATUS_COLORS["Overstock"], label="Overstock", width=0.6,
           edgecolor="white", linewidth=2)
    ax.bar(x, e["Dead stock"], bottom=e["Overstock"], color=STATUS_COLORS["Dead stock"], label="Dead stock",
           width=0.6, edgecolor="white", linewidth=2)
    for i, v in enumerate(e.sum(axis=1)):
        ax.text(i, v, _usd(v), ha="center", va="bottom", fontsize=8, color=INK)
    ax.set_xticks(x, [c.replace(" & ", " &\n") for c in e.index], fontsize=8.5)
    ax.yaxis.set_major_formatter(usd_k)
    ax.legend(frameon=False, fontsize=8, loc="upper right")

    fig.savefig(path, facecolor=PAGE)
    plt.close(fig)


def pipeline_diagram(path):
    fig, ax = plt.subplots(figsize=(14, 3.4), dpi=110)
    fig.patch.set_facecolor("white")
    ax.axis("off")
    ax.set_xlim(0, 14), ax.set_ylim(0, 3.4)
    boxes = [
        (0.2, "Branch Excel exports", "3 workbooks · 72 sheets\n3 layouts · 2 languages"),
        (3.0, "Python ETL", "header detection · type fixes\ndedupe · quarantine · log"),
        (5.8, "Analysis", "KPIs · ABC-XYZ\nsafety stock · reorder points"),
        (8.6, "Excel report", "live formulas · editable levers\nnative charts · purchase list"),
        (11.4, "Power BI model", "star schema CSVs\nDAX measures · theme"),
    ]
    for x, title, sub in boxes:
        ax.add_patch(plt.Rectangle((x, 0.8), 2.4, 1.9, facecolor=PAGE, edgecolor="#D0D5DD"))
        ax.text(x + 1.2, 2.25, title, ha="center", fontsize=12, fontweight="bold", color=NAVY)
        ax.text(x + 1.2, 1.35, sub, ha="center", fontsize=8.5, color=INK2, linespacing=1.5)
    for x in (2.6, 5.4, 8.2, 11.0):
        ax.annotate("", xy=(x + 0.36, 1.75), xytext=(x + 0.04, 1.75),
                    arrowprops=dict(arrowstyle="-|>", color=NAVY, lw=1.6))
    ax.text(7, 0.25, "python run_pipeline.py  ·  one command, under a minute", ha="center", fontsize=10,
            color=INK2, family="DejaVu Sans Mono")
    fig.savefig(path, bbox_inches="tight", facecolor="white")
    plt.close(fig)


def build_all(monthly, scorecard, categories, abc, health, findings):
    config.IMAGES_DIR.mkdir(parents=True, exist_ok=True)
    page_overview(monthly, scorecard, categories, abc, findings, config.IMAGES_DIR / "dashboard_sales_overview.png")
    page_inventory(health, abc, findings, config.IMAGES_DIR / "dashboard_inventory_health.png")
    pipeline_diagram(config.IMAGES_DIR / "pipeline.png")
