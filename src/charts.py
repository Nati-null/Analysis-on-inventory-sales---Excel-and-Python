"""Pipeline diagram used in the README."""
from __future__ import annotations

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt  # noqa: E402

import config  # noqa: E402

plt.rcParams.update({"font.family": ["Inter", "DejaVu Sans"], "font.size": 10})
INK2, NAVY, PAGE = "#666666", "#1F2A44", "#F3F5F9"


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


def build_all():
    config.IMAGES_DIR.mkdir(parents=True, exist_ok=True)
    pipeline_diagram(config.IMAGES_DIR / "pipeline.png")
