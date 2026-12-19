"""Run the whole pipeline: raw Excel exports -> clean data -> analysis -> Excel report + Power BI model.

    python run_pipeline.py            # use the raw files in data/raw
    python run_pipeline.py --regen    # regenerate the simulated raw files first
"""
from __future__ import annotations

import argparse
import json
import sys
import time
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent / "src"))

import analysis  # noqa: E402
import charts  # noqa: E402
import config  # noqa: E402
import etl  # noqa: E402
import excel_report  # noqa: E402
import generate_raw_data  # noqa: E402
import powerbi_export  # noqa: E402


def findings_text(f: dict) -> list[str]:
    return [
        f"Revenue reached ${f['revenue_2025'] / 1e6:,.2f}M in 2025 ({f['revenue_growth']:+.1%} vs 2024) at a "
        f"{f['gross_margin_2025']:.1%} gross margin. {f['fastest_branch']} grew fastest ({f['fastest_growth']:+.1%}); "
        f"{f['slowest_branch']} lagged ({f['slowest_growth']:+.1%}) and needs a commercial review.",
        f"{f['excess_share']:.0%} of inventory value (${f['excess_value'] / 1e3:,.0f}K at cost) is excess or dead stock. "
        f"Carrying it costs about ${f['holding_cost_excess'] / 1e3:,.0f}K a year. Pausing orders for "
        f"{f['overstock_lines']} overstocked lines and clearing {f['dead_lines']} dead-stock lines would free that cash.",
        f"{f['reorder_lines']} SKU-branch lines are below their reorder point, {f['a_reorder_lines']} of them A-class. "
        f"Ordering the suggested quantities (${f['reorder_cost'] / 1e3:,.0f}K) protects about "
        f"${f['revenue_at_risk'] / 1e3:,.0f}K of sales that would otherwise be lost during the supplier lead time.",
        f"{f['a_sku_count']} SKUs ({f['a_sku_share_of_skus']:.0%} of the range) generate "
        f"{f['a_revenue_share']:.0%} of revenue. These A items should be reviewed weekly; most C items can move to "
        "less frequent, larger orders.",
        "The same stock problems appear in every branch, which points to a policy issue (orders placed by habit, "
        "not by reorder point) rather than one bad store. The Inventory sheet now gives every line a reorder point.",
    ]


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("--regen", action="store_true", help="regenerate the simulated raw data first")
    args = parser.parse_args()
    t0 = time.time()

    if args.regen or not (config.RAW_DIR / "product_master.xlsx").exists():
        print("[0/5] Generating simulated raw data ...")
        generate_raw_data.main()

    print("[1/5] Reading and cleaning branch exports ...")
    data = etl.run_etl()
    sales = data["sales"]
    num = ["qty", "unit_price", "unit_cost", "revenue", "cost", "gross_profit"]
    sales[num] = sales[num].astype(float)
    print(f"      {len(sales):,} clean sales lines, {len(data['exceptions'])} quarantined")

    print("[2/5] Analysing sales, ABC-XYZ and inventory health ...")
    monthly = analysis.monthly_summary(sales)
    scorecard = analysis.branch_scorecard(sales)
    categories = analysis.category_scorecard(sales)
    abc = analysis.abc_xyz(sales, data["products"])
    health = analysis.inventory_health(sales, data["inventory"], data["products"])
    findings = analysis.headline_findings(sales, scorecard, abc, health)

    config.PROCESSED_DIR.mkdir(parents=True, exist_ok=True)
    monthly.to_csv(config.PROCESSED_DIR / "monthly_summary.csv", index=False)
    scorecard.to_csv(config.PROCESSED_DIR / "branch_scorecard.csv", index=False)
    abc.to_csv(config.PROCESSED_DIR / "abc_xyz.csv", index=False)
    health.to_csv(config.PROCESSED_DIR / "inventory_health.csv", index=False)
    data["exceptions"].to_csv(config.PROCESSED_DIR / "exceptions.csv", index=False)
    data["quality_log"].to_csv(config.PROCESSED_DIR / "data_quality_log.csv", index=False)
    with open(config.PROCESSED_DIR / "findings.json", "w") as fh:
        json.dump({k: (v if isinstance(v, str) else round(float(v), 4)) for k, v in findings.items()}, fh, indent=2)

    print("[3/5] Building the Excel report ...")
    config.REPORTS_DIR.mkdir(parents=True, exist_ok=True)
    excel_report.build_report(config.REPORTS_DIR / "Inventory_Sales_Report.xlsx", monthly, scorecard,
                              categories, abc, health, data["quality_log"], data["exceptions"],
                              findings_text(findings))

    print("[4/5] Exporting the Power BI star schema ...")
    model = powerbi_export.build_model(sales, data["products"], abc, health)
    powerbi_export.export(model, data["quality_log"])

    print("[5/5] Rendering dashboard previews ...")
    charts.build_all(monthly, scorecard, categories, abc, health, findings)

    print(f"Done in {time.time() - t0:.0f}s.")
    for line in findings_text(findings):
        print(" -", line)


if __name__ == "__main__":
    main()
