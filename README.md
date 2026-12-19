# Inventory & Sales Analytics: automating a multi-branch Excel report with Python

![tests](https://github.com/Nati-null/Analysis-on-inventory-sales---Excel-and-Python/actions/workflows/tests.yml/badge.svg)
![Python](https://img.shields.io/badge/Python-3.10+-3776AB?logo=python&logoColor=white)
![Excel](https://img.shields.io/badge/Excel-openpyxl-217346?logo=microsoftexcel&logoColor=white)
![Power BI](https://img.shields.io/badge/Power%20BI-star%20schema%20%2B%20DAX-F2C811?logo=powerbi&logoColor=black)

A distributor with three branches receives a messy monthly Excel export from each branch.
Each file has its own layout and language, along with duplicates, typos and missing prices.
This project replaces the manual copy-and-paste with **one Python command**. That command
cleans and validates the data, finds where money is stuck in inventory and where sales are
about to be lost, and produces:

- an **Excel management report** with live formulas, editable policy levers and a ready-to-send purchase list;
- a **Power BI star schema** with DAX measures and a report theme.

![Pipeline](images/pipeline.png)

> **About the data.** *Andes Supply Co.* is a fictional hardware distributor (Lima, Arequipa, Trujillo).
> The data is simulated by [`src/generate_raw_data.py`](src/generate_raw_data.py) so that the project
> can be fully public. It is built to behave like real distributor data: long-tail demand, seasonality,
> branch growth, price changes, returns. It is also built to be messy in the ways real exports are.
> The pipeline itself does not know the data is simulated.

---

## The business questions

1. **How are the branches performing?** Revenue, margin and growth by branch, category and month.
2. **Which products matter?** ABC-XYZ classification by revenue contribution and demand stability.
3. **Where is cash tied up in stock that isn't selling?** Overstock and dead stock, valued at cost.
4. **Which items will run out before the supplier can deliver?** Reorder points, safety stock and a purchase list.

## Key findings (2025, stock count 31 Dec 2025)

| | |
|---|---|
| **$4.03M revenue, +8.9% vs 2024, 34.1% gross margin** | Arequipa grew fastest (+16.7%). Trujillo lagged (+5.5%) and needs a commercial review. |
| **40% of inventory value ($317K) is excess or dead stock** | Carrying it costs about **$70K a year** (at a 22% holding-cost rate). 63 lines are overstocked and 18 haven't sold in 90+ days. |
| **67 lines are below their reorder point, 24 of them A-class** | Ordering the suggested quantities ($113K) protects about **$29K of sales** that would otherwise be lost during supplier lead times. |
| **34 SKUs (34% of the range) generate 80% of revenue** | A items get weekly review; most C items move to larger, less frequent orders. |
| **The same pattern appears in every branch** | Each branch has ~21 overstocked lines, ~22 lines to reorder and 6 dead-stock lines. This points to a **policy problem**: stock is ordered by habit, not by reorder point. The report gives every SKU-branch line its own reorder point. |

**Recommendation:** run the reorder list this week (A items first), freeze purchasing on overstocked lines
until they fall below 120 days of supply, and clear dead stock through contractor promotions or a return-to-vendor deal.
Over the next few months, these steps can release up to $317K of working capital (the full excess at cost) without hurting service.

## Dashboards

![Sales overview](images/dashboard_sales_overview.png)

![Inventory health](images/dashboard_inventory_health.png)

*These previews are rendered with Python from the Power BI data model in [`powerbi/`](powerbi)
(star schema CSVs, DAX measures and a report theme).*

## The Excel report

[`reports/Inventory_Sales_Report.xlsx`](reports/Inventory_Sales_Report.xlsx) is a working model, not a
data dump. It has **4,800+ formulas and zero formula errors**, checked by recalculating in LibreOffice.

| Sheet | What it does |
|---|---|
| **Summary** | KPI tiles, key findings, inventory by status and native Excel charts. All KPIs are formulas. |
| **Assumptions** | Policy levers in yellow: service level, overstock threshold, target cover, dead-stock days, holding cost and ABC/XYZ cut-offs. **Change the service level from 95% to 98% and every safety stock, reorder point, status and suggested order recalculates.** |
| **Monthly** | Revenue by branch for 24 months, plus total, gross margin and YoY growth. |
| **Branches** | Branch scorecard (built with `SUMIFS` on the Monthly sheet) and a category scorecard with chart. |
| **SKU Classes / ABC-XYZ** | Pareto classification with live cumulative-share formulas, a `COUNTIFS`/`SUMIFS` matrix, and a management policy for each class. |
| **Inventory** | All 303 SKU-branch lines. Safety stock, reorder point, days of supply, status, suggested order (rounded to full packs), excess value and revenue at risk are all formulas. |
| **Reorder List** | The purchase list, sorted with A items first. Each value links back to the Inventory sheet. |
| **Data Quality** | Every cleaning rule and how many rows it affected. |

Colour code: blue = input, black = formula, green = link to another sheet, yellow = editable lever.
The Python results and the Excel formula results were cross-checked and agree on all 303 lines.

## Data cleaning

The three exports look nothing alike:

| | Lima | Arequipa | Trujillo |
|---|---|---|---|
| Column names | English | Spanish (`Fecha`, `Código`, `Cantidad` …) | Mixed (`fecha venta`, `SKU CODE`, `QTY SOLD` …) |
| Dates | Excel dates | `dd/mm/yyyy` text | Excel dates mixed with ISO text |
| Prices | Numbers | Text with decimal comma (`"12,50"`) | Numbers |
| Layout | Header in row 1 | Header in row 1 | Title block above the header, `TOTAL` row below |
| Sheets | `2024-01` … | `Ene 2024` … | `JAN24` … |

Each branch is described by a small `BranchSpec` (column map, date format, decimal style), and one routine
handles all of them. **Adding a fourth branch means adding a spec, not new code.** The header row is
detected automatically.

| Rule | Rows affected | Action |
|---|---:|---|
| SKU with spaces / lower case | 3,443 | Standardised |
| Missing unit price | 1,108 | Imputed from the SKU / year / customer-type median |
| Duplicate lines | 888 | Removed |
| Return lines (negative qty) | 662 | Kept and flagged |
| Quantity > 25× the SKU's median line (typo) | 160 | Quarantined for review |
| SKU not in product master (legacy codes) | 122 | Quarantined for mapping |
| Footer / total rows | 24 | Removed |

Rows are never dropped silently. Out of 114,043 rows read, 112,849 are in the clean dataset, and every
removed row is either a logged duplicate/footer or sits in `data/processed/exceptions.csv`.

## Method

- **Demand:** average and standard deviation of daily units over the last 90 days, per SKU and branch.
- **Safety stock** = z × σ<sub>daily</sub> × √(lead time), with z = `NORMSINV(service level)` (1.645 at 95%).
- **Reorder point** = average daily demand × lead time + safety stock.
- **Status** (applied in this order): *Dead stock* means stock on hand with no sale in 90 days.
  *Reorder now* means on hand + on order is below the reorder point. *Overstock* means more than 120 days of supply.
- **Suggested order** = (reorder point + 45 days of demand) − inventory position, rounded up to full packs.
- **Revenue at risk** = the days within the lead time that would have no stock × daily demand × average selling price.
- **ABC** uses cumulative share of 12-month revenue (80% / 95%). **XYZ** uses the coefficient of variation of monthly units (0.5 / 1.0).

## Repository structure

```
├── run_pipeline.py              # one command runs everything
├── src/
│   ├── config.py                # every business assumption in one place
│   ├── generate_raw_data.py     # simulated, deliberately messy branch exports
│   ├── etl.py                   # read, standardise, validate, log, quarantine
│   ├── analysis.py              # KPIs, ABC-XYZ, safety stock, reorder points
│   ├── excel_report.py          # formula-driven Excel report (openpyxl)
│   ├── powerbi_export.py        # star schema for Power BI
│   └── charts.py                # dashboard previews
├── data/
│   ├── raw/                     # 3 branch workbooks (72 sheets), product master, stock count
│   └── processed/               # clean outputs, exceptions, data-quality log, findings.json
├── reports/Inventory_Sales_Report.xlsx
├── powerbi/
│   ├── data/                    # fact_sales, fact_inventory, dim_product, dim_branch, dim_date
│   ├── measures.dax             # 21 DAX measures (YoY, rolling 3M, turnover, excess %, ...)
│   └── AndesSupply_theme.json
├── images/                      # dashboard previews used in this README
└── tests/test_pipeline.py       # cleaning rules and reorder math
```

## Run it

```bash
pip install -r requirements.txt
python run_pipeline.py           # about 10 seconds
python run_pipeline.py --regen   # regenerate the simulated raw data first
pytest -q
```

## Tools

Python (pandas, NumPy, openpyxl, XlsxWriter, matplotlib), Excel (`SUMIFS`, `COUNTIFS`, `INDEX/MATCH`,
`NORMSINV`, conditional formatting, tables, native charts), Power BI (star schema, DAX time intelligence),
pytest, and GitHub Actions.

## Next steps

- Use a demand forecast (e.g. seasonal exponential smoothing) instead of the 90-day average for seasonal categories such as Paint and Garden.
- Add economic order quantity (EOQ), so that order size balances ordering cost against holding cost.
- Schedule the pipeline monthly and publish the Power BI report to the Power BI Service with scheduled refresh.
