"""Export a Power BI-ready star schema.

    dim_date ─┐
    dim_branch ┼── fact_sales        (daily, by branch / SKU / customer type)
    dim_product┘└─ fact_inventory    (stock count by branch / SKU, with policy metrics)

CSV keeps the model tool-agnostic (Power BI, Tableau, Looker Studio, Excel Power Pivot).
"""
from __future__ import annotations

import pandas as pd

import config

BRANCH_INFO = pd.DataFrame({
    "branch": ["Lima", "Arequipa", "Trujillo"],
    "region": ["Centre", "South", "North"],
    "latitude": [-12.0464, -16.4090, -8.1116],
    "longitude": [-77.0428, -71.5375, -79.0288],
    "opened_year": [2009, 2015, 2018],
})


def build_model(sales: pd.DataFrame, products: pd.DataFrame, abc: pd.DataFrame,
                health: pd.DataFrame) -> dict[str, pd.DataFrame]:
    fact_sales = (sales.groupby(["date", "branch", "sku", "customer_type", "is_return"], as_index=False)
                  .agg(qty=("qty", "sum"), revenue=("revenue", "sum"), cost=("cost", "sum"),
                       gross_profit=("gross_profit", "sum"), lines=("invoice", "count")))
    fact_sales["qty"] = fact_sales["qty"].astype(int)
    for c in ("revenue", "cost", "gross_profit"):
        fact_sales[c] = fact_sales[c].astype(float).round(2)

    dim_product = products.merge(abc[["sku", "revenue_12m", "abc", "xyz", "abc_xyz", "demand_cv"]],
                                 on="sku", how="left")
    dim_product["revenue_12m"] = dim_product["revenue_12m"].round(2)
    dim_product["demand_cv"] = dim_product["demand_cv"].round(3)

    dates = pd.date_range(config.START_DATE, config.END_DATE, freq="D")
    dim_date = pd.DataFrame({
        "date": dates, "year": dates.year, "quarter": "Q" + dates.quarter.astype(str),
        "month_number": dates.month, "month_name": dates.strftime("%b"),
        "year_month": dates.strftime("%Y-%m"), "weekday": dates.strftime("%a"),
        "is_open_day": dates.dayofweek != 6,
    })

    fact_inventory = health.copy()
    fact_inventory["days_of_supply"] = fact_inventory["days_of_supply"].replace(float("inf"), None)
    num = fact_inventory.select_dtypes("number").columns
    fact_inventory[num] = fact_inventory[num].round(3)

    return {"fact_sales": fact_sales, "fact_inventory": fact_inventory,
            "dim_product": dim_product, "dim_branch": BRANCH_INFO, "dim_date": dim_date}


def export(model: dict[str, pd.DataFrame], quality_log: pd.DataFrame) -> None:
    out = config.POWERBI_DIR / "data"
    out.mkdir(parents=True, exist_ok=True)
    for name, df in model.items():
        df.to_csv(out / f"{name}.csv", index=False, date_format="%Y-%m-%d")
    quality_log.to_csv(out / "data_quality_log.csv", index=False)
