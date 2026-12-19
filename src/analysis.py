"""Business analysis on the clean data.

1. Sales performance  - monthly revenue, margin and growth by branch/category
2. ABC-XYZ            - which SKUs drive revenue (ABC) and how predictable they are (XYZ)
3. Inventory health   - reorder points, safety stock, days of supply, and a status
                        for every SKU in every branch, plus the money involved
"""
from __future__ import annotations

from statistics import NormalDist

import numpy as np
import pandas as pd

import config


def z_score(service_level: float = config.SERVICE_LEVEL) -> float:
    """Same value as Excel's NORM.S.INV(service_level)."""
    return NormalDist().inv_cdf(service_level)


# --------------------------------------------------------------------------- #
# 1. Sales performance
# --------------------------------------------------------------------------- #
def monthly_summary(sales: pd.DataFrame) -> pd.DataFrame:
    m = (sales.assign(month=sales["date"].dt.to_period("M").dt.to_timestamp())
         .groupby(["month", "branch"], as_index=False)
         .agg(revenue=("revenue", "sum"), gross_profit=("gross_profit", "sum"),
              units=("qty", "sum"), invoices=("invoice", "nunique")))
    m["gross_margin"] = m["gross_profit"] / m["revenue"]
    return m


def branch_scorecard(sales: pd.DataFrame) -> pd.DataFrame:
    s = sales.assign(year=sales["date"].dt.year)
    p = s.pivot_table(index="branch", columns="year", values=["revenue", "gross_profit"], aggfunc="sum")
    out = pd.DataFrame({
        "revenue_2024": p[("revenue", 2024)],
        "revenue_2025": p[("revenue", 2025)],
        "gross_profit_2025": p[("gross_profit", 2025)],
    })
    out["yoy_growth"] = out["revenue_2025"] / out["revenue_2024"] - 1
    out["gross_margin_2025"] = out["gross_profit_2025"] / out["revenue_2025"]
    returns = s[s["is_return"] & (s["year"] == 2025)].groupby("branch")["revenue"].sum().abs()
    out["return_rate_2025"] = returns / out["revenue_2025"]
    return out.reset_index()


def category_scorecard(sales: pd.DataFrame) -> pd.DataFrame:
    s = sales[sales["date"].dt.year == 2025]
    out = s.groupby("category").agg(revenue=("revenue", "sum"), gross_profit=("gross_profit", "sum"))
    out["gross_margin"] = out["gross_profit"] / out["revenue"]
    out["revenue_share"] = out["revenue"] / out["revenue"].sum()
    return out.sort_values("revenue", ascending=False).reset_index()


# --------------------------------------------------------------------------- #
# 2. ABC-XYZ classification (company level, last 12 months)
# --------------------------------------------------------------------------- #
def abc_xyz(sales: pd.DataFrame, products: pd.DataFrame) -> pd.DataFrame:
    last12 = sales[sales["date"] > pd.Timestamp(config.SNAPSHOT_DATE) - pd.DateOffset(months=12)]
    rev = last12.groupby("sku")["revenue"].sum().reindex(products["sku"], fill_value=0)
    df = rev.sort_values(ascending=False).rename("revenue_12m").to_frame()
    df["revenue_share"] = df["revenue_12m"] / df["revenue_12m"].sum()
    df["cum_share"] = df["revenue_share"].cumsum()
    # A SKU belongs to the class in which its cumulative share *starts*
    start = df["cum_share"] - df["revenue_share"]
    df["abc"] = np.select([start < config.ABC_A_CUTOFF, start < config.ABC_B_CUTOFF], ["A", "B"], "C")

    monthly = (last12.groupby([last12["date"].dt.to_period("M"), "sku"])["qty"].sum()
               .unstack(fill_value=0).reindex(columns=products["sku"], fill_value=0))
    cv = (monthly.std(ddof=0) / monthly.mean()).replace([np.inf], np.nan)
    df["demand_cv"] = cv.reindex(df.index)
    df["xyz"] = np.select([df["demand_cv"] <= config.XYZ_X_MAX_CV, df["demand_cv"] <= config.XYZ_Y_MAX_CV],
                          ["X", "Y"], "Z")
    df["abc_xyz"] = df["abc"] + df["xyz"]
    df = df.reset_index().rename(columns={"index": "sku"})
    return df.merge(products[["sku", "description", "category"]], on="sku")


# --------------------------------------------------------------------------- #
# 3. Inventory health and reorder policy
# --------------------------------------------------------------------------- #
def inventory_health(sales: pd.DataFrame, inventory: pd.DataFrame, products: pd.DataFrame,
                     service_level: float = config.SERVICE_LEVEL) -> pd.DataFrame:
    snap = pd.Timestamp(config.SNAPSHOT_DATE)
    window_start = snap - pd.Timedelta(days=config.DEMAND_WINDOW_DAYS - 1)
    days = pd.date_range(window_start, snap, freq="D")
    recent = sales[(sales["date"] >= window_start) & (sales["qty"] > 0)]

    daily = (recent.groupby(["branch", "sku", "date"])["qty"].sum()
             .unstack("date").reindex(columns=days, fill_value=0).fillna(0))
    demand = pd.DataFrame({
        "avg_daily_demand": daily.mean(axis=1),
        "std_daily_demand": daily.std(axis=1, ddof=0),
    }).reset_index()

    last_sale = sales[sales["qty"] > 0].groupby(["branch", "sku"])["date"].max().rename("last_sale_date")
    price = recent.groupby(["branch", "sku"])["unit_price"].mean().rename("avg_selling_price")

    df = (inventory.merge(products[["sku", "description", "category", "supplier", "unit_cost",
                                    "list_price", "lead_time_days", "pack_size"]], on="sku", how="left")
          .merge(demand, on=["branch", "sku"], how="left")
          .merge(last_sale.reset_index(), on=["branch", "sku"], how="left")
          .merge(price.reset_index(), on=["branch", "sku"], how="left"))
    df[["avg_daily_demand", "std_daily_demand"]] = df[["avg_daily_demand", "std_daily_demand"]].fillna(0)
    df["avg_selling_price"] = df["avg_selling_price"].fillna(df["list_price"])

    z = z_score(service_level)
    lt = df["lead_time_days"]
    df["safety_stock"] = z * df["std_daily_demand"] * np.sqrt(lt)
    df["reorder_point"] = df["avg_daily_demand"] * lt + df["safety_stock"]
    df["inventory_position"] = df["on_hand"] + df["on_order"]
    df["days_of_supply"] = np.where(df["avg_daily_demand"] > 0,
                                    df["on_hand"] / df["avg_daily_demand"].replace(0, np.nan), np.inf)
    df["inventory_value"] = df["on_hand"] * df["unit_cost"]
    df["days_since_last_sale"] = (snap - df["last_sale_date"]).dt.days

    dead = (df["on_hand"] > 0) & (df["days_since_last_sale"].fillna(9999) >= config.DEAD_STOCK_DAYS)
    reorder = ~dead & (df["avg_daily_demand"] > 0) & (df["inventory_position"] < df["reorder_point"])
    over = ~dead & ~reorder & (df["avg_daily_demand"] > 0) & (df["days_of_supply"] > config.OVERSTOCK_DAYS)
    df["status"] = np.select([dead, reorder, over], ["Dead stock", "Reorder now", "Overstock"], "Healthy")

    # Suggested order: bring inventory position up to ROP + target cover, in full packs
    target = df["reorder_point"] + df["avg_daily_demand"] * config.TARGET_COVER_DAYS
    raw_qty = np.where(df["status"] == "Reorder now", np.maximum(target - df["inventory_position"], 0), 0)
    df["suggested_order_qty"] = (np.ceil(raw_qty / df["pack_size"]) * df["pack_size"]).astype(int)
    df["suggested_order_cost"] = df["suggested_order_qty"] * df["unit_cost"]

    # Money at stake
    excess_units = np.where(df["status"] == "Overstock",
                            df["on_hand"] - df["avg_daily_demand"] * config.OVERSTOCK_DAYS, 0)
    excess_units = np.where(df["status"] == "Dead stock", df["on_hand"], excess_units)
    df["excess_value"] = excess_units * df["unit_cost"]
    df["annual_holding_cost_of_excess"] = df["excess_value"] * config.HOLDING_COST_RATE
    # Days during the next lead time with no stock if nothing is ordered today
    cover = np.where(df["avg_daily_demand"] > 0,
                     df["inventory_position"] / df["avg_daily_demand"].replace(0, np.nan), np.inf)
    gap_days = np.where(df["status"] == "Reorder now", np.clip(lt - cover, 0, None), 0)
    df["revenue_at_risk"] = gap_days * df["avg_daily_demand"] * df["avg_selling_price"]

    cols = ["snapshot_date", "branch", "sku", "description", "category", "supplier", "bin",
            "on_hand", "on_order", "inventory_position", "unit_cost", "avg_selling_price",
            "lead_time_days", "pack_size", "avg_daily_demand", "std_daily_demand", "safety_stock",
            "reorder_point", "days_of_supply", "last_sale_date", "days_since_last_sale", "status",
            "suggested_order_qty", "suggested_order_cost", "inventory_value", "excess_value",
            "annual_holding_cost_of_excess", "revenue_at_risk"]
    return df[cols].sort_values(["branch", "sku"]).reset_index(drop=True)


def headline_findings(sales, scorecard, abc, health) -> dict:
    s25 = sales[sales["date"].dt.year == 2025]
    s24 = sales[sales["date"].dt.year == 2024]
    a = abc[abc["abc"] == "A"]
    status = health["status"].value_counts()
    return {
        "revenue_2025": s25["revenue"].sum(),
        "revenue_growth": s25["revenue"].sum() / s24["revenue"].sum() - 1,
        "gross_margin_2025": s25["gross_profit"].sum() / s25["revenue"].sum(),
        "inventory_value": health["inventory_value"].sum(),
        "excess_value": health["excess_value"].sum(),
        "excess_share": health["excess_value"].sum() / health["inventory_value"].sum(),
        "holding_cost_excess": health["annual_holding_cost_of_excess"].sum(),
        "dead_stock_value": health.loc[health["status"] == "Dead stock", "excess_value"].sum(),
        "reorder_lines": int(status.get("Reorder now", 0)),
        "reorder_cost": health["suggested_order_cost"].sum(),
        "revenue_at_risk": health["revenue_at_risk"].sum(),
        "overstock_lines": int(status.get("Overstock", 0)),
        "dead_lines": int(status.get("Dead stock", 0)),
        "a_sku_count": len(a),
        "a_sku_share_of_skus": len(a) / len(abc),
        "a_revenue_share": a["revenue_share"].sum(),
        "a_reorder_lines": int(health.merge(abc[["sku", "abc"]], on="sku")
                               .query("abc == 'A' and status == 'Reorder now'").shape[0]),
        "fastest_branch": scorecard.sort_values("yoy_growth").iloc[-1]["branch"],
        "fastest_growth": scorecard["yoy_growth"].max(),
        "slowest_branch": scorecard.sort_values("yoy_growth").iloc[0]["branch"],
        "slowest_growth": scorecard["yoy_growth"].min(),
    }
