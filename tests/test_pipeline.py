"""Unit tests for the cleaning rules and the inventory policy math.

Run:  pytest -q
"""
import sys
from pathlib import Path

import numpy as np
import pandas as pd
import pytest

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))

import analysis  # noqa: E402
import config  # noqa: E402
import etl  # noqa: E402


@pytest.fixture
def products():
    return pd.DataFrame({
        "sku": ["PT-1007", "HT-1014"], "description": ["Drill", "Hammer"], "category": ["Power Tools", "Hand Tools"],
        "supplier": ["S1", "S2"], "origin": ["Import", "Local"], "unit_cost": [50.0, 5.0],
        "list_price": [80.0, 9.0], "lead_time_days": [30, 7], "pack_size": [1, 6],
    })


# ----------------------------- ETL ----------------------------------------- #
def test_header_row_found_below_title_block():
    raw = pd.DataFrame([["ANDES SUPPLY CO. - TRUJILLO", None, None],
                        ["Sales export - Jan 2024", None, None],
                        [None, None, None],
                        ["fecha venta", "SKU CODE", "QTY SOLD"],
                        ["2024-01-02", "PT-1007", 3]])
    assert etl._find_header_row(raw, {"fecha venta", "SKU CODE", "QTY SOLD"}) == 3


def test_decimal_comma_prices_are_parsed():
    s = pd.Series(["12,50", "1.234,00", "", None])
    out = etl._parse_price(s, decimal_comma=True)
    assert out.iloc[0] == 12.5
    assert out.iloc[1] == 1234.0
    assert out.iloc[2:].isna().all()


def test_clean_branch_rules(products):
    spec = etl.BRANCH_SPECS[0]  # Lima layout
    rows = [
        # date, sku, description, qty, unit_price, customer_type, invoice
        ["2024-01-02", " pt-1007 ", "Drill", 2, 80.0, "Retail", "A1"],     # SKU needs trimming
        ["2024-01-02", "PT-1007", "Drill", 2, 80.0, "Retail", "A1"],       # duplicate of the line above
        ["2024-01-03", "PT-1007", "Drill", 1, None, "Retail", "A2"],       # missing price -> imputed
        ["2024-01-04", "PT-1007", "Drill", 2, 80.0, "Retail", "A3"],
        ["2024-01-05", "PT-1007", "Drill", 200, 80.0, "Retail", "A4"],     # typo quantity
        ["2024-01-06", "OLD-999", "Old item", 1, 10.0, "Retail", "A5"],    # unknown SKU
        ["2024-01-07", "HT-1014", "Hammer", -1, 9.0, "Retail", "NC-1"],    # return
        ["TOTAL", None, None, 207, None, None, None],                      # footer row
    ]
    df = pd.DataFrame(rows, columns=etl.STANDARD_COLUMNS)
    log = etl.QualityLog()
    clean, quarantined = etl.clean_branch(df, spec, products, log)

    assert set(clean["sku"]) == {"PT-1007", "HT-1014"}
    assert len(clean) == 4                                   # A1, A2, A3, NC-1
    assert clean.loc[clean["invoice"] == "A2", "unit_price"].iloc[0] == 80.0
    assert clean["is_return"].sum() == 1
    assert set(quarantined["reason"]) == {"Unknown SKU", "Quantity outlier"}
    counts = log.to_frame().set_index("Check")["Rows Affected"]
    assert counts["Duplicate lines"] == 1
    assert counts["Footer or blank rows"] == 1


# --------------------------- Analysis --------------------------------------- #
def test_z_score_matches_excel_normsinv():
    assert analysis.z_score(0.95) == pytest.approx(1.6449, abs=1e-4)
    assert analysis.z_score(0.99) == pytest.approx(2.3263, abs=1e-4)


def test_abc_classes_follow_pareto_rule():
    prods = pd.DataFrame({"sku": list("ABCDE"), "description": list("abcde"), "category": ["x"] * 5})
    sales = pd.DataFrame({
        "date": pd.Timestamp("2025-06-01"), "sku": list("ABCDE"),
        "revenue": [700.0, 150.0, 80.0, 50.0, 20.0], "qty": [1, 1, 1, 1, 1],
    })
    out = analysis.abc_xyz(sales, prods).set_index("sku")["abc"]
    # A starts at 0% -> A; B starts at 70% -> A; C starts at 85% -> B; D at 93% -> B; E at 98% -> C
    assert out.to_dict() == {"A": "A", "B": "A", "C": "B", "D": "B", "E": "C"}


def _sales_for(sku, branch, daily_qty, price=10.0, days=config.DEMAND_WINDOW_DAYS):
    dates = pd.date_range(end=config.SNAPSHOT_DATE, periods=days, freq="D")
    return pd.DataFrame({"date": dates, "branch": branch, "sku": sku, "qty": daily_qty,
                         "unit_price": price})


def test_inventory_status_and_reorder_math(products):
    p = products.assign(pack_size=[1, 1])
    sales = pd.concat([
        _sales_for("PT-1007", "Lima", 2),        # steady 2/day, lead time 30
        _sales_for("HT-1014", "Lima", 1),        # steady 1/day, lead time 7
        _sales_for("PT-1007", "Arequipa", 1),
    ])
    old = pd.DataFrame({"date": [pd.Timestamp("2025-01-10")], "branch": ["Arequipa"], "sku": ["HT-1014"],
                        "qty": [5], "unit_price": [9.0]})
    sales = pd.concat([sales, old], ignore_index=True)
    inv = pd.DataFrame({
        "snapshot_date": pd.Timestamp(config.SNAPSHOT_DATE), "bin": "X",
        "branch": ["Lima", "Lima", "Arequipa", "Arequipa"],
        "sku": ["PT-1007", "HT-1014", "PT-1007", "HT-1014"],
        "on_hand": [10, 300, 40, 25], "on_order": [0, 0, 0, 0],
    })
    h = analysis.inventory_health(sales, inv, p).set_index(["branch", "sku"])

    lima_drill = h.loc[("Lima", "PT-1007")]
    # constant demand -> std 0 -> no safety stock; ROP = 2/day * 30 days = 60
    assert lima_drill["safety_stock"] == pytest.approx(0)
    assert lima_drill["reorder_point"] == pytest.approx(60)
    assert lima_drill["status"] == "Reorder now"
    # order up to ROP + 45 days of demand = 60 + 90 = 150, minus 10 on hand
    assert lima_drill["suggested_order_qty"] == 140
    # 10 units last 5 days; 25 of the 30 lead-time days are lost at 2/day * $10
    assert lima_drill["revenue_at_risk"] == pytest.approx(25 * 2 * 10)

    assert h.loc[("Lima", "HT-1014"), "status"] == "Overstock"       # 300 days of supply
    assert h.loc[("Arequipa", "PT-1007"), "status"] == "Healthy"     # 40 days >= ROP of 30
    assert h.loc[("Arequipa", "HT-1014"), "status"] == "Dead stock"  # last sale in January
    assert h.loc[("Arequipa", "HT-1014"), "excess_value"] == pytest.approx(25 * 5.0)
