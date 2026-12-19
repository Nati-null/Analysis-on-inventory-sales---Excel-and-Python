"""Extract, clean and validate the branch Excel exports.

Each branch's export has a different layout. Each one is described by a small
spec (where to find the header, what each column is called, how dates and
prices are written), and one shared routine does the rest. Adding a fourth
branch means adding one spec, not writing new code.

Every rule that changes or removes data is counted in a data-quality log, and
removed rows are kept in an exceptions file, so nothing is lost silently.
"""
from __future__ import annotations

from dataclasses import dataclass, field

import numpy as np
import pandas as pd

import config

STANDARD_COLUMNS = ["date", "sku", "description", "qty", "unit_price", "customer_type", "invoice"]


@dataclass
class BranchSpec:
    branch: str
    file: str
    columns: dict                      # source column -> standard column
    date_format: str | None = None     # strptime format, or None for "mixed"
    dayfirst: bool = False
    decimal_comma: bool = False
    customer_map: dict = field(default_factory=dict)


BRANCH_SPECS = [
    BranchSpec(
        branch="Lima", file="sales_lima_2024_2025.xlsx",
        columns={"Date": "date", "SKU": "sku", "Description": "description", "Qty": "qty",
                 "Unit Price": "unit_price", "Customer Type": "customer_type", "Invoice": "invoice"},
    ),
    BranchSpec(
        branch="Arequipa", file="sales_arequipa_2024_2025.xlsx",
        columns={"Fecha": "date", "Código": "sku", "Descripción": "description", "Cantidad": "qty",
                 "Precio Unitario": "unit_price", "Tipo Cliente": "customer_type", "Factura": "invoice"},
        date_format="%d/%m/%Y", dayfirst=True, decimal_comma=True,
        customer_map={"Minorista": "Retail", "Contratista": "Contractor"},
    ),
    BranchSpec(
        branch="Trujillo", file="sales_trujillo_2024_2025.xlsx",
        columns={"fecha venta": "date", "SKU CODE": "sku", "ITEM": "description", "QTY SOLD": "qty",
                 "PRICE": "unit_price", "CLIENT": "customer_type", "DOC #": "invoice"},
        customer_map={"RETAIL": "Retail", "CONTRACTOR": "Contractor"},
    ),
]


class QualityLog:
    """Collects one row per (branch, check) with the number of rows affected."""

    def __init__(self) -> None:
        self.rows: list[dict] = []

    def add(self, branch: str, check: str, rows: int, action: str) -> None:
        self.rows.append({"Branch": branch, "Check": check, "Rows Affected": int(rows), "Action": action})

    def to_frame(self) -> pd.DataFrame:
        return pd.DataFrame(self.rows)


# --------------------------------------------------------------------------- #
# Reading
# --------------------------------------------------------------------------- #
def _find_header_row(raw: pd.DataFrame, expected: set[str]) -> int:
    """Return the index of the first row that contains most expected column names.
    Handles exports that put a title block above the real header."""
    for i in range(min(15, len(raw))):
        values = {str(v).strip() for v in raw.iloc[i].tolist()}
        if len(values & expected) >= max(3, len(expected) - 2):
            return i
    raise ValueError(f"Header row not found; expected columns like {sorted(expected)[:4]}")


def read_branch_workbook(spec: BranchSpec) -> pd.DataFrame:
    """Read every monthly sheet of one branch workbook into one frame."""
    sheets = pd.read_excel(config.RAW_DIR / spec.file, sheet_name=None, header=None, dtype=object)
    frames = []
    for name, raw in sheets.items():
        h = _find_header_row(raw, set(spec.columns))
        df = raw.iloc[h + 1:].copy()
        df.columns = [str(c).strip() for c in raw.iloc[h]]
        df = df[list(spec.columns)].rename(columns=spec.columns)
        df["source_sheet"] = name
        frames.append(df)
    out = pd.concat(frames, ignore_index=True)
    out.insert(0, "branch", spec.branch)
    return out


def load_product_master(log: QualityLog) -> pd.DataFrame:
    products = pd.read_excel(config.RAW_DIR / "product_master.xlsx")
    products.columns = ["sku", "description", "category", "supplier", "origin",
                        "unit_cost", "list_price", "lead_time_days", "pack_size"]
    products["sku"] = products["sku"].str.strip().str.upper()
    dups = products.duplicated("sku")
    log.add("All", "Duplicate SKU in product master", dups.sum(), "Kept first occurrence")
    products = products[~dups].reset_index(drop=True)
    bad = (products["unit_cost"] <= 0) | (products["list_price"] < products["unit_cost"])
    log.add("All", "Product cost/price inconsistent", bad.sum(), "Reported for review")
    return products


def load_inventory() -> pd.DataFrame:
    sheets = pd.read_excel(config.RAW_DIR / "inventory_snapshot_2025-12-31.xlsx", sheet_name=None)
    frames = []
    for branch, df in sheets.items():
        df = df.rename(columns={"SKU": "sku", "On Hand": "on_hand", "On Order": "on_order", "Bin": "bin"})
        df["branch"] = branch
        frames.append(df)
    inv = pd.concat(frames, ignore_index=True)
    inv["sku"] = inv["sku"].str.strip().str.upper()
    inv["snapshot_date"] = pd.Timestamp(config.SNAPSHOT_DATE)
    return inv[["snapshot_date", "branch", "sku", "bin", "on_hand", "on_order"]]


# --------------------------------------------------------------------------- #
# Cleaning
# --------------------------------------------------------------------------- #
def _parse_dates(s: pd.Series, spec: BranchSpec) -> pd.Series:
    if spec.date_format:
        return pd.to_datetime(s, format=spec.date_format, errors="coerce")
    return pd.to_datetime(s, format="mixed", dayfirst=spec.dayfirst, errors="coerce")


def _parse_price(s: pd.Series, decimal_comma: bool) -> pd.Series:
    if decimal_comma:
        s = s.astype("string").str.replace(".", "", regex=False).str.replace(",", ".", regex=False)
    return pd.to_numeric(s.replace("", np.nan), errors="coerce")


def clean_branch(df: pd.DataFrame, spec: BranchSpec, products: pd.DataFrame,
                 log: QualityLog) -> tuple[pd.DataFrame, pd.DataFrame]:
    """Standardise one branch. Returns (clean rows, quarantined rows)."""
    b = spec.branch
    df = df.copy()
    quarantine = []

    # 1. Footer / blank rows (e.g. a "TOTAL" line at the bottom of each sheet)
    footer = df["sku"].isna() | df["date"].astype("string").str.upper().str.strip().eq("TOTAL")
    log.add(b, "Footer or blank rows", footer.sum(), "Removed")
    df = df[~footer]

    # 2. Types
    df["date"] = _parse_dates(df["date"], spec)
    df["qty"] = pd.to_numeric(df["qty"], errors="coerce")
    df["unit_price"] = _parse_price(df["unit_price"], spec.decimal_comma)
    df["customer_type"] = df["customer_type"].astype("string").str.strip()
    if spec.customer_map:
        df["customer_type"] = df["customer_type"].replace(spec.customer_map)
    bad_date = df["date"].isna()
    log.add(b, "Unparseable date", bad_date.sum(), "Quarantined")
    quarantine.append(df[bad_date].assign(reason="Unparseable date"))
    df = df[~bad_date]

    # 3. SKU formatting (" pt-1007 " -> "PT-1007")
    raw_sku = df["sku"].astype("string")
    df["sku"] = raw_sku.str.strip().str.upper()
    log.add(b, "SKU with spaces or lower case", (raw_sku != df["sku"]).sum(), "Standardised")

    # 4. Exact duplicate lines
    dup = df.duplicated(subset=STANDARD_COLUMNS, keep="first")
    log.add(b, "Duplicate lines", dup.sum(), "Removed")
    df = df[~dup]

    # 5. SKU not in product master (legacy codes)
    unknown = ~df["sku"].isin(products["sku"])
    log.add(b, "SKU not in product master", unknown.sum(), "Quarantined for mapping")
    quarantine.append(df[unknown].assign(reason="Unknown SKU"))
    df = df[~unknown]

    # 6. Quantity typos: far above what this SKU normally sells in one line
    typical = df[df["qty"] > 0].groupby("sku")["qty"].transform("median")
    outlier = df["qty"] > typical.reindex(df.index).fillna(1).clip(lower=1) * config.QTY_OUTLIER_MULTIPLIER
    log.add(b, f"Qty > {config.QTY_OUTLIER_MULTIPLIER}x SKU median (likely typo)", outlier.sum(), "Quarantined")
    quarantine.append(df[outlier].assign(reason="Quantity outlier"))
    df = df[~outlier]

    # 7. Missing price: use the median price of the same SKU, year and customer type
    missing = df["unit_price"].isna()
    year = df["date"].dt.year
    fill = df.groupby([df["sku"], year, df["customer_type"]])["unit_price"].transform("median")
    df.loc[missing, "unit_price"] = fill[missing]
    log.add(b, "Missing unit price", missing.sum(), "Imputed (SKU/year/customer median)")

    # 8. Returns are valid business events; keep them but flag them
    df["is_return"] = df["qty"] < 0
    log.add(b, "Return lines (negative qty)", df["is_return"].sum(), "Kept, flagged")

    df["branch"] = b
    q = pd.concat(quarantine, ignore_index=True) if quarantine else pd.DataFrame()
    return df, q


def run_etl() -> dict[str, pd.DataFrame]:
    log = QualityLog()
    products = load_product_master(log)
    clean, rejected, raw_counts = [], [], {}
    for spec in BRANCH_SPECS:
        raw = read_branch_workbook(spec)
        raw_counts[spec.branch] = len(raw)
        c, q = clean_branch(raw, spec, products, log)
        clean.append(c)
        rejected.append(q)

    sales = pd.concat(clean, ignore_index=True)
    sales = sales.merge(products[["sku", "unit_cost", "category"]], on="sku", how="left")
    sales["revenue"] = (sales["qty"] * sales["unit_price"]).round(2)
    sales["cost"] = (sales["qty"] * sales["unit_cost"]).round(2)
    sales["gross_profit"] = sales["revenue"] - sales["cost"]
    sales = sales[["date", "branch", "invoice", "sku", "category", "customer_type", "qty",
                   "unit_price", "unit_cost", "revenue", "cost", "gross_profit", "is_return",
                   "source_sheet"]].sort_values(["date", "branch", "invoice"]).reset_index(drop=True)

    for b, n in raw_counts.items():
        log.add(b, "Rows read from export", n, "-")
        log.add(b, "Rows in clean dataset", (sales["branch"] == b).sum(), "-")

    exceptions = pd.concat(rejected, ignore_index=True)
    return {
        "sales": sales,
        "products": products,
        "inventory": load_inventory(),
        "quality_log": log.to_frame(),
        "exceptions": exceptions,
    }
