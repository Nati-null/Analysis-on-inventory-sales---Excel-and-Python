"""Generate the synthetic raw data for the case study.

The company is fictional, so the data is simulated, but it is built to behave
like real distributor data and, more importantly, to be *messy* in the ways
real branch exports are:

* each branch uses its own column names and languages,
* dates come as real dates, as dd/mm/yyyy text, or as ISO text,
* one branch puts a title block above the header and a TOTAL row below it,
* prices sometimes arrive as text with a decimal comma ("12,50"),
* duplicated lines, padded/lower-case SKUs, missing prices, typo quantities,
  legacy SKU codes that are not in the product master, and returns.

Output (data/raw/):
    product_master.xlsx                  one sheet, ~120 SKUs
    sales_<branch>_2024_2025.xlsx        one sheet per month (24 sheets)
    inventory_snapshot_2025-12-31.xlsx   one sheet per branch

Run:  python src/generate_raw_data.py
"""
from __future__ import annotations

import numpy as np
import pandas as pd

import config

SEED = 42
rng = np.random.default_rng(SEED)

# --------------------------------------------------------------------------- #
# Product master
# --------------------------------------------------------------------------- #
CATALOG = {
    # category: (sku prefix, items, price range, supplier list)
    "Power Tools": ("PT", ["Cordless Drill 18V", "Angle Grinder 4.5in", "Circular Saw 7.25in",
                           "Impact Driver 20V", "Jigsaw Variable Speed", "Rotary Hammer SDS",
                           "Random Orbit Sander", "Heat Gun 1500W", "Bench Grinder 6in",
                           "Oscillating Multi-Tool", "Cordless Battery 4Ah", "Battery Charger Fast"],
                    (35, 260), ["Makisa Import", "Boschner Import"]),
    "Hand Tools": ("HT", ["Claw Hammer 16oz", "Screwdriver Set 6pc", "Adjustable Wrench 10in",
                          "Pliers Combo 3pc", "Tape Measure 5m", "Utility Knife", "Hex Key Set",
                          "Spirit Level 24in", "Hacksaw Frame", "Socket Set 40pc", "Chisel Set 4pc",
                          "Pipe Wrench 14in", "Wire Stripper", "Rubber Mallet"],
                   (4, 70), ["Tramontina Local", "Stanworth Import"]),
    "Electrical": ("EL", ["Copper Wire 2.5mm 100m", "Copper Wire 4mm 100m", "Circuit Breaker 20A",
                          "Circuit Breaker 32A", "LED Bulb 9W", "LED Bulb 12W", "LED Panel 60x60",
                          "Wall Switch Single", "Wall Socket Double", "Extension Cord 5m",
                          "Electrical Tape", "Junction Box", "Conduit PVC 3/4in", "Distribution Board 8W",
                          "Motion Sensor Light", "Cable Ties 100pc"],
                   (1.5, 95), ["Indeco Local", "Schnell Import"]),
    "Plumbing": ("PL", ["PVC Pipe 1/2in 5m", "PVC Pipe 1in 5m", "PVC Elbow 1/2in", "PVC Tee 1/2in",
                        "Ball Valve 1/2in", "Ball Valve 1in", "Teflon Tape", "PVC Cement 250ml",
                        "Kitchen Faucet", "Shower Head", "Toilet Fill Valve", "Flexible Hose 40cm",
                        "Water Pump 0.5HP", "Water Tank Float"],
                   (0.8, 140), ["Pavco Local", "Rotoplus Local"]),
    "Paint & Coatings": ("PC", ["Latex Paint White 1gal", "Latex Paint White 5gal", "Enamel Paint 1gal",
                                "Primer Sealer 1gal", "Wood Varnish 1L", "Paint Roller 9in",
                                "Brush Set 3pc", "Masking Tape 2in", "Paint Thinner 1L", "Spray Paint Black",
                                "Waterproofing 5gal", "Wall Putty 25kg"],
                         (2, 120), ["CPP Paints Local", "Vencedor Local"]),
    "Fasteners": ("FA", ["Wood Screws 1.5in 100pc", "Drywall Screws 100pc", "Concrete Anchors 50pc",
                         "Hex Bolts M10 25pc", "Nuts M10 50pc", "Washers M10 100pc", "Nails 2in 1kg",
                         "Nails 3in 1kg", "Rivets 100pc", "Hinges 3in Pair", "Wall Plugs 100pc",
                         "Threaded Rod M8"],
                  (1, 18), ["Precor Local", "Fastco Import"]),
    "Safety": ("SF", ["Safety Helmet", "Safety Glasses", "Work Gloves Leather", "Nitrile Gloves 100pc",
                      "Hearing Protectors", "Dust Mask N95 10pc", "Safety Boots", "Reflective Vest",
                      "Safety Harness", "First Aid Kit", "Fire Extinguisher 6kg"],
               (2, 85), ["3Mark Import", "Segusa Local"]),
    "Garden": ("GD", ["Garden Hose 25m", "Hose Nozzle", "Pruning Shears", "Shovel Round",
                      "Wheelbarrow 90L", "Garden Rake", "Sprinkler Rotary", "Lawn Mower Electric",
                      "Weed Trimmer", "Planter Pot Large"],
               (5, 220), ["Truper Import", "Agrolife Local"]),
}
LEAD_TIME = {"Local": (4, 12), "Import": (28, 50)}   # supplier lead time in days

# Seasonality by month (index 0 = Jan). Peru: summer Dec-Mar drives paint/garden,
# construction slows a little during the Feb holidays and picks up mid-year.
SEASON = {
    "Paint & Coatings": [1.25, 1.10, 1.05, 0.95, 0.90, 0.85, 0.90, 0.95, 1.00, 1.05, 1.15, 1.45],
    "Garden":           [1.40, 1.35, 1.20, 0.90, 0.75, 0.65, 0.65, 0.75, 0.90, 1.05, 1.20, 1.40],
    "Safety":           [0.95, 0.85, 1.00, 1.05, 1.05, 1.05, 1.05, 1.05, 1.05, 1.00, 0.95, 0.95],
    "default":          [0.90, 0.85, 1.00, 1.02, 1.05, 1.05, 1.08, 1.08, 1.05, 1.02, 1.00, 1.10],
}
BRANCH_SIZE = {"Lima": 1.00, "Arequipa": 0.55, "Trujillo": 0.42}
ANNUAL_GROWTH = {"Lima": 0.07, "Arequipa": 0.14, "Trujillo": 0.02}


def build_product_master() -> pd.DataFrame:
    rows = []
    for category, (prefix, items, (lo, hi), suppliers) in CATALOG.items():
        for i, name in enumerate(items, start=1):
            supplier = suppliers[i % len(suppliers)]
            origin = "Import" if "Import" in supplier else "Local"
            price = float(np.round(np.exp(rng.uniform(np.log(lo), np.log(hi))), 2))
            margin = rng.uniform(0.22, 0.45)
            rows.append({
                "SKU": f"{prefix}-{1000 + i * 7}",
                "Description": name,
                "Category": category,
                "Supplier": supplier,
                "Origin": origin,
                "Unit Cost": round(price * (1 - margin), 2),
                "List Price": price,
                "Lead Time (days)": int(rng.integers(*LEAD_TIME[origin])),
                "Pack Size": int(rng.choice([1, 1, 1, 6, 10, 12])),
            })
    return pd.DataFrame(rows)


# --------------------------------------------------------------------------- #
# Clean "true" transactions
# --------------------------------------------------------------------------- #
def simulate_sales(products: pd.DataFrame) -> pd.DataFrame:
    dates = pd.date_range(config.START_DATE, config.END_DATE, freq="D")
    dates = dates[dates.dayofweek != 6]                      # closed on Sundays
    n_days, n_sku = len(dates), len(products)

    # Long-tailed base demand: a few SKUs sell a lot, most sell a little.
    # Cheap consumables sell more units than expensive machines.
    price_effect = (products["List Price"].to_numpy() / 20) ** -0.55
    base = rng.lognormal(np.log(1.2), 1.25, n_sku) * price_effect
    # Demand "noise" differs by SKU: some are steady, some lumpy (XYZ classes)
    lumpiness = rng.choice([0.12, 0.5, 1.0], size=n_sku, p=[0.50, 0.32, 0.18])

    # Six SKUs are being phased out: demand stops in Sept 2025 (-> dead stock)
    phased_out = rng.choice(n_sku, size=6, replace=False)
    # Lima runs a contractor program from mid-2025 that lifts power tools
    month_idx = dates.month.to_numpy() - 1
    t_years = (dates - dates[0]).days.to_numpy() / 365.0

    frames = []
    for branch in config.BRANCHES:
        growth = (1 + ANNUAL_GROWTH[branch]) ** t_years
        lam = np.empty((n_days, n_sku))
        for j, row in products.iterrows():
            season = np.array(SEASON.get(row["Category"], SEASON["default"]))[month_idx]
            # demand shocks last ~a month (projects, promotions, a big contractor order)
            shock = rng.lognormal(-lumpiness[j] ** 2 / 2, lumpiness[j], n_days // 26 + 2).repeat(26)[:n_days]
            lam[:, j] = base[j] * BRANCH_SIZE[branch] * season * growth * shock
            if j in phased_out:
                lam[dates >= "2025-09-01", j] = 0
            if branch == "Lima" and row["Category"] == "Power Tools":
                lam[dates >= "2025-07-01", j] *= 1.35
        qty = rng.poisson(lam)
        d_idx, s_idx = np.nonzero(qty)
        df = pd.DataFrame({
            "Date": dates[d_idx],
            "SKU": products["SKU"].to_numpy()[s_idx],
            "Qty": qty[d_idx, s_idx],
            "Branch": branch,
        })
        frames.append(df)
    sales = pd.concat(frames, ignore_index=True)

    sales = sales.merge(products[["SKU", "Description", "List Price"]], on="SKU")
    sales["Customer Type"] = np.where(rng.random(len(sales)) < 0.35, "Contractor", "Retail")
    price_increase = np.where(sales["Date"] >= "2025-01-01", 1.05, 1.0)
    discount = np.where(sales["Customer Type"] == "Contractor", 0.92, 1.0)
    sales["Unit Price"] = (sales["List Price"] * price_increase * discount).round(2)
    sales = sales.drop(columns="List Price").sort_values(["Branch", "Date", "SKU"])
    sales["Invoice"] = [f"F{b[:3].upper()}-{i:06d}" for b, i in
                        zip(sales["Branch"], range(100000, 100000 + len(sales)))]

    # ~0.6% returns (negative quantity, same price)
    returns = sales.sample(frac=0.006, random_state=SEED).copy()
    returns["Qty"] = -np.minimum(returns["Qty"], rng.integers(1, 3, len(returns)))
    returns["Date"] = returns["Date"] + pd.to_timedelta(rng.integers(3, 20, len(returns)), unit="D")
    returns = returns[returns["Date"] <= config.END_DATE]
    returns["Invoice"] = "NC-" + returns["Invoice"].str[1:]
    sales = pd.concat([sales, returns], ignore_index=True).sort_values(["Branch", "Date"])
    return sales.reset_index(drop=True), phased_out


# --------------------------------------------------------------------------- #
# Make each branch export messy in its own way
# --------------------------------------------------------------------------- #
def add_common_mess(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    # exact duplicate lines (double-entered invoices)
    df = pd.concat([df, df.sample(frac=0.008, random_state=1)]).sort_values("Date", kind="stable")
    df = df.reset_index(drop=True)
    # padded / lower-case SKUs
    m = rng.random(len(df)) < 0.03
    df.loc[m, "SKU"] = " " + df.loc[m, "SKU"].str.lower() + " "
    # missing prices
    df.loc[rng.random(len(df)) < 0.01, "Unit Price"] = np.nan
    # typo quantities (an extra two zeros)
    m = rng.random(len(df)) < 0.0012
    df.loc[m, "Qty"] = df.loc[m, "Qty"] * 100
    return df


def write_lima(df: pd.DataFrame, path) -> None:
    df = add_common_mess(df)
    out = df[["Date", "SKU", "Description", "Qty", "Unit Price", "Customer Type", "Invoice"]]
    with pd.ExcelWriter(path, engine="xlsxwriter", datetime_format="yyyy-mm-dd") as xw:
        for period, chunk in out.groupby(out["Date"].dt.to_period("M")):
            chunk.to_excel(xw, sheet_name=period.strftime("%Y-%m"), index=False)


def write_arequipa(df: pd.DataFrame, path) -> None:
    df = add_common_mess(df)
    df["Customer Type"] = df["Customer Type"].map({"Retail": "Minorista", "Contractor": "Contratista"})
    out = pd.DataFrame({
        "Fecha": df["Date"].dt.strftime("%d/%m/%Y"),
        "Código": df["SKU"],
        "Descripción": df["Description"],
        "Cantidad": df["Qty"],
        # decimal comma, stored as text, the way a Spanish-locale export does it
        "Precio Unitario": df["Unit Price"].map(lambda v: "" if pd.isna(v) else f"{v:.2f}".replace(".", ",")),
        "Tipo Cliente": df["Customer Type"],
        "Factura": df["Invoice"],
    })
    month = df["Date"].dt.to_period("M")
    meses = ["Ene", "Feb", "Mar", "Abr", "May", "Jun", "Jul", "Ago", "Sep", "Oct", "Nov", "Dic"]
    with pd.ExcelWriter(path, engine="xlsxwriter") as xw:
        for period, chunk in out.groupby(month.to_numpy()):
            chunk.to_excel(xw, sheet_name=f"{meses[period.month - 1]} {period.year}", index=False)


def write_trujillo(df: pd.DataFrame, path) -> None:
    df = add_common_mess(df)
    # legacy SKU codes from the old system (not in the product master)
    m = rng.random(len(df)) < 0.004
    df.loc[m, "SKU"] = [f"TRJ-OLD-{n:03d}" for n in rng.integers(1, 40, m.sum())]
    df["Date"] = df["Date"].astype(object)
    m = rng.random(len(df)) < 0.15                          # some dates typed as text
    df.loc[m, "Date"] = df.loc[m, "Date"].map(lambda d: d.strftime("%Y-%m-%d"))
    out = pd.DataFrame({
        "fecha venta": df["Date"], "SKU CODE": df["SKU"], "ITEM": df["Description"],
        "QTY SOLD": df["Qty"], "PRICE": df["Unit Price"],
        "CLIENT": df["Customer Type"].str.upper(), "DOC #": df["Invoice"],
    })
    month = pd.to_datetime(df["Date"], format="mixed").dt.to_period("M")
    with pd.ExcelWriter(path, engine="xlsxwriter", datetime_format="dd-mmm-yyyy") as xw:
        for period, chunk in out.groupby(month.to_numpy()):
            name = period.strftime("%b%y").upper()
            chunk.to_excel(xw, sheet_name=name, index=False, startrow=3)
            ws = xw.sheets[name]
            ws.write(0, 0, "ANDES SUPPLY CO. - TRUJILLO BRANCH")
            ws.write(1, 0, f"Sales export - {period.strftime('%B %Y')}")
            last = len(chunk) + 4
            ws.write(last, 0, "TOTAL")
            ws.write(last, 3, int(chunk["QTY SOLD"].sum()))


# --------------------------------------------------------------------------- #
# Inventory snapshot
# --------------------------------------------------------------------------- #
def build_inventory(products: pd.DataFrame, sales: pd.DataFrame, phased_out) -> dict:
    """Stock on hand at the snapshot date. Most items are healthy, but the mix
    deliberately contains the problems the analysis must find."""
    recent = sales[(sales["Date"] > "2025-10-01") & (sales["Qty"] > 0)]
    daily = recent.groupby(["Branch", "SKU"])["Qty"].sum() / 78   # ~78 selling days
    sheets = {}
    for branch in config.BRANCHES:
        rows = []
        for j, p in products.iterrows():
            d = daily.get((branch, p["SKU"]), 0.0)
            lt = p["Lead Time (days)"]
            if j in phased_out:
                on_hand = int(rng.integers(15, 120))
                on_order = 0
            else:
                r = rng.random()
                if r < 0.58:                                   # healthy
                    cover = rng.uniform(lt * 0.9 + 12, lt + 60)
                elif r < 0.80:                                 # running low
                    cover = rng.uniform(0, lt * 0.6)
                else:                                          # overstocked
                    cover = rng.uniform(135, 330)
                on_hand = int(round(d * cover))
                on_order = int(round(d * lt * 0.8)) if (r < 0.58 and rng.random() < 0.3) else 0
            rows.append({"SKU": p["SKU"], "On Hand": on_hand, "On Order": on_order,
                         "Bin": f"{p['SKU'][:2]}-{rng.integers(1, 30):02d}"})
        sheets[branch] = pd.DataFrame(rows)
    return sheets


def main() -> None:
    config.RAW_DIR.mkdir(parents=True, exist_ok=True)
    products = build_product_master()
    sales, phased_out = simulate_sales(products)

    # product master has its own small issues: one duplicated SKU row
    master = pd.concat([products, products.iloc[[5]]], ignore_index=True)
    master.to_excel(config.RAW_DIR / "product_master.xlsx", index=False, sheet_name="Products")

    writers = {"Lima": write_lima, "Arequipa": write_arequipa, "Trujillo": write_trujillo}
    for branch, writer in writers.items():
        part = sales[sales["Branch"] == branch].drop(columns="Branch")
        writer(part, config.RAW_DIR / f"sales_{branch.lower()}_2024_2025.xlsx")
        print(f"  wrote {branch}: {len(part):,} clean lines before mess")

    inv = build_inventory(products, sales, phased_out)
    with pd.ExcelWriter(config.RAW_DIR / "inventory_snapshot_2025-12-31.xlsx") as xw:
        for branch, df in inv.items():
            df.to_excel(xw, sheet_name=branch, index=False)
    print(f"Raw data written to {config.RAW_DIR}")


if __name__ == "__main__":
    main()
