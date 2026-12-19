"""Central configuration for the pipeline.

Every business assumption lives here so it can be reviewed and changed in one
place. The same assumptions are written to the 'Assumptions' sheet of the Excel
report, where managers can edit them and watch the reorder math recalculate.
"""
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
RAW_DIR = ROOT / "data" / "raw"
PROCESSED_DIR = ROOT / "data" / "processed"
REPORTS_DIR = ROOT / "reports"
POWERBI_DIR = ROOT / "powerbi"
IMAGES_DIR = ROOT / "images"

COMPANY = "Andes Supply Co."          # fictional company
BRANCHES = ["Lima", "Arequipa", "Trujillo"]
START_DATE = "2024-01-01"
END_DATE = "2025-12-31"
SNAPSHOT_DATE = "2025-12-31"          # date of the inventory count

# Inventory policy assumptions
SERVICE_LEVEL = 0.95                  # target probability of not stocking out during lead time
DEMAND_WINDOW_DAYS = 90               # recent window used to estimate daily demand
OVERSTOCK_DAYS = 120                  # days of supply above which stock is "excess"
TARGET_COVER_DAYS = 45                # stock target after reorder point is covered (order-up-to)
DEAD_STOCK_DAYS = 90                  # no sales in this many days + stock on hand = dead stock
HOLDING_COST_RATE = 0.22              # annual carrying cost as % of inventory value

# ABC / XYZ thresholds
ABC_A_CUTOFF = 0.80                   # cumulative revenue share
ABC_B_CUTOFF = 0.95
XYZ_X_MAX_CV = 0.50                   # coefficient of variation of monthly demand
XYZ_Y_MAX_CV = 1.00

# Outlier rule for quantity typos (e.g. 5 typed as 500)
QTY_OUTLIER_MULTIPLIER = 25           # qty > 25x the SKU's median line qty is flagged
