"""Build the Excel management report.

The workbook is meant for people who live in Excel, so it is a working model
rather than a dump of numbers:

* inputs (stock counts, demand statistics) are values in blue;
* every KPI, reorder point, status and suggested order is an Excel formula;
* the policy levers (service level, overstock threshold, ...) sit on the
  'Assumptions' sheet in yellow; change one and the whole workbook recalculates;
* charts are native Excel charts, so they update and can be restyled.
"""
from __future__ import annotations

import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.drawing.line import LineProperties
from openpyxl.comments import Comment
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

import config

FONT = "Arial"
NAVY = "1F2A44"
BRANCH_COLORS = {"Lima": "257DE0", "Arequipa": "F47230", "Trujillo": "00B894"}
STATUS_FILL = {  # light fills for the status cells; the text label carries the meaning
    "Reorder now": "F9D3D3", "Dead stock": "FBE0D2", "Overstock": "FDEBC0", "Healthy": "D6F2DB"}
STATUS_BAR = {"Reorder now": "DC3C3D", "Dead stock": "F18A59", "Overstock": "FBB315", "Healthy": "0AAC23"}

f_title = Font(name=FONT, size=16, bold=True, color=NAVY)
f_sub = Font(name=FONT, size=10, italic=True, color="666666")
f_head = Font(name=FONT, size=10, bold=True, color="FFFFFF")
f_body = Font(name=FONT, size=10)
f_input = Font(name=FONT, size=10, color="0000FF")       # hard-coded inputs
f_link = Font(name=FONT, size=10, color="008000")        # links to other sheets
f_bold = Font(name=FONT, size=10, bold=True)
fill_head = PatternFill("solid", fgColor=NAVY)
fill_input = PatternFill("solid", fgColor="FFFF00")
fill_tile = PatternFill("solid", fgColor="F3F5F9")
thin = Side(style="thin", color="D0D5DD")
box = Border(left=thin, right=thin, top=thin, bottom=thin)

USD = '$#,##0;($#,##0);"-"'
USD2 = '$#,##0.00;($#,##0.00);"-"'
PCT = '0.0%;(0.0%);"-"'
NUM = '#,##0;(#,##0);"-"'
NUM1 = '#,##0.0;(#,##0.0);"-"'
NUM2 = '#,##0.00;(#,##0.00);"-"'


def _header(ws, row: int, headers: list[str], col: int = 1) -> None:
    for i, h in enumerate(headers):
        c = ws.cell(row=row, column=col + i, value=h)
        c.font, c.fill, c.border = f_head, fill_head, box
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[row].height = 30


def _widths(ws, widths: dict) -> None:
    for col, w in widths.items():
        ws.column_dimensions[col].width = w


def _title(ws, title: str, subtitle: str) -> None:
    ws["A1"] = title
    ws["A1"].font = f_title
    ws["A2"] = subtitle
    ws["A2"].font = f_sub
    ws.sheet_view.showGridLines = False


def _style_chart(chart, title: str, y_title: str | None = None) -> None:
    chart.title = title
    chart.roundedCorners = False
    chart.legend.position = "b"
    chart.legend.overlay = False
    chart.x_axis.delete = False
    chart.y_axis.delete = False
    if y_title:
        chart.y_axis.title = y_title
    chart.y_axis.majorGridlines.spPr = GraphicalProperties(ln=LineProperties(solidFill="E5E7EB"))


# --------------------------------------------------------------------------- #
# Sheets
# --------------------------------------------------------------------------- #
def sheet_assumptions(wb) -> dict:
    ws = wb.create_sheet("Assumptions")
    _title(ws, "Assumptions & policy levers",
           "Yellow cells are inputs. Change them and every formula in the workbook recalculates.")
    _header(ws, 4, ["Parameter", "Value", "Notes"])
    rows = [
        ("Target service level", config.SERVICE_LEVEL, PCT,
         "Probability of not running out during the supplier lead time"),
        ("Safety factor (z)", "=NORMSINV(B5)", NUM2, "Calculated: NORMSINV(service level)"),
        ("Overstock threshold (days of supply)", config.OVERSTOCK_DAYS, NUM,
         "Stock beyond this many days of demand is counted as excess"),
        ("Target cover after reorder (days)", config.TARGET_COVER_DAYS, NUM,
         "Order-up-to level = reorder point + this many days of demand"),
        ("Dead stock: days without a sale", config.DEAD_STOCK_DAYS, NUM,
         "Stock on hand with no sale for this long is dead stock"),
        ("Annual holding cost rate", config.HOLDING_COST_RATE, PCT,
         "Capital, storage, insurance and obsolescence; industry range 18-30%"),
        ("Demand window (days)", config.DEMAND_WINDOW_DAYS, NUM,
         "Informational: daily demand statistics on the Inventory sheet use the last 90 days"),
        ("ABC: A class up to cumulative revenue", config.ABC_A_CUTOFF, PCT, "Pareto cut-off"),
        ("ABC: B class up to cumulative revenue", config.ABC_B_CUTOFF, PCT, "Remainder is class C"),
        ("XYZ: X class max demand CV", config.XYZ_X_MAX_CV, NUM2, "CV = std / mean of monthly units"),
        ("XYZ: Y class max demand CV", config.XYZ_Y_MAX_CV, NUM2, "Above this, class Z (erratic)"),
    ]
    refs = {}
    keys = ["service", "z", "over", "cover", "dead", "hold", "window", "a_cut", "b_cut", "x_cv", "y_cv"]
    for i, (label, value, fmt, note) in enumerate(rows):
        r = 5 + i
        ws.cell(r, 1, label).font = f_body
        c = ws.cell(r, 2, value)
        c.number_format = fmt
        if isinstance(value, str):
            c.font = f_body
        else:
            c.font, c.fill = f_input, fill_input
        ws.cell(r, 3, note).font = f_sub
        for col in (1, 2, 3):
            ws.cell(r, col).border = box
        refs[keys[i]] = f"Assumptions!$B${r}"
    ws["A18"] = "Colour code: blue = hard-coded input, black = formula, green = link to another sheet, yellow fill = editable lever."
    ws["A18"].font = f_sub
    _widths(ws, {"A": 40, "B": 14, "C": 80})
    return refs


def sheet_monthly(wb, monthly: pd.DataFrame) -> int:
    ws = wb.create_sheet("Monthly")
    _title(ws, "Monthly revenue by branch", "USD. 2025 prices include a 5% list-price increase from January.")
    headers = ["Month", "Year"] + [f"{b} revenue" for b in config.BRANCHES] + \
              ["Total revenue", "Gross profit", "Gross margin", "YoY growth"]
    _header(ws, 4, headers)
    rev = monthly.pivot(index="month", columns="branch", values="revenue")[config.BRANCHES]
    gp = monthly.groupby("month")["gross_profit"].sum()
    first = 5
    for i, (month, row) in enumerate(rev.iterrows()):
        r = first + i
        ws.cell(r, 1, month.to_pydatetime()).number_format = "mmm yyyy"
        ws.cell(r, 2, f"=YEAR(A{r})").number_format = "0"
        for j, b in enumerate(config.BRANCHES):
            c = ws.cell(r, 3 + j, round(float(row[b]), 2))
            c.font, c.number_format = f_input, USD
        ws.cell(r, 6, f"=SUM(C{r}:E{r})").number_format = USD
        c = ws.cell(r, 7, round(float(gp[month]), 2))
        c.font, c.number_format = f_input, USD
        ws.cell(r, 8, f"=IF(F{r}=0,0,G{r}/F{r})").number_format = PCT
        ws.cell(r, 9, f"=IF(F{r - 12}=0,\"\",F{r}/F{r - 12}-1)" if i >= 12 else "").number_format = PCT
        for col in range(1, 10):
            ws.cell(r, col).border = box
            if ws.cell(r, col).font != f_input:
                ws.cell(r, col).font = f_body
    last = first + len(rev) - 1
    tr = last + 1
    ws.cell(tr, 1, "Total").font = f_bold
    for col in range(3, 8):
        L = get_column_letter(col)
        c = ws.cell(tr, col, f"=SUM({L}{first}:{L}{last})")
        c.number_format, c.font = USD, f_bold
    ws.cell(tr, 8, f"=G{tr}/F{tr}").number_format = PCT
    ws.freeze_panes = "C5"
    _widths(ws, {"A": 12, "B": 7, "C": 15, "D": 17, "E": 17, "F": 15, "G": 14, "H": 13, "I": 12})
    return last


def sheet_branches(wb, monthly_last: int, scorecard: pd.DataFrame, categories: pd.DataFrame) -> None:
    ws = wb.create_sheet("Branches")
    _title(ws, "Branch and category scorecard", "Revenue rolls up from the Monthly sheet.")
    _header(ws, 4, ["Branch", "Revenue 2024", "Revenue 2025", "YoY growth", "Gross profit 2025",
                    "Gross margin 2025", "Return rate 2025", "Share of 2025 revenue"])
    rng_year = f"Monthly!$B$5:$B${monthly_last}"
    sc = scorecard.set_index("branch")
    for i, b in enumerate(config.BRANCHES):
        r = 5 + i
        col = get_column_letter(3 + i)
        rng_b = f"Monthly!${col}$5:${col}${monthly_last}"
        ws.cell(r, 1, b).font = f_bold
        for k, yr in ((2, 2024), (3, 2025)):
            c = ws.cell(r, k, f"=SUMIFS({rng_b},{rng_year},{yr})")
            c.font, c.number_format = f_link, USD
        ws.cell(r, 4, f"=C{r}/B{r}-1").number_format = PCT
        c = ws.cell(r, 5, round(float(sc.loc[b, "gross_profit_2025"]), 2))
        c.font, c.number_format = f_input, USD
        ws.cell(r, 6, f"=E{r}/C{r}").number_format = PCT
        c = ws.cell(r, 7, round(float(sc.loc[b, "return_rate_2025"]), 4))
        c.font, c.number_format = f_input, "0.00%"
        ws.cell(r, 8, f"=C{r}/SUM($C$5:$C$7)").number_format = PCT
        for k in range(1, 9):
            ws.cell(r, k).border = box
    ws.cell(8, 1, "Total").font = f_bold
    for k, L in ((2, "B"), (3, "C"), (5, "E")):
        c = ws.cell(8, k, f"=SUM({L}5:{L}7)")
        c.number_format, c.font = USD, f_bold
    ws.cell(8, 4, "=C8/B8-1").number_format = PCT
    ws.cell(8, 6, "=E8/C8").number_format = PCT

    start = 11
    ws.cell(start - 1, 1, "Revenue by category, 2025").font = Font(name=FONT, size=12, bold=True, color=NAVY)
    _header(ws, start, ["Category", "Revenue 2025", "Gross profit 2025", "Gross margin", "Share of revenue"])
    for i, row in categories.iterrows():
        r = start + 1 + i
        ws.cell(r, 1, row["category"]).font = f_body
        for k, v in ((2, row["revenue"]), (3, row["gross_profit"])):
            c = ws.cell(r, k, round(float(v), 2))
            c.font, c.number_format = f_input, USD
        ws.cell(r, 4, f"=C{r}/B{r}").number_format = PCT
        end = start + len(categories)
        ws.cell(r, 5, f"=B{r}/SUM($B${start + 1}:$B${end})").number_format = PCT
        for k in range(1, 6):
            ws.cell(r, k).border = box
    end = start + len(categories)

    ch = BarChart()
    ch.type = "bar"
    ch.add_data(Reference(ws, min_col=2, min_row=start, max_row=end), titles_from_data=True)
    ch.set_categories(Reference(ws, min_col=1, min_row=start + 1, max_row=end))
    _style_chart(ch, "Revenue by category, 2025")
    ch.legend = None
    ch.y_axis.numFmt = "$#,##0"
    ch.x_axis.scaling.orientation = "maxMin"     # largest at the top
    ch.series[0].graphicalProperties.solidFill = "257DE0"
    ch.series[0].graphicalProperties.line.noFill = True
    ch.height, ch.width = 8, 16
    ws.add_chart(ch, "G10")
    _widths(ws, {"A": 20, "B": 15, "C": 15, "D": 12, "E": 17, "F": 17, "G": 16, "H": 20})


def sheet_sku_classes(wb, abc: pd.DataFrame, refs: dict) -> tuple[int, int]:
    ws = wb.create_sheet("SKU Classes")
    _title(ws, "ABC-XYZ classification by SKU",
           "Last 12 months, all branches. ABC = share of revenue (Pareto). XYZ = demand variability.")
    _header(ws, 4, ["SKU", "Description", "Category", "Revenue (12m)", "Revenue share",
                    "Cumulative share", "ABC", "Demand CV", "XYZ", "Class"])
    abc = abc.sort_values("revenue_12m", ascending=False).reset_index(drop=True)
    first, last = 5, 5 + len(abc) - 1
    for i, row in abc.iterrows():
        r = first + i
        ws.cell(r, 1, row["sku"])
        ws.cell(r, 2, row["description"])
        ws.cell(r, 3, row["category"])
        c = ws.cell(r, 4, round(float(row["revenue_12m"]), 2))
        c.font, c.number_format = f_input, USD
        ws.cell(r, 5, f"=D{r}/SUM($D${first}:$D${last})").number_format = PCT
        ws.cell(r, 6, f"=SUM($D${first}:D{r})/SUM($D${first}:$D${last})").number_format = PCT
        ws.cell(r, 7, f'=IF(F{r}-E{r}<{refs["a_cut"]},"A",IF(F{r}-E{r}<{refs["b_cut"]},"B","C"))')
        cv = row["demand_cv"]
        c = ws.cell(r, 8, None if pd.isna(cv) else round(float(cv), 3))
        c.font, c.number_format = f_input, NUM2
        ws.cell(r, 9, f'=IF(H{r}="","Z",IF(H{r}<={refs["x_cv"]},"X",IF(H{r}<={refs["y_cv"]},"Y","Z")))')
        ws.cell(r, 10, f"=G{r}&I{r}")
        for k in range(1, 11):
            cell = ws.cell(r, k)
            cell.border = box
            if cell.font != f_input:
                cell.font = f_body
            if k in (7, 9, 10):
                cell.alignment = Alignment(horizontal="center")
    ws.freeze_panes = "B5"
    ws.auto_filter.ref = f"A4:J{last}"
    _widths(ws, {"A": 11, "B": 28, "C": 17, "D": 14, "E": 12, "F": 13, "G": 7, "H": 11, "I": 7, "J": 8})
    return first, last


def sheet_abc_matrix(wb, first: int, last: int) -> None:
    ws = wb.create_sheet("ABC-XYZ")
    _title(ws, "ABC-XYZ matrix", "Counts and revenue share update from the 'SKU Classes' sheet.")
    rng = lambda col: f"'SKU Classes'!${col}${first}:${col}${last}"  # noqa: E731
    ws["A4"] = "Number of SKUs"
    ws["A4"].font = f_bold
    _header(ws, 5, ["", "X (steady)", "Y (variable)", "Z (erratic)", "Total"])
    ws["F4"] = "Share of revenue"
    ws["F4"].font = f_bold
    _header(ws, 5, ["", "X (steady)", "Y (variable)", "Z (erratic)", "Total"], col=6)
    for i, a in enumerate("ABC"):
        r = 6 + i
        ws.cell(r, 1, a).font = f_bold
        ws.cell(r, 6, a).font = f_bold
        for j, x in enumerate("XYZ"):
            ws.cell(r, 2 + j, f'=COUNTIFS({rng("G")},"{a}",{rng("I")},"{x}")').number_format = NUM
            ws.cell(r, 7 + j, f'=SUMIFS({rng("E")},{rng("G")},"{a}",{rng("I")},"{x}")').number_format = PCT
        ws.cell(r, 5, f"=SUM(B{r}:D{r})").number_format = NUM
        ws.cell(r, 10, f"=SUM(G{r}:I{r})").number_format = PCT
        for k in range(1, 11):
            ws.cell(r, k).border = box
            ws.cell(r, k).alignment = Alignment(horizontal="center")
    ws.conditional_formatting.add("G6:I8", FormulaRule(formula=["G6>=0.2"], fill=PatternFill("solid", fgColor="9DC8F7")))
    ws.conditional_formatting.add("G6:I8", FormulaRule(formula=["AND(G6>=0.05,G6<0.2)"], fill=PatternFill("solid", fgColor="CCE3FD")))

    ws["A11"] = "How to manage each class"
    ws["A11"].font = Font(name=FONT, size=12, bold=True, color=NAVY)
    _header(ws, 12, ["Class", "Policy"])
    policy = [
        ("AX / AY", "Revenue drivers with predictable demand: never stock out. Review weekly, automate reorders, negotiate supplier lead times."),
        ("AZ / BZ", "Important but erratic: keep higher safety stock, or agree make-to-order / consignment with key contractors."),
        ("BX / BY", "Standard replenishment on the reorder point; review monthly."),
        ("CX / CY", "Low value: order in larger, less frequent batches to cut handling cost."),
        ("CZ", "Low value and erratic: candidates to delist or supply on special order only."),
    ]
    for i, (k, v) in enumerate(policy):
        ws.cell(13 + i, 1, k).font = f_bold
        ws.cell(13 + i, 2, v).font = f_body
        ws.merge_cells(start_row=13 + i, start_column=2, end_row=13 + i, end_column=10)
    _widths(ws, {"A": 10, "B": 13, "C": 13, "D": 13, "E": 9, "F": 10, "G": 13, "H": 13, "I": 13, "J": 9})


INV_COLS = ["Branch", "SKU", "Description", "Category", "Supplier", "ABC", "On hand", "On order",
            "Unit cost", "Avg selling price", "Lead time (days)", "Pack size", "Avg daily demand",
            "Std daily demand", "Days since last sale", "Safety stock", "Reorder point",
            "Inventory position", "Days of supply", "Status", "Suggested order qty", "Order cost",
            "Inventory value", "Excess value", "Revenue at risk"]


def sheet_inventory(wb, health: pd.DataFrame, refs: dict, cls_first: int, cls_last: int) -> int:
    ws = wb.create_sheet("Inventory")
    _title(ws, "Inventory health by SKU and branch",
           f"Stock count of {pd.Timestamp(config.SNAPSHOT_DATE):%d %b %Y}. Demand statistics: last "
           f"{config.DEMAND_WINDOW_DAYS} days. Columns P-Y are formulas driven by the Assumptions sheet.")
    _header(ws, 4, INV_COLS)
    first = 5
    z, over, cover, dead = refs["z"], refs["over"], refs["cover"], refs["dead"]
    for i, row in health.iterrows():
        r = first + i
        vals = [row["branch"], row["sku"], row["description"], row["category"], row["supplier"]]
        for k, v in enumerate(vals, start=1):
            ws.cell(r, k, v).font = f_body
        c = ws.cell(r, 6, f"=IFERROR(INDEX('SKU Classes'!$G${cls_first}:$G${cls_last},"
                          f"MATCH(B{r},'SKU Classes'!$A${cls_first}:$A${cls_last},0)),\"\")")
        c.font, c.alignment = f_link, Alignment(horizontal="center")
        inputs = [(7, row["on_hand"], NUM), (8, row["on_order"], NUM), (9, row["unit_cost"], USD2),
                  (10, row["avg_selling_price"], USD2), (11, row["lead_time_days"], NUM),
                  (12, row["pack_size"], NUM), (13, row["avg_daily_demand"], NUM2),
                  (14, row["std_daily_demand"], NUM2),
                  (15, None if pd.isna(row["days_since_last_sale"]) else int(row["days_since_last_sale"]), NUM)]
        for k, v, fmt in inputs:
            c = ws.cell(r, k, None if v is None else (round(float(v), 4)))
            c.font, c.number_format = f_input, fmt
        formulas = [
            (16, f"={z}*N{r}*SQRT(K{r})", NUM1),
            (17, f"=M{r}*K{r}+P{r}", NUM1),
            (18, f"=G{r}+H{r}", NUM),
            (19, f'=IF(M{r}>0,G{r}/M{r},"")', NUM),
            (20, f'=IF(AND(G{r}>0,OR(ISBLANK(O{r}),O{r}>={dead})),"Dead stock",'
                 f'IF(AND(M{r}>0,R{r}<Q{r}),"Reorder now",'
                 f'IF(AND(M{r}>0,G{r}>M{r}*{over}),"Overstock","Healthy")))', None),
            (21, f'=IF(T{r}="Reorder now",CEILING(MAX(Q{r}+M{r}*{cover}-R{r},0)/L{r},1)*L{r},0)', NUM),
            (22, f"=U{r}*I{r}", USD),
            (23, f"=G{r}*I{r}", USD),
            (24, f'=IF(T{r}="Overstock",(G{r}-M{r}*{over})*I{r},IF(T{r}="Dead stock",G{r}*I{r},0))', USD),
            (25, f'=IF(T{r}="Reorder now",MAX(K{r}-R{r}/M{r},0)*M{r}*J{r},0)', USD),
        ]
        for k, f, fmt in formulas:
            c = ws.cell(r, k, f)
            c.font = f_body
            if fmt:
                c.number_format = fmt
        for k in range(1, len(INV_COLS) + 1):
            ws.cell(r, k).border = box
    last = first + len(health) - 1
    for status, color in STATUS_FILL.items():
        ws.conditional_formatting.add(
            f"T{first}:T{last}",
            FormulaRule(formula=[f'$T{first}="{status}"'], fill=PatternFill("solid", fgColor=color)))
    ws["T4"].comment = Comment(
        "Dead stock: stock on hand and no sale for the dead-stock period.\n"
        "Reorder now: inventory position (on hand + on order) below the reorder point.\n"
        "Overstock: more days of supply than the overstock threshold.\n"
        "Rules are applied in that order.", "Pipeline")
    ws["Q4"].comment = Comment("Reorder point = average daily demand x lead time + safety stock.\n"
                               "Safety stock = z x std daily demand x sqrt(lead time).", "Pipeline")
    tab = Table(displayName="InventoryHealth", ref=f"A4:{get_column_letter(len(INV_COLS))}{last}")
    tab.tableStyleInfo = TableStyleInfo(name="TableStyleLight1", showRowStripes=False)
    ws.add_table(tab)
    ws.freeze_panes = "D5"
    widths = [10, 10, 26, 16, 18, 6, 9, 9, 10, 10, 9, 7, 10, 10, 10, 9, 9, 10, 9, 13, 10, 11, 12, 11, 11]
    _widths(ws, {get_column_letter(i + 1): w for i, w in enumerate(widths)})
    return last


def sheet_reorder(wb, health: pd.DataFrame, abc: pd.DataFrame, inv_first: int = 5) -> None:
    ws = wb.create_sheet("Reorder List")
    _title(ws, "Purchase list: lines to reorder now",
           f"Lines flagged at a {config.SERVICE_LEVEL:.0%} service level, A items first. Values link to the "
           "Inventory sheet; to change which lines appear, filter Inventory by Status.")
    h = health.reset_index().rename(columns={"index": "inv_idx"}).merge(abc[["sku", "abc"]], on="sku")
    h = h[h["status"] == "Reorder now"].sort_values(["abc", "revenue_at_risk"], ascending=[True, False])
    cols = [("Branch", "A", None), ("SKU", "B", None), ("Description", "C", None), ("ABC", "F", None),
            ("Supplier", "E", None), ("On hand", "G", NUM), ("On order", "H", NUM),
            ("Reorder point", "Q", NUM1), ("Lead time (days)", "K", NUM), ("Order qty", "U", NUM),
            ("Order cost", "V", USD), ("Revenue at risk", "Y", USD)]
    _header(ws, 4, [c[0] for c in cols])
    for i, (_, row) in enumerate(h.iterrows()):
        r = 5 + i
        src = inv_first + int(row["inv_idx"])
        for k, (_, L, fmt) in enumerate(cols, start=1):
            c = ws.cell(r, k, f"=Inventory!{L}{src}")
            c.font, c.border = f_link, box
            if fmt:
                c.number_format = fmt
            if L == "F":
                c.alignment = Alignment(horizontal="center")
    last = 4 + len(h)
    tr = last + 1
    ws.cell(tr, 1, "Total").font = f_bold
    for k, L in ((10, "J"), (11, "K"), (12, "L")):
        c = ws.cell(tr, k, f"=SUM({L}5:{L}{last})")
        c.font, c.number_format = f_bold, (NUM if L == "J" else USD)
    ws.freeze_panes = "A5"
    _widths(ws, {"A": 10, "B": 10, "C": 28, "D": 6, "E": 18, "F": 9, "G": 9, "H": 10, "I": 10,
                 "J": 10, "K": 12, "L": 13})


def sheet_quality(wb, log: pd.DataFrame, exceptions: pd.DataFrame) -> None:
    ws = wb.create_sheet("Data Quality")
    _title(ws, "Data quality log",
           "Every rule the pipeline applied, and how many rows it touched. Quarantined rows are in "
           "data/processed/exceptions.csv for review.")
    _header(ws, 4, ["Branch", "Check", "Rows affected", "Action"])
    for i, row in log.iterrows():
        r = 5 + i
        for k, v in enumerate(row.tolist(), start=1):
            c = ws.cell(r, k, v)
            c.font, c.border = (f_input if k == 3 else f_body), box
            if k == 3:
                c.number_format = '#,##0'
    _widths(ws, {"A": 11, "B": 44, "C": 14, "D": 38})


def sheet_summary(wb, findings_text: list[str], monthly_last: int, inv_last: int) -> None:
    ws = wb["Summary"]
    _title(ws, f"{config.COMPANY}: Inventory & Sales Report",
           f"Sales Jan 2024 - Dec 2025, stock count {pd.Timestamp(config.SNAPSHOT_DATE):%d %b %Y}. "
           "Fictional company, simulated data. Built automatically by the Python pipeline.")
    inv = lambda L: f"Inventory!${L}$5:${L}${inv_last}"  # noqa: E731
    yr = f"Monthly!$B$5:$B${monthly_last}"
    tot = f"Monthly!$F$5:$F${monthly_last}"
    gp = f"Monthly!$G$5:$G${monthly_last}"
    tiles = [
        ("Revenue 2025", f"=SUMIFS({tot},{yr},2025)", USD),
        ("Growth vs 2024", f"=SUMIFS({tot},{yr},2025)/SUMIFS({tot},{yr},2024)-1", PCT),
        ("Gross margin 2025", f"=SUMIFS({gp},{yr},2025)/SUMIFS({tot},{yr},2025)", PCT),
        ("Inventory at cost", f"=SUM({inv('W')})", USD),
        ("Excess & dead stock", f"=SUM({inv('X')})", USD),
        ("Lines to reorder now", f'=COUNTIF({inv("T")},"Reorder now")', NUM),
        ("Revenue at risk", f"=SUM({inv('Y')})", USD),
    ]
    for i, (label, formula, fmt) in enumerate(tiles):
        col = 2 + i
        a = ws.cell(4, col, label)
        a.font = Font(name=FONT, size=9, color="555555")
        b = ws.cell(5, col, formula)
        b.font = Font(name=FONT, size=16, bold=True, color=NAVY)
        b.number_format = fmt
        for c in (a, b):
            c.fill, c.alignment = fill_tile, Alignment(horizontal="center", vertical="center")
        ws.column_dimensions[get_column_letter(col)].width = 19
    ws.row_dimensions[5].height = 32
    ws["B6"] = "Excess = stock above the overstock threshold plus all dead stock, at cost. Revenue at risk = expected lost sales during the lead time if 'Reorder now' lines are not ordered today."
    ws["B6"].font = Font(name=FONT, size=8, italic=True, color="666666")

    ws["B8"] = "Key findings"
    ws["B8"].font = Font(name=FONT, size=12, bold=True, color=NAVY)
    for i, text in enumerate(findings_text):
        r = 9 + i
        c = ws.cell(r, 2, f"{i + 1}. {text}")
        c.font, c.alignment = f_body, Alignment(wrap_text=True, vertical="top")
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=8)
        ws.row_dimensions[r].height = 28

    s0 = 9 + len(findings_text) + 1
    ws.cell(s0, 2, "Inventory by status").font = Font(name=FONT, size=12, bold=True, color=NAVY)
    _header(ws, s0 + 1, ["Status", "Lines", "Inventory value", "Excess value", "Order cost"], col=2)
    for i, status in enumerate(["Reorder now", "Dead stock", "Overstock", "Healthy"]):
        r = s0 + 2 + i
        ws.cell(r, 2, status).font = f_body
        ws.cell(r, 3, f'=COUNTIF({inv("T")},B{r})').number_format = NUM
        ws.cell(r, 4, f'=SUMIF({inv("T")},B{r},{inv("W")})').number_format = USD
        ws.cell(r, 5, f'=SUMIF({inv("T")},B{r},{inv("X")})').number_format = USD
        ws.cell(r, 6, f'=SUMIF({inv("T")},B{r},{inv("V")})').number_format = USD
        for k in range(2, 7):
            ws.cell(r, k).border = box
            ws.cell(r, k).font = f_link if k > 2 else f_body
    s_last = s0 + 5

    # Chart 1: monthly revenue by branch
    mws = wb["Monthly"]
    line = LineChart()
    for j, b in enumerate(config.BRANCHES):
        line.add_data(Reference(mws, min_col=3 + j, min_row=4, max_row=monthly_last), titles_from_data=True)
        s = line.series[-1]
        s.graphicalProperties.line.solidFill = BRANCH_COLORS[b]
        s.graphicalProperties.line.width = 22000
        s.smooth = False
    line.set_categories(Reference(mws, min_col=1, min_row=5, max_row=monthly_last))
    _style_chart(line, "Monthly revenue by branch (USD)")
    line.y_axis.numFmt = "$#,##0"
    line.x_axis.number_format = "mmm yy"
    line.height, line.width = 8.5, 17
    ws.add_chart(line, f"B{s_last + 2}")

    # Chart 2: inventory value by status
    bar = BarChart()
    bar.type = "col"
    bar.add_data(Reference(ws, min_col=4, min_row=s0 + 1, max_row=s_last), titles_from_data=True)
    bar.set_categories(Reference(ws, min_col=2, min_row=s0 + 2, max_row=s_last))
    _style_chart(bar, "Inventory value at cost by status")
    bar.legend = None
    bar.y_axis.numFmt = "$#,##0"
    from openpyxl.chart.series import DataPoint
    for idx, status in enumerate(["Reorder now", "Dead stock", "Overstock", "Healthy"]):
        pt = DataPoint(idx=idx)
        pt.graphicalProperties.solidFill = STATUS_BAR[status]
        pt.graphicalProperties.line.noFill = True
        bar.series[0].dPt.append(pt)
    bar.height, bar.width = 8.5, 12
    ws.add_chart(bar, f"F{s_last + 2}")
    ws.column_dimensions["A"].width = 2


def build_report(path, monthly, scorecard, categories, abc, health, log, exceptions, findings_text) -> None:
    wb = Workbook()
    wb.active.title = "Summary"
    refs = sheet_assumptions(wb)
    m_last = sheet_monthly(wb, monthly)
    sheet_branches(wb, m_last, scorecard, categories)
    c_first, c_last = sheet_sku_classes(wb, abc, refs)
    sheet_abc_matrix(wb, c_first, c_last)
    inv_last = sheet_inventory(wb, health, refs, c_first, c_last)
    sheet_reorder(wb, health, abc)
    sheet_quality(wb, log, exceptions)
    sheet_summary(wb, findings_text, m_last, inv_last)
    # Put the assumptions next to the summary so the levers are easy to find
    wb.move_sheet("Assumptions", offset=-(len(wb.sheetnames) - 2))
    for ws in wb.worksheets:
        ws.sheet_properties.tabColor = NAVY if ws.title in ("Summary", "Assumptions") else "9CA3AF"
        ws.page_setup.orientation = "landscape"
        ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True
    from openpyxl.workbook.properties import CalcProperties
    wb.calculation = CalcProperties(fullCalcOnLoad=True)   # Excel recalculates every formula on open
    wb.save(path)
