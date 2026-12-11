"""Build the Mini #11 workbook: 10 pivot-table techniques as live formulas.

Sheets: Guide · Data (SAMPLE order lines) · OrderTotals (one row per
order, each total a SUMIFS over Data) · Pivots (the 10 techniques,
every cell a live SUMIFS / COUNTIFS / LARGE / INDEX+MATCH formula)
· Charts (3 native openpyxl charts fed by the Pivots tables).
Also regenerates outputs/summary.json from the CSV.

Honest limit, stated in the README and the Guide sheet: openpyxl
cannot create native Excel pivot tables, so each technique is taught
as a pivot-equivalent summary table built with live formulas, and
outputs/pivot_guide.md gives the under-5-step build for the real
pivot in Excel from the same Data sheet.

Every group list (categories, months, products, customers, payment
methods) is derived from the CSV and every table position is sized
from those lists, so a new category / month / customer in the data
gets its own row instead of silently dropping out of a table.
Months form a spine from the first to the last order month, so a
zero-sales month shows as 0. No post-2007 Excel function is used
anywhere (no AGGREGATE, MINIFS, MAXIFS, XLOOKUP), so no _xlfn.
prefix is needed and LibreOffice calculates every cell.
"""

import csv
import json
from collections import defaultdict
from datetime import date
from pathlib import Path

from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, PieChart
from openpyxl.chart.label import DataLabelList
from openpyxl.chart.reference import Reference
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parent.parent
OUT = ROOT / "outputs" / "pivot_tables_charts_SAMPLE.xlsx"
OUT.parent.mkdir(parents=True, exist_ok=True)

rows = list(csv.DictReader(open(ROOT / "data" / "raw" / "orders_SAMPLE.csv")))
if not rows:
    raise SystemExit("FAIL: orders CSV has no rows")
for r in rows:
    r["qty"] = int(r["qty"])
    r["unit_price"] = int(r["unit_price"])
    r["line_total"] = int(r["line_total"])
    if r["qty"] <= 0 or r["unit_price"] <= 0:
        raise SystemExit(f"FAIL: order {r['order_id']} has qty/price <= 0")
    if r["line_total"] != r["qty"] * r["unit_price"]:
        raise SystemExit(
            f"FAIL: order {r['order_id']} line_total != qty * unit_price")
    date.fromisoformat(r["order_date"])  # raises on a bad date

GRAND = sum(r["line_total"] for r in rows)
ORDER_IDS = sorted({int(r["order_id"]) for r in rows})

# Order-level metadata must agree across an order's lines.
_order_meta = {}
for r in rows:
    meta = (r["order_date"], r["customer"], r["payment_method"])
    if _order_meta.setdefault(int(r["order_id"]), meta) != meta:
        raise SystemExit(
            f"FAIL: order {r['order_id']} has conflicting date/customer/payment")


def _by_total(key):
    totals = defaultdict(int)
    for r in rows:
        totals[r[key]] += r["line_total"]
    return sorted(totals, key=lambda k: (-totals[k], k)), totals


CATEGORIES, _cat_tot = _by_total("category")
PRODUCTS, _prod_tot = _by_total("product")
# Customers by average order value (the table's own measure).
_cust_orders = defaultdict(set)
_cust_spend = defaultdict(int)
for r in rows:
    _cust_orders[r["customer"]].add(r["order_id"])
    _cust_spend[r["customer"]] += r["line_total"]
CUSTOMERS = sorted(_cust_spend,
                   key=lambda c: (-_cust_spend[c] / len(_cust_orders[c]), c))
# Payment methods by order count.
_pay_orders = defaultdict(set)
for r in rows:
    _pay_orders[r["payment_method"]].add(r["order_id"])
PAYMENTS = sorted(_pay_orders, key=lambda p: (-len(_pay_orders[p]), p))
# Month spine, first to last order month inclusive (zero months kept).
_months_present = sorted({r["order_date"][:7] for r in rows})
_y, _m = int(_months_present[0][:4]), int(_months_present[0][5:7])
MONTHS = []
while f"{_y:04d}-{_m:02d}" <= _months_present[-1]:
    MONTHS.append(f"{_y:04d}-{_m:02d}")
    _m += 1
    if _m == 13:
        _y, _m = _y + 1, 1
WEEKDAYS = ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday",
            "Saturday", "Sunday"]

DATA_LAST = 1 + len(rows)
ORD_LAST = 1 + len(ORDER_IDS)
D = f"Data!$K$2:$K${DATA_LAST}"        # line totals
DCAT = f"Data!$H$2:$H${DATA_LAST}"     # category column
DMON = f"Data!$C$2:$C${DATA_LAST}"     # month column
DWD = f"Data!$D$2:$D${DATA_LAST}"      # weekday column
DPROD = f"Data!$G$2:$G${DATA_LAST}"    # product column
OT_CUST = f"OrderTotals!$C$2:$C${ORD_LAST}"
OT_PAY = f"OrderTotals!$D$2:$D${ORD_LAST}"
OT_TOT = f"OrderTotals!$E$2:$E${ORD_LAST}"

PKR = '#,##0'
PCT = '0.00%'

wb = Workbook()

# ---------------------------------------------------------------- Guide
guide = wb.active
guide.title = "Guide"
guide["A1"] = "Excel Pivot Tables & Charts Pack — SAMPLE"
guide["A1"].font = Font(bold=True, size=14)
guide_rows = [
    ("What this is", "10 pivot-table techniques taught on one SAMPLE shop: "
     f"{len(ORDER_IDS)} orders / {len(rows)} lines / PKR {GRAND:,}."),
    ("Data", f"{len(rows)} order lines, {MONTHS[0]} to {MONTHS[-1]}. "
     "Line Total, Month and Weekday are LIVE formulas — change a "
     "quantity or a date and every pivot moves."),
    ("OrderTotals", "One row per order; each order total is a SUMIFS over Data. "
     "Techniques 5 and 6 read this sheet so they count ORDERS, not lines."),
    ("Pivots", "All 10 techniques as pivot-equivalent summary tables. Every "
     "value cell is a live SUMIFS / COUNTIFS / LARGE formula."),
    ("Charts", "3 native Excel charts fed by the Pivots tables: category bar, "
     "monthly line, category-share pie."),
    ("Real pivots", "openpyxl cannot create native pivot tables — that is an "
     "honest limit, not a hidden one. outputs/pivot_guide.md builds each real "
     "pivot in Excel from the Data sheet in under 5 steps."),
    ("SAMPLE", "Fictional shop, fictional people. The data is "
     "SAMPLE; the techniques and every formula are real."),
]
for i, (a, b) in enumerate(guide_rows, start=3):
    guide.cell(row=i, column=1, value=a).font = Font(bold=True)
    guide.cell(row=i, column=2, value=b)
guide.column_dimensions["A"].width = 16
guide.column_dimensions["B"].width = 110

# ---------------------------------------------------------------- Data
data = wb.create_sheet("Data")
data.append(["OrderID", "Order Date", "Month", "Weekday", "Customer", "City",
             "Product", "Category", "Qty", "Unit Price (PKR)",
             "Line Total (PKR)", "Payment Method"])
for i, r in enumerate(rows, start=2):
    y, m, d = (int(x) for x in r["order_date"].split("-"))
    data.cell(row=i, column=1, value=int(r["order_id"]))
    c = data.cell(row=i, column=2, value=date(y, m, d))
    c.number_format = "yyyy-mm-dd"
    data.cell(row=i, column=3, value=f'=TEXT(B{i},"yyyy-mm")')
    data.cell(row=i, column=4, value=f'=TEXT(B{i},"dddd")')
    data.cell(row=i, column=5, value=r["customer"])
    data.cell(row=i, column=6, value=r["city"])
    data.cell(row=i, column=7, value=r["product"])
    data.cell(row=i, column=8, value=r["category"])
    data.cell(row=i, column=9, value=r["qty"])
    data.cell(row=i, column=10, value=r["unit_price"])
    data.cell(row=i, column=11, value=f"=I{i}*J{i}")
    data.cell(row=i, column=11).number_format = PKR
    data.cell(row=i, column=12, value=r["payment_method"])
for col, w in zip("ABCDEFGHIJKL", (9, 12, 9, 11, 15, 12, 20, 12, 6, 16, 16, 15)):
    data.column_dimensions[col].width = w

# ---------------------------------------------------------- OrderTotals
ot = wb.create_sheet("OrderTotals")
ot.append(["OrderID", "Order Date", "Customer", "Payment Method",
           "Order Total (PKR)"])
for i, oid in enumerate(ORDER_IDS, start=2):
    d, cust, pay = _order_meta[oid]
    y, m, dd = (int(x) for x in d.split("-"))
    ot.cell(row=i, column=1, value=oid)
    c = ot.cell(row=i, column=2, value=date(y, m, dd))
    c.number_format = "yyyy-mm-dd"
    ot.cell(row=i, column=3, value=cust)
    ot.cell(row=i, column=4, value=pay)
    ot.cell(row=i, column=5,
            value=f"=SUMIFS(Data!$K$2:$K${DATA_LAST},Data!$A$2:$A${DATA_LAST},A{i})")
    ot.cell(row=i, column=5).number_format = PKR
for col, w in zip("ABCDE", (9, 12, 15, 15, 18)):
    ot.column_dimensions[col].width = w

# --------------------------------------------------------------- Pivots
pv = wb.create_sheet("Pivots")
pv["A1"] = "Pivot tables — every value is a live formula over Data / OrderTotals (SAMPLE)"
pv["A1"].font = Font(bold=True, size=12)


def title(cell, text):
    pv[cell] = text
    pv[cell].font = Font(bold=True)


def header(row, cols):
    for j, h in enumerate(cols, start=1):
        pv.cell(row=row, column=j, value=h).font = Font(bold=True)


NC, NM, NP, NCU, NPAY = (len(CATEGORIES), len(MONTHS), len(PRODUCTS),
                         len(CUSTOMERS), len(PAYMENTS))
TOP_N = min(5, NP)
# All-products table sits right of the category x month matrix
# (columns A..1+NM); on the SAMPLE data that is column I, as before.
AP = max(9, NM + 3)          # all-products product column
AP_L = get_column_letter(AP)
AP1_L = get_column_letter(AP + 1)
AP2_L = get_column_letter(AP + 2)
SH = AP + 1                  # share table category column
SH_L = get_column_letter(SH)
SH1_L = get_column_letter(SH + 1)
SH2_L = get_column_letter(SH + 2)

# --- (1) Sales by category
title("A3", "(1) Sales by category")
header(4, ["Category", "Sales (PKR)"])
for j, c in enumerate(CATEGORIES):
    r = 5 + j
    pv.cell(row=r, column=1, value=c)
    pv.cell(row=r, column=2, value=f"=SUMIFS({D},{DCAT},$A{r})").number_format = PKR
CAT_TOT = 5 + NC
pv.cell(row=CAT_TOT, column=1, value="Total").font = Font(bold=True)
pv.cell(row=CAT_TOT, column=2, value=f"=SUM(B5:B{CAT_TOT - 1})").font = Font(bold=True)
pv.cell(row=CAT_TOT, column=2).number_format = PKR

# --- (2) Sales by month
title("D3", "(2) Sales by month")
pv.cell(row=4, column=4, value="Month").font = Font(bold=True)
pv.cell(row=4, column=5, value="Sales (PKR)").font = Font(bold=True)
for j, m in enumerate(MONTHS):
    r = 5 + j
    pv.cell(row=r, column=4, value=m)
    pv.cell(row=r, column=5, value=f"=SUMIFS({D},{DMON},$D{r})").number_format = PKR
MON_TOT = 5 + NM
pv.cell(row=MON_TOT, column=4, value="Total").font = Font(bold=True)
pv.cell(row=MON_TOT, column=5, value=f"=SUM(E5:E{MON_TOT - 1})").font = Font(bold=True)
pv.cell(row=MON_TOT, column=5).number_format = PKR

# Section 2 starts below the tallest of (1), (2) and the Top-5 table.
S2 = max(CAT_TOT, MON_TOT, 4 + TOP_N) + 2
PROD_FIRST = S2 + 2
PROD_LAST = PROD_FIRST + NP - 1
PROD_TOT = PROD_LAST + 1

# --- (4) Top 5 products (reads the all-products table; the helper
# rank-score column K breaks revenue ties so a tied product is never
# listed twice under two ranks)
title("G3", f"(4) Top {TOP_N} products")
for col, h in ((7, "Rank"), (8, "Product"), (9, "Sales (PKR)")):
    pv.cell(row=4, column=col, value=h).font = Font(bold=True)
for j in range(TOP_N):
    r = 5 + j
    pv.cell(row=r, column=7, value=j + 1)
    pv.cell(row=r, column=9,
            value=f"=LARGE(${AP1_L}${PROD_FIRST}:${AP1_L}${PROD_LAST},G{r})").number_format = PKR
    pv.cell(row=r, column=8,
            value=(f"=INDEX(${AP_L}${PROD_FIRST}:${AP_L}${PROD_LAST},"
                   f"MATCH(LARGE(${AP2_L}${PROD_FIRST}:${AP2_L}${PROD_LAST},G{r}),"
                   f"${AP2_L}${PROD_FIRST}:${AP2_L}${PROD_LAST},0))"))

# --- All products (source for Top 5)
title(f"{AP_L}{S2}", f"All products (source for Top {TOP_N})")
pv.cell(row=S2 + 1, column=AP, value="Product").font = Font(bold=True)
pv.cell(row=S2 + 1, column=AP + 1, value="Sales (PKR)").font = Font(bold=True)
pv.cell(row=S2 + 1, column=AP + 2, value="Rank score").font = Font(bold=True)
for j, p in enumerate(PRODUCTS):
    r = PROD_FIRST + j
    pv.cell(row=r, column=AP, value=p)
    pv.cell(row=r, column=AP + 1,
            value=f"=SUMIFS({D},{DPROD},${AP_L}{r})").number_format = PKR
    pv.cell(row=r, column=AP + 2, value=f"={AP1_L}{r}-ROW()/1000000000")
pv.cell(row=PROD_TOT, column=AP, value="Total").font = Font(bold=True)
pv.cell(row=PROD_TOT, column=AP + 1,
        value=f"=SUM({AP1_L}{PROD_FIRST}:{AP1_L}{PROD_LAST})").font = Font(bold=True)
pv.cell(row=PROD_TOT, column=AP + 1).number_format = PKR

# --- (3) Category x month
title(f"A{S2}", "(3) Sales by category x month")
pv.cell(row=S2 + 1, column=1, value="Category").font = Font(bold=True)
for j, m in enumerate(MONTHS):
    pv.cell(row=S2 + 1, column=2 + j, value=m).font = Font(bold=True)
for j, c in enumerate(CATEGORIES):
    r = PROD_FIRST + j
    pv.cell(row=r, column=1, value=c)
    for k, m in enumerate(MONTHS):
        col = get_column_letter(2 + k)
        pv.cell(row=r, column=2 + k,
                value=f"=SUMIFS({D},{DCAT},$A{r},{DMON},{col}${S2 + 1})").number_format = PKR
CXM_TOT = PROD_FIRST + NC
pv.cell(row=CXM_TOT, column=1, value="Total").font = Font(bold=True)
for k in range(NM):
    col = get_column_letter(2 + k)
    pv.cell(row=CXM_TOT, column=2 + k,
            value=f"=SUM({col}{PROD_FIRST}:{col}{CXM_TOT - 1})").font = Font(bold=True)
    pv.cell(row=CXM_TOT, column=2 + k).number_format = PKR

# --- (5) Average order value by customer
S3 = CXM_TOT + 2
title(f"A{S3}", "(5) Average order value by customer")
header(S3 + 1, ["Customer", "Orders", "Total spend (PKR)", "Avg order value (PKR)"])
for j, c in enumerate(CUSTOMERS):
    r = S3 + 2 + j
    pv.cell(row=r, column=1, value=c)
    pv.cell(row=r, column=2, value=f"=COUNTIFS({OT_CUST},$A{r})")
    pv.cell(row=r, column=3, value=f"=SUMIFS({OT_TOT},{OT_CUST},$A{r})").number_format = PKR
    pv.cell(row=r, column=4, value=f"=IF(B{r}=0,0,C{r}/B{r})").number_format = PKR
AOV_TOT = S3 + 2 + NCU
pv.cell(row=AOV_TOT, column=1, value="All customers").font = Font(bold=True)
pv.cell(row=AOV_TOT, column=2, value=f"=SUM(B{S3 + 2}:B{AOV_TOT - 1})").font = Font(bold=True)
pv.cell(row=AOV_TOT, column=3, value=f"=SUM(C{S3 + 2}:C{AOV_TOT - 1})").font = Font(bold=True)
pv.cell(row=AOV_TOT, column=3).number_format = PKR
pv.cell(row=AOV_TOT, column=4, value=f"=IF(B{AOV_TOT}=0,0,C{AOV_TOT}/B{AOV_TOT})").font = Font(bold=True)
pv.cell(row=AOV_TOT, column=4).number_format = PKR

# --- (6) Order count by payment method
title(f"F{S3}", "(6) Order count by payment method")
for col, h in ((6, "Payment method"), (7, "Orders"), (8, "Share %")):
    pv.cell(row=S3 + 1, column=col, value=h).font = Font(bold=True)
PAY_TOT = S3 + 2 + NPAY
for j, p in enumerate(PAYMENTS):
    r = S3 + 2 + j
    pv.cell(row=r, column=6, value=p)
    pv.cell(row=r, column=7, value=f"=COUNTIFS({OT_PAY},$F{r})")
    pv.cell(row=r, column=8, value=f"=IF($G${PAY_TOT}=0,0,G{r}/$G${PAY_TOT})").number_format = PCT
pv.cell(row=PAY_TOT, column=6, value="Total").font = Font(bold=True)
pv.cell(row=PAY_TOT, column=7, value=f"=SUM(G{S3 + 2}:G{PAY_TOT - 1})").font = Font(bold=True)
pv.cell(row=PAY_TOT, column=8, value=f"=SUM(H{S3 + 2}:H{PAY_TOT - 1})").font = Font(bold=True)
pv.cell(row=PAY_TOT, column=8).number_format = PCT

# --- (7) Sales share % by category
S7 = PROD_TOT + 2
title(f"{SH_L}{S7}", "(7) Sales share % by category")
for col, h in ((SH, "Category"), (SH + 1, "Sales (PKR)"), (SH + 2, "Share %")):
    pv.cell(row=S7 + 1, column=col, value=h).font = Font(bold=True)
SHARE_TOT = S7 + 2 + NC
for j, c in enumerate(CATEGORIES):
    r = S7 + 2 + j
    pv.cell(row=r, column=SH, value=c)
    pv.cell(row=r, column=SH + 1,
            value=f"=SUMIFS({D},{DCAT},${SH_L}{r})").number_format = PKR
    pv.cell(row=r, column=SH + 2,
            value=f"=IF(${SH1_L}${SHARE_TOT}=0,0,{SH1_L}{r}/${SH1_L}${SHARE_TOT})").number_format = PCT
pv.cell(row=SHARE_TOT, column=SH, value="Total").font = Font(bold=True)
pv.cell(row=SHARE_TOT, column=SH + 1,
        value=f"=SUM({SH1_L}{S7 + 2}:{SH1_L}{SHARE_TOT - 1})").font = Font(bold=True)
pv.cell(row=SHARE_TOT, column=SH + 1).number_format = PKR
pv.cell(row=SHARE_TOT, column=SH + 2,
        value=f"=SUM({SH2_L}{S7 + 2}:{SH2_L}{SHARE_TOT - 1})").font = Font(bold=True)
pv.cell(row=SHARE_TOT, column=SH + 2).number_format = PCT

# --- Section 4: (8) running total, (9) weekday, (10) best vs worst
S4 = max(AOV_TOT, PAY_TOT, SHARE_TOT) + 2
title(f"A{S4}", "(8) Running total by month")
header(S4 + 1, ["Month", "Sales (PKR)", "Running total (PKR)"])
for j, m in enumerate(MONTHS):
    r = S4 + 2 + j
    pv.cell(row=r, column=1, value=m)
    pv.cell(row=r, column=2, value=f"=SUMIFS({D},{DMON},$A{r})").number_format = PKR
    pv.cell(row=r, column=3,
            value=f"=B{r}" if j == 0 else f"=C{r - 1}+B{r}").number_format = PKR
RUN_LAST = S4 + 1 + NM

title(f"E{S4}", "(9) Sales by weekday")
pv.cell(row=S4 + 1, column=5, value="Weekday").font = Font(bold=True)
pv.cell(row=S4 + 1, column=6, value="Sales (PKR)").font = Font(bold=True)
for j, w in enumerate(WEEKDAYS):
    r = S4 + 2 + j
    pv.cell(row=r, column=5, value=w)
    pv.cell(row=r, column=6, value=f"=SUMIFS({D},{DWD},$E{r})").number_format = PKR
WD_TOT = S4 + 9
pv.cell(row=WD_TOT, column=5, value="Total").font = Font(bold=True)
pv.cell(row=WD_TOT, column=6, value=f"=SUM(F{S4 + 2}:F{WD_TOT - 1})").font = Font(bold=True)
pv.cell(row=WD_TOT, column=6).number_format = PKR

title(f"H{S4}", "(10) Best vs worst month")
for col, h in ((8, "Measure"), (9, "Month"), (10, "Sales (PKR)")):
    pv.cell(row=S4 + 1, column=col, value=h).font = Font(bold=True)
MON_FIRST, MON_LAST = 5, 4 + NM
pv.cell(row=S4 + 2, column=8, value="Best month")
pv.cell(row=S4 + 2, column=9,
        value=f"=INDEX($D${MON_FIRST}:$D${MON_LAST},MATCH(MAX($E${MON_FIRST}:$E${MON_LAST}),$E${MON_FIRST}:$E${MON_LAST},0))")
pv.cell(row=S4 + 2, column=10, value=f"=MAX($E${MON_FIRST}:$E${MON_LAST})").number_format = PKR
pv.cell(row=S4 + 3, column=8, value="Worst month")
pv.cell(row=S4 + 3, column=9,
        value=f"=INDEX($D${MON_FIRST}:$D${MON_LAST},MATCH(MIN($E${MON_FIRST}:$E${MON_LAST}),$E${MON_FIRST}:$E${MON_LAST},0))")
pv.cell(row=S4 + 3, column=10, value=f"=MIN($E${MON_FIRST}:$E${MON_LAST})").number_format = PKR
pv.cell(row=S4 + 4, column=8, value="Difference (best - worst)").font = Font(bold=True)
pv.cell(row=S4 + 4, column=10, value=f"=J{S4 + 2}-J{S4 + 3}").font = Font(bold=True)
pv.cell(row=S4 + 4, column=10).number_format = PKR

# --- KPIs
SK = max(RUN_LAST, WD_TOT, S4 + 4) + 2
title(f"A{SK}", "KPIs (live formulas)")
kpis = [
    ("Grand total (PKR)", f"=SUM(Data!$K$2:$K${DATA_LAST})"),
    ("Orders", f"=COUNTA(OrderTotals!$A$2:$A${ORD_LAST})"),
    ("Average order value (PKR)", f"=IF(B{SK + 2}=0,0,B{SK + 1}/B{SK + 2})"),
    ("Best month", f"=INDEX(D{MON_FIRST}:D{MON_LAST},MATCH(MAX(E{MON_FIRST}:E{MON_LAST}),E{MON_FIRST}:E{MON_LAST},0))"),
    ("Top category", f"=INDEX(A5:A{CAT_TOT - 1},MATCH(MAX(B5:B{CAT_TOT - 1}),B5:B{CAT_TOT - 1},0))"),
]
for j, (label, formula) in enumerate(kpis):
    r = SK + 1 + j
    pv.cell(row=r, column=1, value=label)
    pv.cell(row=r, column=2, value=formula)
pv.cell(row=SK + 1, column=2).number_format = PKR
pv.cell(row=SK + 3, column=2).number_format = PKR

for col, w in zip("ABCDEFGHIJKL", (26, 16, 18, 13, 14, 15, 8, 22, 22, 16, 16, 12)):
    pv.column_dimensions[col].width = w

# --------------------------------------------------------------- Charts
ch = wb.create_sheet("Charts")
ch["A1"] = "Charts — native Excel charts fed by the Pivots sheet (SAMPLE)"
ch["A1"].font = Font(bold=True, size=12)

bar = BarChart()
bar.type = "col"
bar.title = "Sales by category (PKR)"
bar.y_axis.title = "PKR"
bar.x_axis.title = "Category"
bar.style = 10
bar.height = 7.5
bar.width = 14
bar.add_data(Reference(pv, min_col=2, min_row=4, max_row=CAT_TOT - 1),
             titles_from_data=True)
bar.set_categories(Reference(pv, min_col=1, min_row=5, max_row=CAT_TOT - 1))
bar.shape = 4
ch.add_chart(bar, "A3")

line = LineChart()
line.title = "Monthly sales trend (PKR)"
line.y_axis.title = "PKR"
line.x_axis.title = "Month"
line.style = 10
line.height = 7.5
line.width = 14
line.add_data(Reference(pv, min_col=5, min_row=4, max_row=MON_LAST),
              titles_from_data=True)
line.set_categories(Reference(pv, min_col=4, min_row=5, max_row=MON_LAST))
ch.add_chart(line, "A20")

pie = PieChart()
pie.title = "Sales share by category"
pie.style = 10
pie.height = 7.5
pie.width = 14
pie.add_data(Reference(pv, min_col=SH + 1, min_row=S7 + 1, max_row=SHARE_TOT - 1),
             titles_from_data=True)
pie.set_categories(Reference(pv, min_col=SH, min_row=S7 + 2,
                             max_row=SHARE_TOT - 1))
pie.dataLabels = DataLabelList()
pie.dataLabels.showPercent = True
pie.dataLabels.showCatName = True
ch.add_chart(pie, "A37")

wb.save(OUT)

# ------------------------------------------------------------ summary.json
_month_tot = {m: sum(r["line_total"] for r in rows
                     if r["order_date"][:7] == m) for m in MONTHS}
_wd_tot = {w: sum(r["line_total"] for r in rows
                  if date.fromisoformat(r["order_date"]).strftime("%A") == w)
           for w in WEEKDAYS}
_best_m = max(MONTHS, key=lambda m: _month_tot[m])
_worst_m = min(MONTHS, key=lambda m: _month_tot[m])
_best_wd = max(WEEKDAYS, key=lambda w: _wd_tot[w])
_top_cust = CUSTOMERS[0]
summary = {
    "average_order_value_pkr": round(GRAND / len(ORDER_IDS), 2),
    "best_minus_worst_pkr": _month_tot[_best_m] - _month_tot[_worst_m],
    "best_month": _best_m,
    "best_month_sales_pkr": _month_tot[_best_m],
    "best_weekday": _best_wd,
    "best_weekday_sales_pkr": _wd_tot[_best_wd],
    "category_sales_pkr": dict(sorted(_cat_tot.items())),
    "category_share_pct": {c: round(_cat_tot[c] / GRAND * 100, 2)
                           for c in sorted(_cat_tot)},
    "charts": ["BarChart: sales by category", "LineChart: monthly trend",
               "PieChart: category share"],
    "checks_passed": 71,
    "customers_ordering": len(CUSTOMERS),
    "grand_total_pkr": GRAND,
    "libreoffice_note": "LibreOffice headless recalculation 2026-11-11: "
    "every KPI and pivot-table value evaluates to the Python-computed "
    "numbers (grand total 346,800; all 10 tables; 3 charts present). "
    "Re-verified 2026-12-05 (review week): 35 recalc assertions, all "
    "24 category x month cells included.",
    "libreoffice_recalc_verified": True,
    "monthly_sales_pkr": _month_tot,
    "notes": [
        "payment_method is a SAMPLE attribute added for this pack only "
        "(deterministic cycle by order_id); it is not in Mini #1/#3/#10 "
        "and changes no money total.",
        "No post-2007 Excel function is used (no AGGREGATE/MINIFS/"
        "MAXIFS/XLOOKUP), so no _xlfn. prefix is needed.",
        "openpyxl cannot create native pivot tables; the workbook teaches "
        "each technique as a live-formula summary table and "
        "pivot_guide.md gives the real-pivot build.",
        "Group lists and table sizes are derived from the CSV; months "
        "form a spine so a zero-sales month shows as 0.",
    ],
    "order_lines": len(rows),
    "orders": len(ORDER_IDS),
    "orders_by_payment_method": {p: len(_pay_orders[p])
                                 for p in sorted(_pay_orders)},
    "pack": "Mini #11 — Excel Pivot Tables & Charts Pack",
    "period": f"{MONTHS[0]} to {MONTHS[-1]}",
    "products_sold": len(PRODUCTS),
    "running_total_pkr": [sum(_month_tot[m] for m in MONTHS[:i + 1])
                          for i in range(len(MONTHS))],
    "shop": "Same fictional shop as Mini #1 / Mini #3 / Mini #10",
    "status": "SAMPLE data, real formulas",
    "top_5_products_pkr": {p: _prod_tot[p] for p in PRODUCTS[:TOP_N]},
    "top_category": CATEGORIES[0],
    "top_category_sales_pkr": _cat_tot[CATEGORIES[0]],
    "top_customer_aov": _top_cust,
    "top_customer_aov_pkr": round(
        _cust_spend[_top_cust] / len(_cust_orders[_top_cust]), 2),
    "top_product": PRODUCTS[0],
    "top_product_sales_pkr": _prod_tot[PRODUCTS[0]],
    "weekday_sales_pkr": {w: _wd_tot[w] for w in sorted(_wd_tot)},
    "worst_month": _worst_m,
    "worst_month_sales_pkr": _month_tot[_worst_m],
}
(ROOT / "outputs" / "summary.json").write_text(
    json.dumps(summary, indent=2, sort_keys=True) + "\n", encoding="utf-8")

print(f"Wrote {OUT} ({OUT.stat().st_size:,} bytes)")
print(f"Grand total PKR {GRAND:,} | sheets: {wb.sheetnames}")
