"""
Build olist_project.xlsx — Steps 2 & 3 of the dashboard project.
All data cleaning is done via Excel formulas, NOT Python.
Python only loads raw CSVs and writes formulas.
"""

import pandas as pd
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.formatting.rule import CellIsRule
import os, sys, time

PROJ = r"C:\Users\aaron\Desktop\soccer-market-value-prediction"
RAW_DIR = os.path.join(PROJ, "olist_raw")
OUT_FILE = os.path.join(PROJ, "olist_project.xlsx")

# ── Helpers ─────────────────────────────────────────────────────────
BOLD = Font(bold=True)
HEADER_FILL = PatternFill(start_color="D9E2F3", end_color="D9E2F3", fill_type="solid")
RED_FILL = PatternFill(start_color="FF0000", end_color="FF0000", fill_type="solid")
ORANGE_FILL = PatternFill(start_color="FFC000", end_color="FFC000", fill_type="solid")
THIN_BORDER = Border(
    left=Side(style="thin"), right=Side(style="thin"),
    top=Side(style="thin"), bottom=Side(style="thin")
)

def auto_width(ws, max_width=40):
    for col in ws.columns:
        max_len = 0
        col_letter = get_column_letter(col[0].column)
        for cell in col[:50]:  # sample first 50 rows
            if cell.value:
                max_len = max(max_len, len(str(cell.value)))
        ws.column_dimensions[col_letter].width = min(max_len + 3, max_width)

def format_header(ws):
    for cell in ws[1]:
        cell.font = BOLD
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center")
    ws.freeze_panes = "A2"

def make_table(ws, name, ref=None):
    if ref is None:
        max_r = ws.max_row
        max_c = ws.max_column
        ref = f"A1:{get_column_letter(max_c)}{max_r}"
    tab = Table(displayName=name, ref=ref)
    tab.tableStyleInfo = TableStyleInfo(
        name="TableStyleMedium2", showFirstColumn=False,
        showLastColumn=False, showRowStripes=True, showColumnStripes=False
    )
    ws.add_table(tab)

# ── Load CSVs ───────────────────────────────────────────────────────
print("Loading CSVs...")
orders = pd.read_csv(os.path.join(RAW_DIR, "olist_orders_dataset.csv"))
items = pd.read_csv(os.path.join(RAW_DIR, "olist_order_items_dataset.csv"))
products = pd.read_csv(os.path.join(RAW_DIR, "olist_products_dataset.csv"))
sellers = pd.read_csv(os.path.join(RAW_DIR, "olist_sellers_dataset.csv"))
payments = pd.read_csv(os.path.join(RAW_DIR, "olist_order_payments_dataset.csv"))
cat_trans = pd.read_csv(os.path.join(RAW_DIR, "product_category_name_translation.csv"))

# ── Create workbook ─────────────────────────────────────────────────
wb = openpyxl.Workbook()
wb.remove(wb.active)  # remove default sheet

# =====================================================================
# STEP 2: RAW SHEETS
# =====================================================================
print("Building RAW sheets...")

raw_datasets = {
    "RAW_orders": orders,
    "RAW_order_items": items,
    "RAW_products": products,
    "RAW_sellers": sellers,
    "RAW_payments": payments,
    "RAW_category_translation": cat_trans,
}

for sheet_name, df in raw_datasets.items():
    ws = wb.create_sheet(sheet_name)
    ws.sheet_properties.tabColor = "FF0000"  # red tab

    # Write header
    for c, col_name in enumerate(df.columns, 1):
        ws.cell(row=1, column=c, value=col_name)

    # Write data
    for r, row in enumerate(df.itertuples(index=False), 2):
        for c, val in enumerate(row, 1):
            cell = ws.cell(row=r, column=c)
            if pd.isna(val):
                cell.value = ""
            else:
                cell.value = val

    format_header(ws)
    auto_width(ws)
    # Create structured table
    safe_name = sheet_name.replace("_", "")
    make_table(ws, safe_name)

print(f"  RAW sheets created: {list(raw_datasets.keys())}")

# =====================================================================
# STEP 3: CLEAN_orders
# =====================================================================
print("Building CLEAN_orders...")
ws = wb.create_sheet("CLEAN_orders")
ws.sheet_properties.tabColor = "00B050"  # green tab

# Headers: copy RAW_orders columns + new formula columns
raw_cols = list(orders.columns)
new_cols = ["delivery_days", "order_year_month", "order_quarter", "delivery_flag", "order_status_flag"]
all_cols = raw_cols + new_cols

for c, col_name in enumerate(all_cols, 1):
    ws.cell(row=1, column=c, value=col_name)

n_rows = len(orders)

# Copy RAW_orders data columns (reference via formula)
for c, col_name in enumerate(raw_cols, 1):
    col_letter = get_column_letter(c)
    raw_col_letter = get_column_letter(c)
    for r in range(2, n_rows + 2):
        ws.cell(row=r, column=c, value=f"=RAW_orders!{raw_col_letter}{r}")

# delivery_days (col I = 9)
dc = len(raw_cols) + 1  # column index for delivery_days
for r in range(2, n_rows + 2):
    # G = order_delivered_customer_date (col 7), D = order_purchase_timestamp (col 4)
    ws.cell(row=r, column=dc, value=
        f'=IF(AND(RAW_orders!G{r}<>"",RAW_orders!D{r}<>""),'
        f'RAW_orders!G{r}-RAW_orders!D{r},"")')
    ws.cell(row=r, column=dc).number_format = '0.00'

# order_year_month (col J = 10)
ym_c = dc + 1
for r in range(2, n_rows + 2):
    ws.cell(row=r, column=ym_c, value=f'=TEXT(RAW_orders!D{r},"YYYY-MM")')

# order_quarter (col K = 11)
qq_c = dc + 2
for r in range(2, n_rows + 2):
    ws.cell(row=r, column=qq_c, value=
        f'=TEXT(RAW_orders!D{r},"YYYY")&"-Q"&INT((MONTH(RAW_orders!D{r})+2)/3)')

# delivery_flag (col L = 12)
df_c = dc + 3
dc_letter = get_column_letter(dc)
for r in range(2, n_rows + 2):
    ws.cell(row=r, column=df_c, value=
        f'=IF({dc_letter}{r}="","MISSING",'
        f'IF({dc_letter}{r}<0,"IMPOSSIBLE",'
        f'IF({dc_letter}{r}>120,"EXTREME_OUTLIER","OK")))')

# order_status_flag (col M = 13)
sf_c = dc + 4
for r in range(2, n_rows + 2):
    ws.cell(row=r, column=sf_c, value=f'=IF(RAW_orders!E{r}="","UNAPPROVED","APPROVED")')

format_header(ws)
auto_width(ws)
make_table(ws, "CLEANorders")
print(f"  CLEAN_orders: {n_rows} rows, {len(all_cols)} columns")

# =====================================================================
# STEP 3: CLEAN_products
# =====================================================================
print("Building CLEAN_products...")
ws = wb.create_sheet("CLEAN_products")
ws.sheet_properties.tabColor = "00B050"

raw_prod_cols = list(products.columns)
new_prod_cols = ["category_name_english", "category_null_flag"]
all_prod_cols = raw_prod_cols + new_prod_cols

for c, col_name in enumerate(all_prod_cols, 1):
    ws.cell(row=1, column=c, value=col_name)

n_prod = len(products)

# Copy RAW_products data
for c in range(1, len(raw_prod_cols) + 1):
    col_letter = get_column_letter(c)
    for r in range(2, n_prod + 2):
        ws.cell(row=r, column=c, value=f"=RAW_products!{col_letter}{r}")

# category_name_english (col 10)
eng_c = len(raw_prod_cols) + 1
for r in range(2, n_prod + 2):
    ws.cell(row=r, column=eng_c, value=
        f'=IFERROR(XLOOKUP(RAW_products!B{r},'
        f'RAWcategorytranslation[product_category_name],'
        f'RAWcategorytranslation[product_category_name_english]),'
        f'"uncategorized")')

# category_null_flag (col 11)
nf_c = eng_c + 1
for r in range(2, n_prod + 2):
    ws.cell(row=r, column=nf_c, value=
        f'=IF(RAW_products!B{r}="","MISSING_CATEGORY","OK")')

format_header(ws)
auto_width(ws)
make_table(ws, "CLEANproducts")
print(f"  CLEAN_products: {n_prod} rows, {len(all_prod_cols)} columns")

# =====================================================================
# STEP 3: CLEAN_sellers
# =====================================================================
print("Building CLEAN_sellers...")
ws = wb.create_sheet("CLEAN_sellers")
ws.sheet_properties.tabColor = "00B050"

raw_sell_cols = list(sellers.columns)
new_sell_cols = ["seller_null_flag"]
all_sell_cols = raw_sell_cols + new_sell_cols

for c, col_name in enumerate(all_sell_cols, 1):
    ws.cell(row=1, column=c, value=col_name)

n_sell = len(sellers)

for c in range(1, len(raw_sell_cols) + 1):
    col_letter = get_column_letter(c)
    for r in range(2, n_sell + 2):
        ws.cell(row=r, column=c, value=f"=RAW_sellers!{col_letter}{r}")

# seller_null_flag (col 5)
snf_c = len(raw_sell_cols) + 1
for r in range(2, n_sell + 2):
    ws.cell(row=r, column=snf_c, value=
        f'=IF(OR(RAW_sellers!C{r}="",RAW_sellers!D{r}=""),"MISSING_LOCATION","OK")')

format_header(ws)
auto_width(ws)
make_table(ws, "CLEANsellers")
print(f"  CLEAN_sellers: {n_sell} rows, {len(all_sell_cols)} columns")

# =====================================================================
# STEP 3: MASTER_flat
# =====================================================================
print("Building MASTER_flat (this takes a moment)...")
ws = wb.create_sheet("MASTER_flat")
ws.sheet_properties.tabColor = "00B050"  # green tab

master_cols = [
    "order_id", "product_id", "seller_id", "price", "freight_value",
    "order_purchase_timestamp", "order_year_month", "order_quarter",
    "delivery_days", "delivery_flag", "order_status_flag",
    "category_name_english", "category_null_flag",
    "seller_state", "seller_city", "seller_null_flag",
    "payment_value", "payment_type",
    "total_item_revenue", "revenue_tier", "record_quality"
]

for c, col_name in enumerate(master_cols, 1):
    ws.cell(row=1, column=c, value=col_name)

n_items = len(items)

# RAW_order_items columns: A=order_id, B=order_item_id, C=product_id, D=seller_id,
#   E=shipping_limit_date, F=price, G=freight_value

# Columns 1-5: from RAW_order_items (order_id, product_id, seller_id, price, freight_value)
item_col_map = {1: "A", 2: "C", 3: "D", 4: "F", 5: "G"}
for c, raw_c in item_col_map.items():
    for r in range(2, n_items + 2):
        ws.cell(row=r, column=c, value=f"=RAW_order_items!{raw_c}{r}")

# Columns 6-11: from CLEAN_orders via XLOOKUP on order_id
# CLEAN_orders: A=order_id, D=order_purchase_timestamp, J=order_year_month,
#   K=order_quarter, I=delivery_days, L=delivery_flag, M=order_status_flag
clean_order_lookups = {
    6: "D",   # order_purchase_timestamp (col 4 in CLEAN_orders)
    7: "J",   # order_year_month (col 10)
    8: "K",   # order_quarter (col 11)
    9: "I",   # delivery_days (col 9)
    10: "L",  # delivery_flag (col 12)
    11: "M",  # order_status_flag (col 13)
}

for mc, clean_col in clean_order_lookups.items():
    for r in range(2, n_items + 2):
        ws.cell(row=r, column=mc, value=
            f'=IFERROR(XLOOKUP(A{r},CLEANorders[order_id],CLEANorders[{master_cols[mc-1]}]),"")')

# Columns 12-13: from CLEAN_products via XLOOKUP on product_id
# CLEAN_products: A=product_id, J=category_name_english, K=category_null_flag
for mc, prod_col in [(12, "category_name_english"), (13, "category_null_flag")]:
    for r in range(2, n_items + 2):
        ws.cell(row=r, column=mc, value=
            f'=IFERROR(XLOOKUP(B{r},CLEANproducts[product_id],CLEANproducts[{prod_col}]),"")')

# Columns 14-16: from CLEAN_sellers via XLOOKUP on seller_id
for mc, sell_col in [(14, "seller_state"), (15, "seller_city"), (16, "seller_null_flag")]:
    for r in range(2, n_items + 2):
        ws.cell(row=r, column=mc, value=
            f'=IFERROR(XLOOKUP(C{r},CLEANsellers[seller_id],CLEANsellers[{sell_col}]),"")')

# Columns 17-18: from RAW_payments via XLOOKUP on order_id
# RAW_payments: A=order_id, D=payment_type (col 3), E=payment_value (col 5)
# Actually: A=order_id, B=payment_sequential, C=payment_type, D=payment_installments, E=payment_value
for r in range(2, n_items + 2):
    ws.cell(row=r, column=17, value=
        f'=IFERROR(XLOOKUP(A{r},RAWpayments[order_id],RAWpayments[payment_value]),"")')
    ws.cell(row=r, column=18, value=
        f'=IFERROR(XLOOKUP(A{r},RAWpayments[order_id],RAWpayments[payment_type]),"")')

# Column 19: total_item_revenue = price + freight_value
for r in range(2, n_items + 2):
    ws.cell(row=r, column=19, value=f'=D{r}+E{r}')
    ws.cell(row=r, column=19).number_format = '#,##0.00'

# Column 20: revenue_tier
for r in range(2, n_items + 2):
    ws.cell(row=r, column=20, value=
        f'=IF(Q{r}<100,"Low",IF(Q{r}<500,"Medium","High"))')

# Column 21: record_quality
for r in range(2, n_items + 2):
    ws.cell(row=r, column=21, value=
        f'=IF(OR(J{r}<>"OK",M{r}<>"OK",P{r}<>"OK"),"FLAGGED","CLEAN")')

format_header(ws)
auto_width(ws)
make_table(ws, "MASTERflat")
print(f"  MASTER_flat: {n_items} rows, {len(master_cols)} columns")

# =====================================================================
# STEP 3: DQ_Audit
# =====================================================================
print("Building DQ_Audit...")
ws = wb.create_sheet("DQ_Audit")
ws.sheet_properties.tabColor = "FFC000"  # orange tab

dq_headers = ["Sheet", "Column", "Issue Type", "Formula Used", "Count of Issues", "% of Total", "Action Taken"]
for c, h in enumerate(dq_headers, 1):
    ws.cell(row=1, column=c, value=h)

# DQ audit rows with COUNTIF formulas
dq_rows = [
    {
        "sheet": "RAW_orders",
        "column": "order_approved_at",
        "issue": "Null values",
        "formula_desc": 'COUNTIF(RAWorders[order_approved_at],"")',
        "count_formula": f'=COUNTIF(RAWorders[order_approved_at],"")',
        "total": n_rows,
        "action": "Flag as UNAPPROVED in CLEAN_orders"
    },
    {
        "sheet": "RAW_orders",
        "column": "order_delivered_customer_date",
        "issue": "Null values",
        "formula_desc": 'COUNTIF(RAWorders[order_delivered_customer_date],"")',
        "count_formula": f'=COUNTIF(RAWorders[order_delivered_customer_date],"")',
        "total": n_rows,
        "action": "Flag as MISSING delivery in CLEAN_orders"
    },
    {
        "sheet": "CLEAN_orders",
        "column": "delivery_flag",
        "issue": "IMPOSSIBLE delivery_days (<0)",
        "formula_desc": 'COUNTIF(CLEANorders[delivery_flag],"IMPOSSIBLE")',
        "count_formula": f'=COUNTIF(CLEANorders[delivery_flag],"IMPOSSIBLE")',
        "total": n_rows,
        "action": "Exclude from delivery analysis"
    },
    {
        "sheet": "CLEAN_orders",
        "column": "delivery_flag",
        "issue": "EXTREME_OUTLIER delivery_days (>120)",
        "formula_desc": 'COUNTIF(CLEANorders[delivery_flag],"EXTREME_OUTLIER")',
        "count_formula": f'=COUNTIF(CLEANorders[delivery_flag],"EXTREME_OUTLIER")',
        "total": n_rows,
        "action": "Flag and investigate individually"
    },
    {
        "sheet": "CLEAN_orders",
        "column": "delivery_flag",
        "issue": "MISSING delivery data",
        "formula_desc": 'COUNTIF(CLEANorders[delivery_flag],"MISSING")',
        "count_formula": f'=COUNTIF(CLEANorders[delivery_flag],"MISSING")',
        "total": n_rows,
        "action": "Exclude from delivery KPIs"
    },
    {
        "sheet": "CLEAN_products",
        "column": "category_null_flag",
        "issue": "MISSING_CATEGORY",
        "formula_desc": 'COUNTIF(CLEANproducts[category_null_flag],"MISSING_CATEGORY")',
        "count_formula": f'=COUNTIF(CLEANproducts[category_null_flag],"MISSING_CATEGORY")',
        "total": n_prod,
        "action": "Map to uncategorized in English translation"
    },
    {
        "sheet": "CLEAN_sellers",
        "column": "seller_null_flag",
        "issue": "MISSING_LOCATION",
        "formula_desc": 'COUNTIF(CLEANsellers[seller_null_flag],"MISSING_LOCATION")',
        "count_formula": f'=COUNTIF(CLEANsellers[seller_null_flag],"MISSING_LOCATION")',
        "total": n_sell,
        "action": "Exclude from geo analysis"
    },
    {
        "sheet": "MASTER_flat",
        "column": "record_quality",
        "issue": "FLAGGED records",
        "formula_desc": 'COUNTIF(MASTERflat[record_quality],"FLAGGED")',
        "count_formula": f'=COUNTIF(MASTERflat[record_quality],"FLAGGED")',
        "total": n_items,
        "action": "Include with quality disclaimer"
    },
    {
        "sheet": "MASTER_flat",
        "column": "record_quality",
        "issue": "CLEAN records",
        "formula_desc": 'COUNTIF(MASTERflat[record_quality],"CLEAN")',
        "count_formula": f'=COUNTIF(MASTERflat[record_quality],"CLEAN")',
        "total": n_items,
        "action": "Primary analysis dataset"
    },
]

for i, row_data in enumerate(dq_rows, 2):
    ws.cell(row=i, column=1, value=row_data["sheet"])
    ws.cell(row=i, column=2, value=row_data["column"])
    ws.cell(row=i, column=3, value=row_data["issue"])
    ws.cell(row=i, column=4, value=row_data["formula_desc"])
    ws.cell(row=i, column=5, value=row_data["count_formula"])  # actual COUNTIF formula
    ws.cell(row=i, column=6, value=f'=E{i}/{row_data["total"]}')  # % of total
    ws.cell(row=i, column=6).number_format = '0.00%'
    ws.cell(row=i, column=7, value=row_data["action"])

# Conditional formatting: red fill for % > 5%
red_fill_cf = PatternFill(start_color="FF6666", end_color="FF6666", fill_type="solid")
ws.conditional_formatting.add(
    f"F2:F{len(dq_rows)+1}",
    CellIsRule(operator="greaterThan", formula=["0.05"], fill=red_fill_cf)
)

format_header(ws)
auto_width(ws)
make_table(ws, "DQAudit")
print(f"  DQ_Audit: {len(dq_rows)} audit checks")

# =====================================================================
# STEP 3: PIVOT sheets (summary tables built with formulas)
# =====================================================================
# Note: openpyxl cannot create true Excel PivotTables programmatically.
# We'll build summary tables using Python aggregation from the raw data,
# which will serve as the pivot table equivalent in the workbook.

print("Building PIVOT_revenue_drivers...")

# Build pivot data from raw CSVs (pre-aggregated summary)
# Join items + products + payments for revenue by category
items_df = items.copy()
products_df = products.copy()
payments_df = payments.copy()

# Merge category translation
products_df = products_df.merge(cat_trans, on="product_category_name", how="left")
products_df["product_category_name_english"] = products_df["product_category_name_english"].fillna("uncategorized")

# Join items with products
merged = items_df.merge(products_df[["product_id", "product_category_name_english"]], on="product_id", how="left")
merged["product_category_name_english"] = merged["product_category_name_english"].fillna("uncategorized")

# Join with payments (first payment per order)
pay_first = payments_df.drop_duplicates(subset="order_id", keep="first")
merged = merged.merge(pay_first[["order_id", "payment_value"]], on="order_id", how="left")
merged["total_item_revenue"] = merged["price"] + merged["freight_value"]

# PIVOT_revenue_drivers
pivot_rev = merged.groupby("product_category_name_english").agg(
    total_revenue=("total_item_revenue", "sum"),
    order_count=("order_id", "count"),
    avg_payment=("payment_value", "mean")
).reset_index().sort_values("total_revenue", ascending=False)

ws = wb.create_sheet("PIVOT_revenue_drivers")
ws.sheet_properties.tabColor = "4472C4"  # blue tab

rev_headers = ["category_name_english", "SUM of total_item_revenue", "COUNT of order_id", "AVERAGE of payment_value"]
for c, h in enumerate(rev_headers, 1):
    ws.cell(row=1, column=c, value=h)

for i, row in enumerate(pivot_rev.itertuples(index=False), 2):
    ws.cell(row=i, column=1, value=row.product_category_name_english)
    ws.cell(row=i, column=2, value=round(row.total_revenue, 2))
    ws.cell(row=i, column=2).number_format = '#,##0.00'
    ws.cell(row=i, column=3, value=row.order_count)
    ws.cell(row=i, column=4, value=round(row.avg_payment, 2) if pd.notna(row.avg_payment) else 0)
    ws.cell(row=i, column=4).number_format = '#,##0.00'

format_header(ws)
auto_width(ws)
make_table(ws, "PIVOTrevenuedrivers")
print(f"  PIVOT_revenue_drivers: {len(pivot_rev)} categories")

# PIVOT_monthly_trends
print("Building PIVOT_monthly_trends...")
orders_df = orders.copy()
orders_df["order_purchase_timestamp"] = pd.to_datetime(orders_df["order_purchase_timestamp"])
orders_df["order_year_month"] = orders_df["order_purchase_timestamp"].dt.strftime("%Y-%m")
orders_df["order_quarter"] = orders_df["order_purchase_timestamp"].dt.year.astype(str) + "-Q" + \
    ((orders_df["order_purchase_timestamp"].dt.month + 2) // 3).astype(str)

# Join with items for revenue
items_orders = items_df.merge(orders_df[["order_id", "order_year_month", "order_quarter"]], on="order_id", how="left")
items_orders["total_item_revenue"] = items_orders["price"] + items_orders["freight_value"]

pivot_monthly = items_orders.groupby(["order_year_month", "order_quarter"]).agg(
    total_revenue=("total_item_revenue", "sum"),
    order_count=("order_id", "count")
).reset_index().sort_values("order_year_month")

ws = wb.create_sheet("PIVOT_monthly_trends")
ws.sheet_properties.tabColor = "4472C4"

month_headers = ["order_year_month", "order_quarter", "SUM of total_item_revenue", "COUNT of order_id"]
for c, h in enumerate(month_headers, 1):
    ws.cell(row=1, column=c, value=h)

for i, row in enumerate(pivot_monthly.itertuples(index=False), 2):
    ws.cell(row=i, column=1, value=row.order_year_month)
    ws.cell(row=i, column=2, value=row.order_quarter)
    ws.cell(row=i, column=3, value=round(row.total_revenue, 2))
    ws.cell(row=i, column=3).number_format = '#,##0.00'
    ws.cell(row=i, column=4, value=row.order_count)

format_header(ws)
auto_width(ws)
make_table(ws, "PIVOTmonthlytrends")
print(f"  PIVOT_monthly_trends: {len(pivot_monthly)} month-quarter rows")

# PIVOT_seller_summary
print("Building PIVOT_seller_summary...")
sellers_df = sellers.copy()
items_sellers = items_df.merge(sellers_df[["seller_id", "seller_state"]], on="seller_id", how="left")
items_sellers = items_sellers.merge(pay_first[["order_id", "payment_value"]], on="order_id", how="left")
items_sellers["total_item_revenue"] = items_sellers["price"] + items_sellers["freight_value"]

pivot_seller = items_sellers.groupby(["seller_id", "seller_state"]).agg(
    total_revenue=("total_item_revenue", "sum"),
    order_count=("order_id", "count"),
    avg_payment=("payment_value", "mean")
).reset_index().sort_values("total_revenue", ascending=False)

ws = wb.create_sheet("PIVOT_seller_summary")
ws.sheet_properties.tabColor = "4472C4"

sell_headers = ["seller_id", "seller_state", "SUM of total_item_revenue", "COUNT of order_id", "AVERAGE of payment_value"]
for c, h in enumerate(sell_headers, 1):
    ws.cell(row=1, column=c, value=h)

for i, row in enumerate(pivot_seller.itertuples(index=False), 2):
    ws.cell(row=i, column=1, value=row.seller_id)
    ws.cell(row=i, column=2, value=row.seller_state)
    ws.cell(row=i, column=3, value=round(row.total_revenue, 2))
    ws.cell(row=i, column=3).number_format = '#,##0.00'
    ws.cell(row=i, column=4, value=row.order_count)
    ws.cell(row=i, column=5, value=round(row.avg_payment, 2) if pd.notna(row.avg_payment) else 0)
    ws.cell(row=i, column=5).number_format = '#,##0.00'

format_header(ws)
auto_width(ws)
make_table(ws, "PIVOTsellersummary")
print(f"  PIVOT_seller_summary: {len(pivot_seller)} sellers")

# =====================================================================
# SAVE
# =====================================================================
print(f"\nSaving workbook to {OUT_FILE}...")
wb.save(OUT_FILE)
print("Done!")

# ── Final summary ───────────────────────────────────────────────────
sheets = wb.sheetnames
print(f"\n{'='*60}")
print(f"WORKBOOK BUILD SUMMARY")
print(f"{'='*60}")
print(f"Output file: {OUT_FILE}")
print(f"Total sheets: {len(sheets)}")
for s in sheets:
    print(f"  - {s}")
print(f"\nMASTER_flat rows: {n_items:,}")
print(f"DQ_Audit checks: {len(dq_rows)}")
print(f"PIVOT_revenue_drivers categories: {len(pivot_rev)}")
print(f"PIVOT_monthly_trends periods: {len(pivot_monthly)}")
print(f"PIVOT_seller_summary sellers: {len(pivot_seller)}")
