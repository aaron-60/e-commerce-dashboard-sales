# E-Commerce Dashboard & Sales Analysis

Power BI dashboard project analyzing the **Brazilian E-Commerce (Olist) dataset** as a proxy for SME eCommerce customers — the target segment for self-storage services.

Built for a data analyst interview at **Lock+Store Singapore**.

---

## Project Structure

```
├── olist_raw/                    # Raw CSV files from Kaggle
│   ├── olist_orders_dataset.csv
│   ├── olist_order_items_dataset.csv
│   ├── olist_products_dataset.csv
│   ├── olist_sellers_dataset.csv
│   ├── olist_order_payments_dataset.csv
│   └── product_category_name_translation.csv
├── olist_project.xlsx            # Complete Excel workbook (14 sheets)
├── DAX_measures.md               # All DAX measures for Power BI
├── POWERBI_SETUP.md              # Step-by-step Power BI setup guide
├── build_workbook.py             # Python script that generates the workbook
└── README.md
```

## Dashboard Pages

| Page | Purpose |
|------|---------|
| **Revenue Drivers** | Which categories and sellers drive the most revenue |
| **Seasonality Effects** | Monthly/quarterly demand patterns for capacity planning |
| **Data Quality Gaps** | Transparent data reliability assessment |

## Dataset

- **Source:** [Brazilian E-Commerce Public Dataset by Olist](https://www.kaggle.com/datasets/olistbr/brazilian-ecommerce)
- **Records:** 112,650 order items across 99,441 orders
- **Sellers:** 3,095 unique sellers
- **Categories:** 72 product categories
- **Time span:** 2016–2018

## Excel Workbook Sheets

| Sheet | Tab Color | Description |
|-------|-----------|-------------|
| RAW_orders | Red | Raw orders data |
| RAW_order_items | Red | Raw order line items |
| RAW_products | Red | Raw product catalog |
| RAW_sellers | Red | Raw seller directory |
| RAW_payments | Red | Raw payment transactions |
| RAW_category_translation | Red | Portuguese → English category mapping |
| CLEAN_orders | Green | Orders with delivery days, flags, and time dimensions |
| CLEAN_products | Green | Products with English category names and null flags |
| CLEAN_sellers | Green | Sellers with location null flags |
| MASTER_flat | Green | Fully joined fact table with XLOOKUP formulas |
| DQ_Audit | Orange | Data quality audit with COUNTIF formulas |
| PIVOT_revenue_drivers | Blue | Revenue summary by category |
| PIVOT_monthly_trends | Blue | Monthly revenue trends |
| PIVOT_seller_summary | Blue | Seller performance summary |

## Key Design Decisions

1. **No Python data cleaning** — All transformations use Excel-native formulas (XLOOKUP, COUNTIF, IF/AND/OR, TEXT) so the workbook is self-contained and auditable
2. **Data quality transparency** — DQ_Audit sheet tracks every null, outlier, and flag with live formulas
3. **Record quality flagging** — Every row in MASTER_flat is marked CLEAN or FLAGGED based on delivery, category, and location data completeness

## Color Theme

| Role | Hex | Usage |
|------|-----|-------|
| Primary | `#1B3A5C` | Backgrounds, borders |
| Accent | `#2E86AB` | Charts, primary series |
| Highlight | `#F4A261` | Secondary series, selections |
| Alert | `#E63946` | Flagged data, outliers |

## How to Use

1. Open `olist_project.xlsx` to explore the data and formulas
2. Follow `POWERBI_SETUP.md` to import into Power BI Desktop
3. Copy DAX measures from `DAX_measures.md` into Power BI
4. Build the 3-page dashboard as described in the setup guide
