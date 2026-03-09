# Power BI Setup Instructions — Olist E-Commerce Dashboard

## 1. Import olist_project.xlsx into Power BI Desktop

### Step-by-step:
1. Open **Power BI Desktop**
2. Click **Get Data → Excel Workbook**
3. Browse to `olist_project.xlsx`
4. In the Navigator, select these tables:
   - **MASTER_flat** — Primary fact table (all analysis built on this)
   - **PIVOT_revenue_drivers** — Pre-aggregated revenue by category
   - **PIVOT_monthly_trends** — Pre-aggregated monthly revenue
   - **PIVOT_seller_summary** — Pre-aggregated seller performance
   - **DQ_Audit** — Standalone data quality reference table
5. Click **Load** (not Transform — data is already cleaned via Excel formulas)

### Important Notes:
- Do **NOT** import the RAW_ or CLEAN_ sheets — MASTER_flat already contains all joined data
- If Power BI prompts about formula evaluation, click **OK** to allow
- The PIVOT sheets serve as supplementary summary tables for faster visuals

---

## 2. Column Data Types

After import, verify and set these data types in the **Model view**:

| Column | Data Type | Notes |
|--------|-----------|-------|
| `order_purchase_timestamp` | **Date/Time** | Primary date field for time intelligence |
| `delivery_days` | **Whole Number** | Numeric for calculations |
| `total_item_revenue` | **Decimal Number** | Currency/revenue field |
| `payment_value` | **Decimal Number** | Currency/payment field |
| `price` | **Decimal Number** | Item price |
| `freight_value` | **Decimal Number** | Shipping cost |
| `order_year_month` | **Text** | Keep as text for slicer display |
| `order_quarter` | **Text** | Keep as text for slicer display |
| `delivery_flag` | **Text** | Categorical flag |
| `order_status_flag` | **Text** | Categorical flag |
| `category_null_flag` | **Text** | Categorical flag |
| `seller_null_flag` | **Text** | Categorical flag |
| `record_quality` | **Text** | CLEAN or FLAGGED |
| `revenue_tier` | **Text** | Low / Medium / High |
| `order_id` | **Text** | Identifier, not for aggregation |
| `product_id` | **Text** | Identifier |
| `seller_id` | **Text** | Identifier |

---

## 3. Dashboard Layout — 3 Pages

### Page 1: Revenue Drivers

**Purpose:** Identify which product categories and sellers drive the most revenue — helping Lock+Store target high-value SME segments for self-storage services.

| Visual | Type | Configuration |
|--------|------|---------------|
| Total Revenue | **Card** | Measure: `[Total Revenue]` |
| Total Orders | **Card** | Measure: `[Total Orders]` |
| Avg Order Value | **Card** | Measure: `[Average Order Value]` |
| Revenue per Seller | **Card** | Measure: `[Revenue per Seller]` |
| Revenue by Category | **Bar Chart** | Axis: `category_name_english`, Value: `[Total Revenue]`, Top N: 15 |
| Seller Scatter | **Scatter Plot** | X: `[Total Revenue]`, Y: `[Total Orders]`, Details: `seller_id` |
| Category Treemap | **Treemap** | Group: `category_name_english`, Value: `[Total Revenue]` |
| Slicer: Quarter | **Slicer** | Field: `order_quarter` |
| Slicer: Revenue Tier | **Slicer** | Field: `revenue_tier` |

**Layout tip:** Place the 4 KPI cards across the top. Bar chart left, treemap right. Scatter plot bottom-center. Slicers on the right sidebar.

---

### Page 2: Seasonality Effects

**Purpose:** Reveal seasonal demand patterns to help Lock+Store plan capacity, staffing, and promotional campaigns around peak eCommerce periods.

| Visual | Type | Configuration |
|--------|------|---------------|
| Monthly Revenue Trend | **Line Chart** | X: `order_year_month`, Y: `[Total Revenue]` |
| Quarterly Revenue | **Clustered Bar** | Axis: `order_quarter`, Value: `[Total Revenue]` |
| Category × Quarter Heatmap | **Matrix** | Rows: `category_name_english`, Columns: `order_quarter`, Values: `[Total Revenue]` + conditional formatting (color scale) |
| Peak Month | **Card** | Measure: `[Peak Month]` |
| Seasonality Index | **Card** | Measure: `[Seasonality Index]` |
| Slicer: Category | **Slicer** | Field: `category_name_english` |
| Slicer: Seller State | **Slicer** | Field: `seller_state` |

**Layout tip:** Line chart spans the full top row. Quarterly bar and heatmap matrix side by side in the middle. Cards bottom-left, slicers right sidebar.

---

### Page 3: Data Quality Gaps

**Purpose:** Transparently communicate data reliability — shows the interviewer you understand that insights are only as good as the underlying data.

| Visual | Type | Configuration |
|--------|------|---------------|
| Total Records | **Card** | Measure: `[Total Records]` |
| Clean Rate % | **Card** | Measure: `[Clean Rate %]`, format as % |
| Flagged Count | **Card** | Measure: `[Flagged Records]` |
| Clean vs Flagged by Category | **Stacked Bar** | Axis: `category_name_english`, Legend: `record_quality`, Value: Count of `order_id` |
| Revenue Impact | **Bar Chart** | Axis: `record_quality`, Value: `[Total Revenue]` |
| DQ Audit Table | **Table** | Source: `DQ_Audit` table, conditional formatting: red rows where `% of Total > 5%` |
| Slicer: Issue Type | **Slicer** | Field: `DQ_Audit[Issue Type]` |
| Slicer: Sheet | **Slicer** | Field: `DQ_Audit[Sheet]` |

**Layout tip:** 3 KPI cards across the top. Stacked bar left, revenue impact bar right. DQ Audit table spanning the bottom. Slicers on the right sidebar.

---

## 4. Color Theme

Create a custom Power BI theme JSON file (`olist_theme.json`) or apply these colors manually:

| Role | Hex Code | Usage |
|------|----------|-------|
| **Primary** | `#1B3A5C` | Background accents, card borders, page background tint |
| **Accent** | `#2E86AB` | Bar charts, line charts, primary data series |
| **Highlight** | `#F4A261` | Secondary data series, hover states, selected items |
| **Alert** | `#E63946` | Flagged records, outlier indicators, DQ issue highlights |

### Theme JSON (save as `olist_theme.json` and import via View → Themes → Browse):

```json
{
    "name": "Olist Dashboard",
    "dataColors": [
        "#2E86AB",
        "#F4A261",
        "#1B3A5C",
        "#E63946",
        "#57A773",
        "#8B5CF6",
        "#EC4899",
        "#06B6D4"
    ],
    "background": "#F8F9FA",
    "foreground": "#1B3A5C",
    "tableAccent": "#2E86AB",
    "visualStyles": {
        "*": {
            "*": {
                "general": [{
                    "responsive": true
                }]
            }
        }
    }
}
```

---

## 5. Global Slicers (Pinned to All Pages)

Pin these slicers to **all 3 pages** using **Sync Slicers** (View → Sync Slicers):

| Slicer | Field | Type | Sync |
|--------|-------|------|------|
| Date Range | `order_purchase_timestamp` | Between (date range) | All 3 pages |
| Category | `category_name_english` | Dropdown / List | All 3 pages |

### How to sync:
1. Select the slicer on Page 1
2. Go to **View → Sync Slicers**
3. Check **Sync** and **Visible** for all 3 pages
4. Repeat for each global slicer

---

## 6. Additional Tips for the Interview

### Storytelling Flow:
1. **Page 1** opens with the big picture — "Here's the revenue landscape"
2. **Page 2** digs into timing — "Here's when demand peaks"
3. **Page 3** shows analytical rigor — "Here's how I validated the data"

### Key talking points for Lock+Store:
- Categories like **furniture**, **housewares**, and **electronics** have high revenue AND physical storage needs
- Seasonal peaks (Q4 holiday, Black Friday) drive 20-30% higher order volumes — storage demand follows
- The seller scatter plot identifies **high-value sellers** who are ideal self-storage customers
- Data quality transparency shows you make decisions based on verified data, not assumptions

### Interactivity to demonstrate:
- Cross-filtering between visuals (click a category bar to filter the scatter plot)
- Drill-through from a category to see individual sellers
- Slicer interactions showing how metrics change by quarter or revenue tier
