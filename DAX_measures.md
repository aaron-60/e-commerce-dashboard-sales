# DAX Measures Reference — Olist E-Commerce Dashboard

> Copy each measure into Power BI Desktop → Modeling → New Measure.
> All measures reference the **MASTER_flat** table imported from `olist_project.xlsx`.

---

## Page 1 — Revenue Drivers

### Total Revenue

```dax
Total Revenue = SUM(MASTER_flat[total_item_revenue])
```

- **Visual:** Card (top KPI row)
- **Business insight:** Shows the overall revenue generated across all orders — the primary top-line metric for measuring business scale.

---

### Total Orders

```dax
Total Orders = COUNTROWS(MASTER_flat)
```

- **Visual:** Card (top KPI row)
- **Business insight:** Indicates order volume, which directly correlates with storage demand for an SME eCommerce customer base.

---

### Average Order Value

```dax
Average Order Value = DIVIDE([Total Revenue], [Total Orders])
```

- **Visual:** Card (top KPI row)
- **Business insight:** Higher AOV suggests customers buying bulkier or higher-value goods — these sellers likely need more storage space.

---

### Revenue per Seller

```dax
Revenue per Seller = DIVIDE([Total Revenue], DISTINCTCOUNT(MASTER_flat[seller_id]))
```

- **Visual:** Card (top KPI row)
- **Business insight:** Measures seller productivity — high revenue-per-seller segments are prime targets for self-storage upsell.

---

### Revenue Concentration %

```dax
Revenue Concentration % =
    DIVIDE(
        CALCULATE(
            [Total Revenue],
            TOPN(
                10,
                VALUES(MASTER_flat[seller_id]),
                [Revenue per Seller],
                DESC
            )
        ),
        [Total Revenue]
    )
```

- **Visual:** Card or Gauge
- **Business insight:** Reveals how much revenue is driven by the top 10 sellers — high concentration means a few key accounts drive the business, important for targeted self-storage partnerships.

---

### Revenue by Category (Top 15)

```dax
-- Use in a Bar Chart with:
-- Axis: MASTER_flat[category_name_english]
-- Values: [Total Revenue]
-- Top N filter: Top 15 by [Total Revenue]
```

- **Visual:** Horizontal Bar Chart
- **Business insight:** Identifies which product categories drive the most revenue — categories like electronics, furniture, and housewares imply higher storage needs.

---

### Seller Revenue Scatter

```dax
-- Use in a Scatter Chart with:
-- X-axis: [Total Revenue] (by seller_id)
-- Y-axis: [Total Orders] (by seller_id)
-- Details: MASTER_flat[seller_id]
```

- **Visual:** Scatter Plot
- **Business insight:** Identifies high-value sellers (top-right quadrant) who are the best candidates for self-storage services.

---

### Revenue Share Treemap

```dax
-- Use in a Treemap with:
-- Group: MASTER_flat[category_name_english]
-- Values: [Total Revenue]
```

- **Visual:** Treemap
- **Business insight:** Visual overview of which product categories dominate revenue share — larger tiles = bigger storage opportunity.

---

## Page 2 — Seasonality Effects

### MoM Revenue Growth %

```dax
MoM Revenue Growth % =
    VAR CurrentMonth = [Total Revenue]
    VAR PrevMonth =
        CALCULATE(
            [Total Revenue],
            DATEADD(MASTER_flat[order_purchase_timestamp], -1, MONTH)
        )
    RETURN
        DIVIDE(CurrentMonth - PrevMonth, PrevMonth)
```

- **Visual:** Line Chart (secondary axis or tooltip)
- **Business insight:** Tracks month-over-month momentum — sharp growth months signal peak storage demand windows.

---

### Seasonality Index

```dax
Seasonality Index =
    DIVIDE(
        [Total Revenue],
        AVERAGEX(
            VALUES(MASTER_flat[order_year_month]),
            [Total Revenue]
        )
    )
```

- **Visual:** Card (filtered to selected period)
- **Business insight:** Index > 1.0 means above-average month; helps Lock+Store plan capacity and staffing for seasonal demand spikes.

---

### Peak Month

```dax
Peak Month =
    MAXX(
        TOPN(
            1,
            VALUES(MASTER_flat[order_year_month]),
            [Total Revenue],
            DESC
        ),
        MASTER_flat[order_year_month]
    )
```

- **Visual:** Card
- **Business insight:** Identifies the single highest-revenue month — useful for planning promotional campaigns and ensuring storage availability.

---

### Monthly Revenue Trend

```dax
-- Use in a Line Chart with:
-- X-axis: MASTER_flat[order_year_month]
-- Values: [Total Revenue]
```

- **Visual:** Line Chart
- **Business insight:** Shows the revenue trajectory over time — reveals growth trends and seasonal patterns that affect storage demand.

---

### Quarterly Revenue Comparison

```dax
-- Use in a Clustered Bar Chart with:
-- Axis: MASTER_flat[order_quarter]
-- Values: [Total Revenue]
```

- **Visual:** Clustered Bar Chart
- **Business insight:** Compares quarterly performance to identify which quarters drive the most business activity and storage needs.

---

### Category × Quarter Heatmap

```dax
-- Use in a Matrix with:
-- Rows: MASTER_flat[category_name_english]
-- Columns: MASTER_flat[order_quarter]
-- Values: [Total Revenue]
-- Apply conditional formatting (background color scale)
```

- **Visual:** Matrix with conditional formatting (heatmap)
- **Business insight:** Reveals which product categories peak in which quarters — critical for planning category-specific storage promotions.

---

## Page 3 — Data Quality Gaps

### Total Records

```dax
Total Records = COUNTROWS(MASTER_flat)
```

- **Visual:** Card (top KPI row)
- **Business insight:** Baseline record count for context — establishes the scale of the analysis dataset.

---

### Clean Records

```dax
Clean Records =
    CALCULATE(
        COUNTROWS(MASTER_flat),
        MASTER_flat[record_quality] = "CLEAN"
    )
```

- **Visual:** Card (top KPI row)
- **Business insight:** Number of records passing all quality checks — the trustworthy portion of the dataset.

---

### Flagged Records

```dax
Flagged Records =
    CALCULATE(
        COUNTROWS(MASTER_flat),
        MASTER_flat[record_quality] = "FLAGGED"
    )
```

- **Visual:** Card (top KPI row)
- **Business insight:** Volume of records with data issues — quantifies the scope of data quality problems.

---

### Clean Rate %

```dax
Clean Rate % = DIVIDE([Clean Records], [Total Records])
```

- **Visual:** Card (formatted as %, top KPI row)
- **Business insight:** The overall data reliability score — a clean rate above 90% indicates the dataset is trustworthy for business decisions.

---

### Revenue from Flagged Records

```dax
Revenue from Flagged Records =
    CALCULATE(
        [Total Revenue],
        MASTER_flat[record_quality] = "FLAGGED"
    )
```

- **Visual:** Stacked Bar or Card
- **Business insight:** Quantifies the financial impact of data quality issues — shows how much revenue is associated with questionable records.

---

### Revenue from Clean Records

```dax
Revenue from Clean Records =
    CALCULATE(
        [Total Revenue],
        MASTER_flat[record_quality] = "CLEAN"
    )
```

- **Visual:** Stacked Bar or Card
- **Business insight:** Revenue from verified records — the reliable revenue figure for executive reporting.

---

### Clean vs Flagged by Category

```dax
-- Use in a Stacked Bar Chart with:
-- Axis: MASTER_flat[category_name_english]
-- Legend: MASTER_flat[record_quality]
-- Values: COUNT of order_id
```

- **Visual:** Stacked Bar Chart
- **Business insight:** Shows which product categories have the most data quality issues — helps prioritize data cleanup efforts.

---

### Revenue Impact: Clean vs Flagged

```dax
-- Use in a Clustered Bar Chart with:
-- Axis: "Clean" / "Flagged" (record_quality)
-- Values: [Total Revenue]
```

- **Visual:** Bar Chart
- **Business insight:** Side-by-side comparison of revenue from clean vs flagged records — demonstrates financial risk of ignoring data quality.

---

### DQ Audit Table

```dax
-- Import DQ_Audit sheet as a standalone table
-- Use in a Table visual with conditional formatting:
-- Red background for rows where [% of Total] > 5%
```

- **Visual:** Table with conditional formatting
- **Business insight:** Detailed audit trail showing every data quality check performed — demonstrates analytical rigor to stakeholders.
