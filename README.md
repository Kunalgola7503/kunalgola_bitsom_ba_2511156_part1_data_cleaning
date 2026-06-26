# Business Data Cleaning, Validation & Excel Reporting

## 1. Problem Summary

A retail company exports order-level sales data from multiple internal systems. The export is messy: inconsistent text formatting, mixed date formats, duplicate records, missing values, invalid discounts, sales/profit calculation mismatches, and inconsistent order-status spelling. This project cleans and validates that data, applies the business's data-quality rules, and produces a set of Excel reports a business reviewer can use directly.

## 2. Dataset Description

- **Source:** `data/raw_orders.xlsx` — 932 order records, 21 columns (kept exactly as provided).
- **Fields:** order/customer identifiers, order & ship dates, customer segment/region/state/city, product category/sub-category/name, ship mode, quantity, unit price, discount, sales, cost, profit, payment status, order status.
- **Output:** `data/cleaned_orders.xlsx` — 912 records, 40 columns (20 exact duplicate rows removed; everything else flagged, not deleted).

## 3. Tools Used

- Python (pandas) for data profiling and the cleaning/validation logic
- openpyxl for building native Excel workbooks with **live formulas**, conditional formatting, tables, and charts
- Excel techniques referenced in the task (TRIM, SUBSTITUTE/PROPER-equivalent cleaning, SUMIFS/COUNTIFS/AVERAGEIFS for the pivot-style reports, IFERROR, MONTH/YEAR/TEXT date functions)

## 4. Cleaning Steps Performed

1. Trimmed, de-spaced, and case-standardized all text fields (`customer_name`, `segment`, `region`, `category`, `sub_category`, `ship_mode`, `payment_status`, `order_status`).
2. Detected and parsed 4 different raw date formats into true, consistently-formatted Excel dates (`DD-MMM-YYYY`).
3. Converted text-percentage discounts (e.g. `"70%"`) into decimals and validated every discount against a 0–30% allowed range.
4. Removed 20 fully identical duplicate rows; kept and flagged 24 rows belonging to 12 order IDs with genuinely conflicting data.
5. Filled missing `region` / `ship_mode` with `"Unknown"` and missing `discount` with `0`, each flagged for traceability.
6. Added 11 new calculated columns to `cleaned_orders.xlsx`, almost all implemented as **live Excel formulas**: `cleaned_discount`, `calculated_sales`, `calculated_profit`, `profit_margin`, `shipping_delay_days`, `order_month`, `order_year`, `order_year_month`, `data_quality_flag`, `include_in_completed_sales`, `is_refunded`.

Full details and the reasoning behind every decision are in [`outputs/cleaning_log.md`](outputs/cleaning_log.md).

## 5. Business Rules Applied

| Rule | Applied As |
|---|---|
| Missing region / ship_mode | Filled `"Unknown"`, flagged |
| Missing discount | Filled `0` (only when other sales fields were valid), flagged |
| Negative / out-of-range discount | Flagged invalid, `cleaned_discount` set to 0 |
| Cancelled orders / Failed payments | Excluded from the completed-sales pivots |
| Refunded orders | Summarized separately |
| Ship date before order date | Flagged as invalid shipping record |

## 6. Summary of Data Quality Issues Found

| Category | Count |
|---|---|
| Exact duplicate rows (removed) | 20 |
| Conflicting duplicate order IDs (flagged, kept) | 12 IDs / 24 rows |
| Missing region | 25 |
| Missing ship_mode | 21 |
| Missing discount | 18 |
| Invalid discount (negative or >30%) | 30 |
| Invalid shipping (ship before order) | 21 |
| Sales calculation mismatches | 20 |
| Profit calculation mismatches | 40 |
| **Final record status** | **756 Clean / 83 Warning / 73 Invalid** (of 912) |

Full breakdowns are in [`outputs/data_quality_report.xlsx`](outputs/data_quality_report.xlsx).

## 7. Summary of Final Pivot Reports

`outputs/pivot_summary.xlsx` (all based on Completed + Paid orders unless noted):

- **Sales & Profit by Region** — sorted by Total Sales, descending
- **Sales & Profit by Category and Sub-Category** — filterable table
- **Order Count by Ship Mode** — all records, with a chart
- **Average Profit Margin by Customer Segment**
- **Refunded / Cancelled / Failed Orders by Region** — the excluded/separate population
- **Monthly Sales Trend** — sorted chronologically, with a trend chart

## 8. Key Business Insights

- **South** is the top region by completed sales (₹1.64M), narrowly ahead of **West** (₹1.50M); **North** is the lowest performing of the four real regions (₹1.29M).
- **Technology** is the leading product category by sales (₹2.22M), ahead of Furniture (₹1.93M) and Office Supplies (₹1.86M).
- **Consumer** segment customers carry the highest average profit margin (31.4%), with Corporate the lowest (29.6%) — a fairly tight spread across segments.
- Of 912 cleaned orders: 604 Completed, 163 Returned, 145 Cancelled; 686 Paid, 86 Pending, 71 Refunded, 69 Failed — meaning roughly 1 in 3 orders never converts into "safe" completed revenue, which is worth investigating operationally.
- Shipping is fairly evenly spread across modes (Standard Class, First Class, Second Class, Same Day all in the 200–245 order range), with only 21 orders missing a ship mode.

## 9. Assumptions and Limitations

- Valid discount range assumed to be 0–30%, based on the standard increments seen in the bulk of the data.
- "Completed sales" is defined as `order_status = Completed` **and** `payment_status = Paid`.
- The 24 rows in conflicting duplicate order-id groups were **not** auto-resolved — they need a human decision and are clearly flagged.
- Calculation mismatch checks use a ₹1 tolerance to absorb floating-point noise, not a business-specified threshold.
- See [`outputs/cleaning_log.md`](outputs/cleaning_log.md) for the complete list of assumptions and limitations.

## 10. Screenshots

| File | Shows |
|---|---|
| `screenshots/raw_data_preview.png` | Raw dataset before cleaning |
| `screenshots/cleaned_data_preview.png` | Cleaned dataset with calculated columns |
| `screenshots/pivot_summary_1.png` | Sales & Profit by Region pivot |
| `screenshots/pivot_summary_2.png` | Monthly Sales Trend pivot |

## Repository Structure

```
part1_data_cleaning/
├── data/
│   ├── raw_orders.xlsx
│   └── cleaned_orders.xlsx
├── outputs/
│   ├── data_quality_report.xlsx
│   ├── pivot_summary.xlsx
│   └── cleaning_log.md
├── screenshots/
│   ├── raw_data_preview.png
│   ├── cleaned_data_preview.png
│   ├── pivot_summary_1.png
│   └── pivot_summary_2.png
└── README.md
```
