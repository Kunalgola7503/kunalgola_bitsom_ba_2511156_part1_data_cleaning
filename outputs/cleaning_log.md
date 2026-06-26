# Cleaning Log — Retail Order Data

**Source file:** `data/raw_orders.xlsx` (932 records, 21 columns, unchanged)
**Output file:** `data/cleaned_orders.xlsx` (912 records, 40 columns)

---

## 1. Issues Found in the Raw Data

| # | Issue | Detail |
|---|-------|--------|
| 1 | Inconsistent text casing/spacing | `customer_name`, `segment`, `region`, `category`, `sub_category`, `ship_mode`, `payment_status`, `order_status` all contained mixed UPPERCASE / lowercase / Title Case values and double spaces (e.g. `"HOME OFFICE"`, `"Vikram  Iyer"`, `"office supplies"`). |
| 2 | Four different date formats | `order_date` / `ship_date` were stored as `DD Mon YYYY`, `MM/DD/YYYY`, `DD-MM-YYYY`, and `YYYY-MM-DD` — all in the same column. |
| 3 | Ship date before order date | 21 records had a `ship_date` earlier than `order_date` (impossible shipping timeline). |
| 4 | Missing values | `region` (26 raw / 25 after dedup), `ship_mode` (22 raw / 21 after dedup), `discount` (18). |
| 5 | Discount stored inconsistently | Some discounts were text percentages (`"70%"`, `"85%"`) instead of decimals; some were negative; some exceeded the normal 0–30% range. |
| 6 | Exact duplicate rows | 20 rows were 100% identical copies of another row. |
| 7 | Duplicate order IDs with conflicting data | 12 `order_id` values appeared more than once with **different** field values (different sales amount, status, etc.) even after exact duplicates were removed — 24 rows in total. |
| 8 | Sales/Profit calculation mismatches | 20 records where `quantity × unit_price × (1 − discount) ≠ sales`; 40 records where `sales − cost ≠ profit` (beyond a ₹1 rounding tolerance). |

---

## 2. Cleaning Actions Performed

1. **Text fields** — trimmed leading/trailing spaces, collapsed multiple internal spaces to one, and applied consistent Title Case (Excel equivalent: `=PROPER(TRIM(cell))`). `state` and `city` were already clean and only trimmed defensively.
2. **Dates** — detected each of the 4 raw formats with pattern rules and converted every value to a true Excel date, displayed consistently as `DD-MMM-YYYY` (e.g. `21-Jul-2024`). This avoids any MM/DD vs DD/MM ambiguity. All 932 raw date values parsed successfully (0 unparseable).
3. **Discount** — text percentages converted to decimals (`"70%"` → `0.70`). Values outside the valid 0–30% range (negative or >30%) were flagged invalid and given a `cleaned_discount` of 0 for calculation purposes (original value preserved in the `discount` column for audit).
4. **Duplicates** —
   - 20 fully identical rows removed, keeping the first occurrence.
   - 12 conflicting `order_id` groups (24 rows) were **kept and flagged** (`duplicate_conflict_flag = Yes`) rather than silently deleted, since automatically picking one version risks discarding a legitimate record.
5. **Missing values** — `region` and `ship_mode` filled with `"Unknown"`; `discount` filled with `0` (only applied because all other sales fields on those rows were already valid, per the business rule).
6. **Calculated columns added** (all live Excel formulas in `cleaned_orders.xlsx`, not hardcoded values):
   - `cleaned_discount`, `calculated_sales`, `calculated_profit`, `profit_margin`, `shipping_delay_days`, `order_month`, `order_year`, `order_year_month`, `data_quality_flag`, `include_in_completed_sales`, `is_refunded`.

---

## 3. Business Rules Applied

| Rule | Action Taken |
|------|---------------|
| Missing `region` | Filled as `"Unknown"`; `missing_region_flag = Yes` |
| Missing `ship_mode` | Filled as `"Unknown"`; `missing_ship_mode_flag = Yes` |
| Missing `discount` | Treated as `0` (all other sales fields were valid on these rows); `missing_discount_flag = Yes` |
| Negative discount | `invalid_discount_flag = Yes`, `cleaned_discount = 0`, `data_quality_flag = Invalid` |
| Discount above allowed range (>30%) | Same treatment as negative discount |
| Cancelled orders | Excluded from the completed-sales pivots (`include_in_completed_sales = No`) |
| Failed payments | Excluded from the completed-sales pivots |
| Refunded orders | Summarized separately in `pivot_summary.xlsx` (`Refund_Cancel_Failed_Region` sheet), not mixed into completed sales |
| Ship date before order date | `invalid_shipping_flag = Yes`, `data_quality_flag = Invalid` |

**Completed sales definition (assumption):** a record counts toward "final completed sales" only when `order_status = Completed` **and** `payment_status = Paid`. This was chosen because, after cleaning, those two statuses pair together in 99%+ of completed records — any other combination (Cancelled, Returned, Refunded, Failed, Pending) represents revenue that is not safely realized yet.

---

## 4. Assumptions Made

- **Date format detection** is positional/pattern-based (slash = MM/DD/YYYY, dash = DD-MM-YYYY, ISO = YYYY-MM-DD, text = DD Mon YYYY) rather than relying on Excel's locale-dependent auto-detection, after confirming with the data that slash-dates never have a "month" value above 12 and dash-dates never have a "month" value above 12 in the second position — this pattern was consistent across all 932 rows.
- **Valid discount range** is assumed to be 0%–30%, based on the standard increments (0/5/10/15/20/25%) that make up the vast majority of records.
- For invalid/negative discounts, the original discount value is **not deleted** — it remains visible in the `discount` column — but `cleaned_discount` is set to 0 so that `calculated_sales` is not distorted by a clearly wrong number. This is flagged, not silently fixed.
- "Order count by ship mode" pivot uses **all** cleaned records (not just completed sales), since shipping happens regardless of whether an order is later returned, cancelled, or refunded.
- Calculation-mismatch checks compare the recorded `sales`/`profit` figures against `quantity × unit_price × (1 − discount)` and `sales − cost` **using only rows where the original discount was already valid**, so that an unrelated discount-validity issue doesn't get double-counted as a calculation mismatch.

## 5. Records Removed

- **20 exact duplicate rows** were removed entirely (kept the first occurrence of each).

## 6. Records Flagged (not removed)

- **24 rows** across 12 conflicting `order_id` groups — flagged `duplicate_conflict_flag = Yes` for manual review.
- **30 rows** with an invalid discount (negative or >30%).
- **21 rows** with an invalid shipping date (ship before order).
- **25 rows** with a missing `region` (post-dedup).
- **21 rows** with a missing `ship_mode` (post-dedup).
- **18 rows** with a missing `discount` (filled with 0).
- **20 rows** with a sales calculation mismatch.
- **40 rows** with a profit calculation mismatch.
- Overall: **756 Clean**, **83 Warning**, **73 Invalid** out of 912 final records (see `outputs/data_quality_report.xlsx`).

## 7. Limitations of This Cleaning Process

- The 24 conflicting duplicate rows were **flagged, not resolved** — a business analyst with access to the source systems should determine which version of each conflicting order is correct.
- The 30 invalid-discount rows had their discount zeroed out for calculation purposes; the *true* intended discount for these orders is unknown and cannot be recovered from the data alone.
- "Unknown" fills for `region` and `ship_mode` are a placeholder, not a true value — any region/ship-mode-level analysis should be read with the `Unknown` bucket called out explicitly (see `Region_Sales_Profit` and `Ship_Mode_Orders` sheets, which do show an `Unknown` row).
- Calculation-mismatch flags use a ₹1 tolerance to absorb floating-point/rounding noise; this is a judgment call, not a business-specified threshold.
