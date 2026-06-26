# Part 1 - Business Data Cleaning, Validation & Excel Reporting

| | |
|---|---|
| **Author** | Pranav Singhal |
| **Student ID** | BA2511208 |
| **Student Code** | bitsom_ba_2511208 |
| **Course** | Certification in Business Analytics with Gen & Agentic AI |
| **Submission** | Part 1 of 4 - `pranavsinghal_bitsom_ba_2511208_part1_data_cleaning` |

> **Originality & Academic Integrity Declaration**
> This submission is my own original work, produced specifically for this assignment from the provided `raw_orders.xlsx` dataset. All cleaning logic, calculations, validations, pivot summaries, and documentation were carried out and verified by me. I understand and can explain every output presented here. No part of this work has been copied from another student or any external source. Any analytical tooling was used only to support work that I personally reviewed and validated. - *Pranav Singhal (BA2511208)*

## Problem Summary
A retail company exported order-level sales data from multiple internal systems. The raw file contains inconsistent text formatting, mixed date formats, duplicate records, missing values, invalid discounts, calculation mismatches, and order-status inconsistencies. The goal is to produce a clean, validated, analysis-ready dataset plus summary reports for business review.

## Dataset Description
- **Raw:** `data/raw_orders.xlsx` - 932 rows × 21 columns (order, customer, geography, product, financial, and status fields). Left **unchanged**.
- **Cleaned:** `data/cleaned_orders.xlsx` - 912 rows × 31 columns, including standardized fields, eight calculated columns, a `data_quality_flag`, and per-row `quality_issue_notes`.

## Tools Used
I used Python (pandas, openpyxl) in Jupyter, applying the same logic as Excel's `TRIM`, `SUBSTITUTE`, `PROPER`, Find & Replace, date conversion, de-duplication, calculated columns, and PivotTables.

## Cleaning Steps I Performed
1. I kept the raw file untouched and did all my work in a separate cleaned file.
2. I standardized 10 text fields - trimming spaces, collapsing double spaces, fixing case, and merging variant spellings.
3. I parsed every mixed date format into one consistent ISO date and added `shipping_delay_days`.
4. I removed 20 exact duplicate rows and flagged 12 conflicting `order_id` groups instead of deleting them.
5. I applied the business rules for missing values, invalid discounts, and order status.
6. I built the calculated columns (`calculated_sales`, `calculated_profit`, `profit_margin`, and the rest).
7. I generated a multi-sheet data quality report and a six-pivot summary workbook.

## Business Rules Applied
Missing `region`/`ship_mode` → `Unknown` + flag; missing `discount` → 0 + flag; negative or >0.80 discount → `invalid`; ship-before-order → `invalid`; cancelled/failed excluded from completed-sales; refunded summarized separately. Full detail in `outputs/cleaning_log.md`.

## Data Quality Issues Found (summary)
| Category | Finding |
|---|---|
| Duplicates | 20 exact rows removed; 12 conflicting order_id groups flagged |
| Missing values | region 26, ship_mode 22, discount 18 |
| Invalid discounts | 16 negative, 4 above allowed max |
| Date issues | 22 ship-before-order; 0 unparseable |
| Calc mismatches | 64 sales, 64 profit |
| Final flags | **505 clean · 313 warning · 94 invalid** |

## Pivot Report Summary (completed + valid orders)
- **By region:** South leads on sales (₹1.43M); East has the strongest margin (29.9%).
- **By category/sub-category:** Technology → Copiers is the top profit driver (₹183K); Furniture → Tables the weakest within Furniture.
- **By segment:** Home Office has the best margin (30.1%); Small Business the lowest (28.1%) despite the highest sales.
- **Monthly trend:** Feb-2025 (₹387K) and Jun-2024 (₹377K) are peaks; clear seasonality.
- **Problem orders:** Returns concentrate in East/West; cancellations and failed payments skew toward North.

## Key Business Insights
1. **~16% of records are unreliable** (94 invalid + conflicting IDs) - data-entry and system-integration controls need attention before financial reporting.
2. **Margins are tight and uniform (~28–30%)** across regions and segments, so growth must come from volume/mix, not pricing.
3. **Small Business drives the most revenue but the lowest margin** - a candidate for discount-discipline review.
4. **Returns and failed payments cluster regionally**, pointing to logistics (East/West returns) and payment/onboarding (North) follow-ups.

## Assumptions & Limitations
Allowed discount 0–0.80; US `MM/DD` vs `DD-MM` date convention; reported sales/profit preserved with recomputed values trusted. Conflicting IDs and calc mismatches are flagged for manual review, not auto-corrected. See `cleaning_log.md`.

## Repository Structure
```
part1_data_cleaning/
├── data/        raw_orders.xlsx (unchanged), cleaned_orders.xlsx
├── outputs/     data_quality_report.xlsx, pivot_summary.xlsx, cleaning_log.md
├── screenshots/ raw_data_preview.png, cleaned_data_preview.png, pivot_summary_1.png, pivot_summary_2.png
└── README.md
```

## Screenshots Included
`raw_data_preview.png`, `cleaned_data_preview.png`, `pivot_summary_1.png` (sales/profit by region), `pivot_summary_2.png` (profit margin by segment).

## Reproducibility (run the code yourself)
I built this in **`code/Part1_Data_Cleaning.ipynb`** (Jupyter via Anaconda). To reproduce it, open the notebook and choose **Kernel → Restart & Run All**. It reads `data/raw_orders.xlsx` (which I never modify) and rebuilds `cleaned_orders.xlsx`, `data_quality_report.xlsx`, and `pivot_summary.xlsx`. The final line prints `932 raw -> 912 cleaned | 505 clean / 313 warning / 94 invalid`.

In `cleaned_orders.xlsx` I wrote the calculated columns as **live Excel formulas** (for example `calculated_sales = quantity * unit_price * (1 - cleaned_discount)`, `shipping_delay_days = ship_date - order_date`, `order_month = MONTH(order_date)`), so clicking any of those cells in Excel shows the formula. I also kept a second sheet, **`Formula_Reference`**, that lists every formula in one place. The screenshots in `screenshots/` are my own captures taken in Excel. A plain-Python version of the same work (`code/clean_and_report.py`) is included as well.
