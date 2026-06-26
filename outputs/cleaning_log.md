<!-- Author: Pranav Singhal | Student ID: BA2511208 | Course: Certification in Business Analytics with Gen & Agentic AI -->
# Cleaning Log - Part 1: Business Data Cleaning & Validation

**Dataset:** `data/raw_orders.xlsx` (932 rows × 21 columns) → `data/cleaned_orders.xlsx` (912 rows × 31 columns)
**Tools I used:** Python (pandas / openpyxl) in Jupyter, reproducing the standard Excel cleaning operations I would otherwise do by hand (TRIM, SUBSTITUTE, de-duplication, date parsing, calculated columns, pivots).

---

## 1. Issues Found

| # | Issue | Where | Count |
|---|-------|-------|-------|
| 1 | Leading/trailing spaces and double internal spaces | All text fields (e.g. `"  North "`, `"Small  Business"`) | Hundreds |
| 2 | Case inconsistency | `segment`, `region`, `category`, `sub_category`, `ship_mode`, `payment_status`, `order_status` (e.g. `EAST`, `east`, `East `) | Most categorical rows |
| 3 | Missing `region` | region | 26 |
| 4 | Missing `ship_mode` | ship_mode | 22 |
| 5 | Missing `discount` | discount | 18 |
| 6 | Negative discounts | discount (e.g. −0.24) | 16 |
| 7 | Discount above allowed maximum (0.80) | discount (`85%`) | 4 |
| 8 | Discount stored as text percentage | discount (`70%`, `85%`) | 2 (subset of above) |
| 9 | Mixed date formats | `order_date`, `ship_date` (`21 Jul 2024`, `08/31/2024`, `2024-05-24`, `28-11-2024`) | All rows |
| 10 | Ship date earlier than order date | order/ship pair | 22 |
| 11 | Exact duplicate rows | full row | 20 |
| 12 | Conflicting duplicate `order_id` (same ID, different details) | order_id | 12 groups |
| 13 | Sales calculation mismatch vs. reported `sales` | sales | 64 |
| 14 | Profit calculation mismatch vs. reported `profit` | profit | 64 |

---

## 2. Cleaning Actions I Performed

**Text fields** (`customer_name, segment, region, state, city, category, sub_category, ship_mode, payment_status, order_status`)
- I trimmed leading/trailing whitespace (Excel `TRIM`).
- I collapsed repeated internal spaces to a single space (`"Small  Business"` → `"Small Business"`; Excel `TRIM`/`SUBSTITUTE`).
- I standardised everything to Title Case so `EAST`, `east`, `East ` all map to `East` (Excel `PROPER` + Find & Replace).

**Dates**
- I parsed every recorded format (`%d %b %Y`, `%m/%d/%Y`, `%Y-%m-%d`, `%d-%m-%Y`) into one ISO date type. All dates parsed - none were left as unrecognised text.
- I added `shipping_delay_days = ship_date − order_date`. The negative values (22) reveal ship-before-order errors, which I flagged `invalid`.

**Discount**
- I converted text percentages (`70%` → 0.70).
- I imputed missing discount to **0** per the business rule (and flagged `warning`).
- I kept negative discounts and discounts above the allowed maximum visible but flagged them `invalid` (see business rules).

**Duplicates**
- I removed 20 exact duplicate copies (keeping the first occurrence).
- I did **not** delete conflicting `order_id` records - I flagged them `invalid` with the note `conflicting_order_id` for manual review.

---

## 3. Business Rules Applied

| Rule | Decision implemented |
|------|----------------------|
| Missing `region` | Filled `Unknown`, flagged `warning`. |
| Missing `ship_mode` | Filled `Unknown`, flagged `warning`. |
| Missing `discount` | Set to 0, flagged `warning`. |
| Negative discount | Flagged `invalid`. |
| Discount above allowed range | Allowed range assumed **0.00–0.80**; above → flagged `invalid`. |
| Cancelled orders | Excluded from completed-sales pivots. |
| Failed payments | Excluded from completed-sales pivots. |
| Refunded orders | Summarised separately in the problem-orders pivot. |
| Ship date before order date | Flagged `invalid` shipping record. |
| Duplicates | Exact copies removed; conflicting IDs flagged. |

**`data_quality_flag` logic:** `invalid` if any hard error (negative/over-range discount, ship-before-order, sales mismatch, conflicting order_id); `warning` if soft fix (Unknown fill, imputed discount, profit mismatch, or non-completed status); otherwise `clean`. Each row also carries `quality_issue_notes` listing the specific issues.

---

## 4. Calculated Columns I Created

`cleaned_discount`, `calculated_sales` = `quantity × unit_price × (1 − cleaned_discount)`, `calculated_profit` = `calculated_sales − cost`, `profit_margin` = `calculated_profit ÷ calculated_sales`, `shipping_delay_days`, `order_month`, `order_year`, `order_month_name` (YYYY-MM), `data_quality_flag`, `quality_issue_notes`.

---

## 5. Records Removed / Flagged

- **Removed:** 20 exact duplicate rows (932 → 912).
- **Flagged:** 505 `clean`, 313 `warning`, 94 `invalid`. No flagged record was deleted.

---

## 6. Assumptions I Made

1. I treated the allowed discount range as **0.00–0.80** (80%), so 0.55 / 0.65 / 0.70 are valid and `85%` is invalid.
2. I read `order_date` slash dates as US `MM/DD/YYYY` and dash dates as `DD-MM-YYYY`, consistent with the samples I observed.
3. I left the reported `sales`/`profit` untouched and treated my recomputed values as the trusted figures, flagging mismatches rather than silently overwriting them.
4. I defined "Completed sales" as `order_status = Completed` AND `data_quality_flag ≠ invalid`.

---

## 7. Limitations

- Conflicting `order_id` records are flagged but not resolved - resolution needs the source-system of record.
- Ambiguous slash dates (e.g. `06/08/2024`) cannot be 100% disambiguated without source metadata; the documented assumption above is applied uniformly.
- Sales/profit mismatches may reflect legitimate fees/adjustments not present in the dataset; they are surfaced, not corrected.
