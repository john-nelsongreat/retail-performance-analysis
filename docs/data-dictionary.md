# Data dictionary

The fields of `data/cleaned_transactions.csv`, and the four columns the workbook
adds.

| Field | Type | Permitted values | Notes and provenance |
| --- | --- | --- | --- |
| `transaction_id` | Text | `TXN-nnnnn` | Primary key, re-issued in sequence by rule R10 after refusals and duplicate collapses, so identifiers in the cleaned file are unique and contiguous. |
| `transaction_date` | Date | 2025-12-01 to 2026-11-30 | ISO 8601. The raw extract mixed ISO with slashed day-first and month-first spellings; rule R5 rewrites a date only where the day component proves the order (66 looked day-first, 40 could be proved) and refuses the row where it does not. |
| `product` | Text | 44 distinct line names | As sold, including pack size where the shop prints one. Trimmed only. |
| `category` | Text | 7 categories | Beverages, Food Cupboard, Household, Personal Care, Baby & Child, Stationery, Snacks & Confectionery. Rule R2 folds 30 raw spellings onto that vocabulary. |
| `quantity` | Whole number | 1 and above | Zero and negative quantities are refused: a return is a different record type and this extract does not carry one. |
| `unit_price` | Decimal (2dp) | Naira, positive | Shelf price on that line, clearance prices included. Prices more than 20x the product's own median for the period are refused as keying errors; the multiple is derived from the data, not chosen. |
| `unit_cost` | Decimal (2dp) | Naira, positive | Cost of one unit, drifting month to month with supplier pricing. |
| `revenue` | Decimal (2dp) | Naira | quantity x unit_price, rounded per line. Rule R9 recomputes it wherever the stored figure disagreed. |
| `cost` | Decimal (2dp) | Naira | quantity x unit_cost, rounded per line. |
| `profit` | Decimal (2dp) | Naira, may be negative | revenue less cost. Negative values are legitimate clearance trading and are flagged by R12 rather than dropped. |
| `location` | Text | 5 outlets | Trading name, resolved from 20 raw spellings by rule R3 against the outlet register. |
| `city` | Text | 4 cities | Derived from the outlet, never supplied independently, so the two cannot disagree. Two of the 5 outlets trade in Lagos, which is why there are fewer cities than outlets. |
| `channel` | Text | 5 channels | In-store, Online, WhatsApp, Marketplace, Phone. Resolved from 21 raw spellings by rule R4. |

## Columns the workbook adds

| Column | Type | Formula | Why it exists |
| --- | --- | --- | --- |
| Margin | Percent | `=IF(revenue=0,0,profit/revenue)` | So the margin on a line is visible next to the line, and so a zero-revenue row cannot produce a division error. |
| Month | Text | `=TEXT(date,"yyyy-mm")` | The key every monthly SUMIFS groups on. Kept as `yyyy-mm` so months sort chronologically as text. |
| Revenue as cleaned | Decimal | value, not a formula | The revenue the cleaning pipeline wrote, sitting beside the formula's own answer. The reconciliation proves the two agree on all 50,140 rows. |

## Rule numbers

R1/R13 whitespace, R2 category vocabulary, R3 outlet register, R4 channel
vocabulary, R5 date format, R6 numeric values stored as text, R9 revenue and
profit recomputed from their inputs, R10 transaction ID re-issued, R12 negative
margin flagged and retained. The full accounting, with a count per rule, is on
the workbook's Data Quality sheet and in `evidence/cleaning-stats.json`.
