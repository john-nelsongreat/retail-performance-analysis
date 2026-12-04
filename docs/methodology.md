# Methodology

Fifteen steps, in the order they were run. Each step names the script that
performed it and the artefact that records it, so any figure can be traced back
to the rows it came from.

## 1. Raw inspection

`data/raw_transactions.csv` arrived with 50,382 rows and 13 columns. It was read
as text first, not as a spreadsheet, because a spreadsheet silently rewrites
dates and drops leading zeros. The file is the input to everything that follows
and its sha256 is recorded in `evidence/cleaning-stats.json` as `source_sha16`
(`e515a6ed9e3d84c3`).

## 2. Data quality assessment

`tools/clean_transactions.py` scores every row against thirteen rules (R1-R13)
before deciding anything. The assessment is recorded per rule, so a refusal is
never an opinion.

## 3. Missing values

Missing values were counted per field. A row missing the fields a sale cannot
exist without — product, quantity, unit price, unit cost, date, outlet, channel —
was refused; 242 rows were refused in total, every one of them written to
`evidence/rejected_rows.csv` with the rule that refused it. Nothing was imputed:
inventing a price for a line whose price is missing would put a fabricated number
into the revenue total.

| Refusal reason | Rows |
| --- | --- |
| `missing_location` | 55 |
| `missing_channel` | 40 |
| `duplicate_row` | 40 |
| `negative_quantity` | 25 |
| `missing_quantity` | 18 |
| `missing_unit_price` | 12 |
| `zero_unit_price` | 10 |
| `missing_unit_cost` | 10 |
| `missing_product` | 8 |
| `zero_quantity` | 8 |
| `unparseable_date` | 6 |
| `date_out_of_period` | 4 |
| `implausible_unit_price` | 3 |
| `missing_transaction_date` | 3 |

## 4. Duplicates

40 rows were exact duplicates of another row on every field and
were collapsed to one. A duplicate is not a second sale.

## 5. Cleaning and transformation

Repairs, in the pipeline's own words:

| Repair, as logged | Values |
| --- | --- |
| R5 date text re-written as ISO-8601 | 240 |
| R2 category mapped to the controlled vocabulary | 175 |
| R4 channel mapped to the controlled vocabulary | 170 |
| R6 numeric written as text parsed back to a number | 146 |
| R3 outlet mapped to the register | 140 |
| R10 transaction ID re-emitted as TXN-##### | 110 |
| R9 revenue recomputed: the stored figure disagreed with quantity x unit price | 95 |
| R1/R13 whitespace trimmed or collapsed | 85 |
| R9 profit recomputed: the stored figure disagreed with revenue less cost | 70 |

Vocabulary before and after:

| Field | Distinct in raw | Distinct after cleaning |
| --- | --- | --- |
| Category | 30 | 7 |
| Location | 20 | 5 |
| City | 4 | 4 |
| Channel | 21 | 5 |
| Product | 44 | 44 |

Cleaning was worth ₦51,215,840.20: had the raw revenue column been summed as stored it
would have read ₦391,849,576.33 against the analysed ₦340,633,736.13.

## 6. Verification against ground truth

The generator wrote `evidence/oracle_clean.csv` — what the data should look like
after cleaning — and the cleaner never reads it. `tools/verify_cleaning.py`
grades the cleaner's output against that oracle instead, so a cleaning rule that
quietly did nothing would show up as a mismatch rather than as a clean run.

## 7. KPI definition

20 indicators are defined on the workbook's KPI sheet, each with its
definition and the independently computed value beside it, and a difference
column that must read zero. 10 of them are live formulas in column C;
the rest are counts of distinct values or single recorded facts, which the
analysis states and the workbook prints rather than recomputes, and the sheet
says so in its own footnote. Revenue is quantity x unit price rounded
per line; gross profit is revenue less cost of sales; margin is profit divided by
revenue; average transaction value is revenue divided by transaction count.

## 8. Exploratory analysis

`tools/analyse.py` groups the cleaned rows by month, category, outlet, city,
channel, product and weekday, and recomputes each grouping independently. It
asserts that all six groupings sum to the same revenue as the transaction file
before it writes anything: a grouping that loses rows is a bug, not a finding.

## 9. Revenue and profit analysis

Revenue ₦340,633,736.13, cost of sales ₦287,998,081.83, gross profit ₦52,635,654.30, margin 15.5% over
50,140 transactions. The strongest month was Dec 2025 at ₦34,520,900 and the
weakest Feb 2026 at ₦23,421,420.

## 10. Product and category analysis

7 categories and 44 lines. Staples is the largest category at
₦90,589,924 (26.6% of revenue). The Products sheet carries a Pareto view
with a cumulative-share column, and the bottom five lines by profit are listed
separately so a reader can see what is being carried rather than sold.

## 11. Location analysis

5 outlets in 4 cities, computed as two independent groupings over
the same rows. Savannah Mart Ikeja Galleria is the largest at ₦86,589,075.

## 12. Channel analysis

5 channels. In-store leads at ₦226,842,589 (66.6%). The channel
sheet also splits the year into two halves and recomputes the mix for each, which
is where the shift between counter trade and digital orders becomes visible.

## 13. Time trends

Twelve months, 2025-12-01 to 2026-11-30. Monthly revenue, cost, profit, margin, units and
transaction count are all SUMIFS over the transaction sheet keyed on a month
column that is itself a formula on the transaction date, so the trend cannot
disagree with the rows.

## 14. Findings

Eleven findings on the Findings sheet, each stating the figure, the sheet it can
be checked on, and what it implies. No finding is asserted without a cell a
reader can look at.

## 15. Recommendations

Ten recommendations on the Recommendations sheet, each naming the finding it
follows from and the scale of the opportunity in naira.

## Honesty

- The dataset is synthetic. It was generated for this project and its origin is
  disclosed here, in the workbook's Read me sheet and in the case study.
- No figure in this project came from a real business, and the recommendations
  are a demonstration of method rather than advice.
- Power BI Desktop is not installed on this machine, so no Power BI report was
  produced and none is claimed.
- `openpyxl` cannot write a real Excel PivotTable, so the workbook uses
  SUMIFS/COUNTIFS grids and a category-by-month matrix as the equivalent summary.
- The shipped workbook holds formulas without cached values; Excel calculates
  them on open. `workbook/recalculated.xlsx` is the LibreOffice-calculated copy
  that the reconciliation and the screenshots use.
