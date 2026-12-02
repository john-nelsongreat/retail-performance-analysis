# Case study — twelve months of retail trading, turned into decisions

## The brief

A retail business with 5 outlets, 44 product lines and 5 sales
channels had a year of transaction data and no analysis. The ask was the one that
comes up most often in practice: not a dashboard, but an answer to *where did the
money come from, where did it leak, and what should change next quarter*.

**This is a portfolio project on synthetic data.** The dataset was generated for
the project by `tools/make_dataset.py` and given the defects a real
point-of-sale extract has — mixed date formats, duplicated rows, missing values,
numbers stored as text, free-text spellings of the same outlet. No real client's
figures are used, and the conclusions describe the generated data only.

## What arrived

50,382 rows. Summing the revenue column as stored gives ₦391,849,576.33. That number is
wrong, and the interesting part of the project is being able to say by how much
and why: 242 rows were refused, 1,231 individual values were repaired, and
the analysed revenue is ₦340,633,736.13. The difference is not a rounding matter, it
is the distance between a report a manager could act on and one that would
mislead them.

Every refusal is in `evidence/rejected_rows.csv` with the rule that made it, so
the cleaning can be audited line by line rather than taken on trust.

## How it was analysed

Fifteen steps, from raw inspection through to recommendations
(`docs/methodology.md`). Two habits did most of the work:

1. **Ground truth the cleaner cannot see.** The generator wrote an oracle of what
   the cleaned data should be, and a separate script grades the cleaner against
   it. A cleaning rule that silently did nothing would have failed that check
   instead of producing a tidy-looking file.
2. **Recompute everything a second time, differently.** The workbook's figures are
   live SUMIFS formulas over the transaction rows; `tools/analyse.py` computes
   the same figures in Python; `tools/reconcile_workbook.py` then compares the
   LibreOffice-calculated workbook against a third recomputation straight from
   the CSV, grid by grid and chart by chart. All three agree to the kobo.

The result of that third check is in `evidence/`: 20 checks, 20 passing, covering
50,140 transaction rows, 5 summary grids, 16 KPIs and 13 charts.

## What the data said

- Revenue ₦340,633,736.13, gross profit ₦52,635,654.30, margin 15.5% over 50,140 transactions.
- Staples is the largest category at ₦90,589,924, 26.6% of revenue.
- Savannah Mart Ikeja Galleria is the strongest outlet at ₦86,589,075; the outlet spread is wide
  enough that the weakest is carrying cost the strongest is not.
- In-store leads the channels at ₦226,842,589 (66.6%), and the
  first-half against second-half split on the Channel sheet shows the mix moving.
- Dec 2025 was the strongest month at ₦34,520,900 and Feb 2026 the weakest at
  ₦23,421,420, which is the shape of the stock and staffing argument.
- 18 lines were sold below cost and kept in the data as clearance
  trading rather than deleted — they are real margin, negatively.

## What was recommended

Ten recommendations, each tied to the finding it follows from and sized in naira,
are on the Recommendations sheet. They cover the entry-point controls that would
have prevented 242 refusals in the first place, the category and outlet
decisions the spread supports, and the channel shift the half-on-half split makes
visible.

## What it demonstrates

Practical business analysis rather than programming: a raw extract taken to a
defensible answer, with the cleaning accounted for, every figure independently
checked, the charts provably drawn from their own source data, and the
limitations written down instead of hidden.

## Deliverables

The workbook (`workbook/savannah-mart-performance-2026.xlsx`), the raw and
cleaned datasets, the refusal log, the methodology, the data dictionary, this
case study, and screenshots of the workbook as rendered by a spreadsheet
application. The curated set is published under `docs/images/`; `tools/shots_workbook.py`
regenerates the full set into `shots/` locally, and that directory is not committed.
