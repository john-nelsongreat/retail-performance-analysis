# Retail Performance Analysis — twelve months of trading, in Excel

A full business-performance analysis for **Savannah Mart**, a fictional Nigerian
convenience-retail chain: 50,382 raw point-of-sale rows cleaned against an
independent ground truth, analysed in Python, and delivered as one 14-sheet Excel
workbook with live formulas, 13 charts, an executive dashboard, a data dictionary,
a methodology, eleven findings and ten recommendations.

> **The data is synthetic.** It was generated for this portfolio project by
> `tools/make_dataset.py` and deliberately carries the defects a real
> point-of-sale extract carries. No real client's trading figures appear
> anywhere, and none of the findings describe a real business. The value here is
> the method and the audit trail, and the project says so on its own
> *Read me* sheet.

---

## The workbook, as a spreadsheet application renders it

Every image below is a screenshot of `workbook/recalculated.xlsx` — the shipped
workbook after LibreOffice evaluated every formula — taken by
`tools/shots_workbook.py`. Nothing is a mock-up.

### Executive dashboard

![Executive dashboard: revenue, gross profit, margin and basket value as live formulas, with the monthly series and the category mix beside them](docs/images/workbook-dashboard.png)

The dashboard answers the four questions a manager asks first — how much we
sold, how much we kept, which month moved, which category carries the business —
and every figure on it is a formula over the `Transactions` sheet, not a pasted
number.

### KPI layer

![KPI sheet: twenty indicators, each shown beside the independently computed value from the Python analysis](docs/images/workbook-kpis.png)

Twenty indicators, each defined once on this sheet. The money, margin and share
rows are live formulas over the transaction grid; the counts of distinct values
and the single recorded facts are carried from the analysis, which the sheet's own
footnote says. The last column is the value the independent Python analysis
produced from the same rows, so a figure that drifts is visible without opening
another file.

### Time trend

![Monthly trend: revenue, cost, profit and margin by month with the twelve-month series charted](docs/images/workbook-monthly-trend.png)

Twelve months, the peak in December 2025 and the trough in February 2026, with
the series drawn from the monthly grid rather than typed into the chart.

### Category analysis

![Category sheet: revenue, profit and margin per category plus the category-by-month matrix](docs/images/workbook-category.png)

Seven categories, ranked, with the category-by-month matrix that stands in for a
pivot table (see *Known limitations*).

### Channel analysis

![Channel sheet: five sales channels, their share of revenue and the first-half against second-half shift](docs/images/workbook-channel.png)

Five channels, their share of revenue, and the half-over-half movement that
supports the channel-shift finding.

### Data quality accounting

![Data quality sheet: row accounting, refusal reasons, repairs, and a live reconciliation of raw against cleaned plus refused](docs/images/workbook-data-quality.png)

This is the part most dashboards leave out: where the 242 refused rows went, the
14 reasons that refused them, the 1,231 individual values that were repaired
rather than dropped, and a live formula that proves
50,382 = 50,140 + 242.

### Findings

![Findings sheet: eleven findings, each with its figures and the sheet where they can be checked](docs/images/workbook-findings.png)

Eleven findings. Each names the number behind it and the sheet where that number
can be re-checked, and every one is read from `evidence/analysis.json` at build
time rather than written by hand.

### Recommendations

![Recommendations sheet: ten recommendations, each tied to the finding it follows from](docs/images/workbook-recommendations.png)

Ten recommendations, each tied to a finding. The *Scale* column states only
magnitudes the period data already contains — where the data cannot predict an
uplift, it says what is at stake instead of claiming a gain.

---

## What is in the repository

| Path | What it is |
| --- | --- |
| `workbook/savannah-mart-performance-2026.xlsx` | **The deliverable**: 14 sheets, live formulas, 13 charts |
| `workbook/recalculated.xlsx` | The same workbook after LibreOffice evaluated every formula |
| `workbook/savannah-mart-performance-2026.pdf` | Print-ready export of the recalculated workbook |
| `data/raw_transactions.csv` | The extract as it arrived: 50,382 rows, defects included |
| `data/cleaned_transactions.csv` | The analysed dataset: 50,140 rows |
| `evidence/rejected_rows.csv` | Every refused row with the rule that refused it |
| `evidence/defect-ledger.json` | The 1,497 injected defect instances across 25 classes |
| `evidence/cleaning-stats.json` | The cleaning accounting: refusals, repairs, vocabulary |
| `evidence/cleaning-log.md` | The cleaning run, narrated |
| `evidence/cleaning-verification.md` | The 30 checks the cleaner is graded against |
| `evidence/analysis.json` | Every figure the analysis reports |
| `evidence/workbook-reconciliation-*.md` | The 21 checks that grade the workbook against the CSV |
| `analysis/summary.md` | The analysis written out as text |
| `docs/methodology.md` | The 15-step workflow, step by step |
| `docs/data-dictionary.md` | Every field: type, rule, nulls, how it was derived |
| `docs/case-study.md` | The project as a case study |
| `docs/images/` | The screenshots used on this page |
| `tools/` | Nine Python scripts that regenerate everything above |

`evidence/oracle_clean.csv` and the raw `shots/` captures are deliberately not
committed: the oracle is regenerated by `tools/make_dataset.py` on every run, and
committing a third copy of a 6.7 MB dataset would only bloat the repository.

---

## Technology stack

| Layer | Choice | Why |
| --- | --- | --- |
| Data generation and cleaning | Python 3.13, standard library only (`csv`, `random`, `decimal`, `json`) | Decimal arithmetic so ₦ figures never drift through binary float |
| Analysis | Python 3.13 standard library | The analysis is an *independent* second opinion about the same rows |
| Workbook authoring | `openpyxl` | Formulas, number formats, conditional formats and native charts, written as formulas rather than values |
| Recalculation | LibreOffice Calc (headless) | `openpyxl` writes formulas without cached values, so a real calculation engine has to evaluate them |
| Chart evidence | `PyMuPDF` | The workbook is exported to PDF and each sheet is rendered from that PDF, so a screenshot shows what a reader would see |
| BI tooling | none used | Power BI Desktop is not installed on this machine, so no Power BI artefact exists and none is claimed |

No network access at any point in the pipeline.

---

## Installation and local setup

```
git clone https://github.com/john-nelsongreat/retail-performance-analysis.git
cd retail-performance-analysis
python -m pip install openpyxl PyMuPDF
```

`tools/recalc_workbook.py` and `tools/shots_workbook.py` also need LibreOffice on
PATH (`soffice`). Everything else runs on a stock Python 3.13.

To rebuild the whole project from nothing:

```
python tools/make_dataset.py        # raw extract + the ground truth + the defect ledger
python tools/clean_transactions.py  # cleaned file + cleaning accounting
python tools/verify_cleaning.py     # cleaner graded against the ground truth (30 checks)
python tools/analyse.py             # evidence/analysis.json + analysis/summary.md
python tools/build_workbook.py      # the workbook: formulas, formats, 13 charts
python tools/recalc_workbook.py     # LibreOffice evaluates every formula
python tools/reconcile_workbook.py  # workbook graded against the CSV (21 checks)
python tools/shots_workbook.py      # PDF export, then the screenshots
python tools/write_docs.py          # methodology, data dictionary, case study, README.md
```

`tools/write_docs.py` regenerates the three `docs/` files and a generated
`README.md`. The README in this repository is the hand-maintained landing page, so
running that step here replaces it with the shorter generated summary.

Each step reads only the files the step before it produced, so the pipeline is
re-runnable from a clean checkout and every figure in the workbook has a traceable
origin.

## Usage

**To read the analysis** — open `workbook/recalculated.xlsx`. Start at *Read me*,
which states the period, the row counts and the synthetic-data disclosure, then
*Dashboard*.

**To inspect the formulas** — open `workbook/savannah-mart-performance-2026.xlsx`
in Excel and press `Ctrl+Alt+F9`. The shipped workbook stores formulas without
cached values, so it displays blank cells until a calculation engine runs them;
that is a property of `openpyxl`, not a broken file, and
`workbook/recalculated.xlsx` is what that recalculation produces.

**To check a number** — each KPI sheet row carries the independent Python value in
its last column, and `analysis/summary.md` states the same figure with the rows it
was computed from.

**To audit a refusal** — `evidence/rejected_rows.csv` lists all 242 refused rows
with the reason; `evidence/defect-ledger.json` lists the 1,497 injected defects
the generator admits to planting.

---

## The headline numbers

| Measure | Value |
| --- | --- |
| Period | 2025-12-01 to 2026-11-30 |
| Transactions analysed | 50,140 |
| Revenue | ₦340,633,736.13 |
| Cost of sales | ₦287,998,081.83 |
| Gross profit | ₦52,635,654.30 |
| Gross margin | 15.5% |
| Average basket value | ₦6,793.65 |
| Outlets / cities | 5 / 4 |
| Product categories / lines | 7 / 44 |
| Sales channels | 5 |
| Rows refused by cleaning | 242 of 50,382 |
| Individual values repaired | 1,231 |
| Best month | Dec 2025 (₦34,520,900) |
| Weakest month | Feb 2026 (₦23,421,420) |
| Largest category | Staples (₦90,589,924, 26.6% of revenue) |
| Largest outlet | Savannah Mart Ikeja Galleria (₦86,589,075) |
| Largest channel | In-store (₦226,842,589, 66.6% of revenue) |
| Best-selling line | Baby formula 900 g (₦32,686,319) |

The money totals above are live formulas on the KPI sheet, and each largest and
best-selling figure is a live SUMIFS over its own grid; the choice of which row is
largest is made by the analysis and printed as text. Every one of them is checked
against a recomputation from `data/cleaned_transactions.csv` by
`tools/reconcile_workbook.py`.

---

## Testing and verified results

Three independent layers, all green at the committed bytes. The exact logs are in
`evidence/`; the totals below are quoted from them. `evidence/` keeps every run
that was published rather than only the last one, so the two 2026-12-02 logs record
the 20-check reconciler before it was hardened. The 21 totals below come from
`workbook-reconciliation-2026-12-04T091514Z.md`, which graded the workbook that is
in this repository now.

**1. The cleaner is graded against ground truth it cannot see — 30 of 30 PASS.**
`tools/make_dataset.py` writes `evidence/oracle_clean.csv` (50,342 rows) and a
ledger of the 1,497 defect instances it injected; `tools/verify_cleaning.py`
compares the cleaned output against that oracle row for row and field for field.
The cleaner never reads the oracle. The rows that matter:

- `C1 every cleaned field equals the ground-truth value byte for byte | 0 mismatches across 13 columns`
- `B1 cleaned row count equals oracle minus the fatally defective rows | 50,140 cleaned vs 50,342 oracle - 202 fatal = 50,140`
- `F4 raw rows reconcile with cleaned plus rejected | 50,382 = 50,140 + 242 -> OK`
- `G1 total revenue equals the ground truth summed over the same rows | cleaned NGN 340,633,736.13 vs oracle NGN 340,633,736.13`
- `F1 every loss-making clearance line was retained | 18 of 18 present` — the analysis keeps the lines that lose money on purpose, because a cleaner that quietly deleted inconvenient truth would pass every other check

**2. The workbook is graded against the CSV — 21 of 21 PASS, `RESULT: PASS`.**
`tools/reconcile_workbook.py` recalculates the workbook in LibreOffice and
requires its own figures to equal a fresh computation from the cleaned file:

- `every KPI row's workbook value equals the independently computed value | indicators compared=20 want=20 mismatches=0`
- `every chart draws on real, populated cells inside its grid | charts=13 ranges checked=13 problems=0`
- `no cell in the recalculated workbook evaluated to an error | sheets=14 error cells=0`
- the row accounting, the refusal totals and the reconciliation formula on the
  *Data quality* sheet are evaluated, not eyeballed

The third line exists because a cell that fails to evaluate is not a number, so a
comparison that only reads numbers would drop it from the count instead of
reporting it. The census takes every cell on every sheet.

**3. The prose is generated from the evidence, not typed.** The findings and
recommendation figures in the workbook and in `analysis/summary.md` are read out
of `evidence/analysis.json` at build time, so the text cannot disagree with the
data without the reconciliation turning red.

**What is *not* claimed.** No real client, no A/B test, no realised uplift. The
recommendations are what the synthetic figures support, and the *Read me* sheet and
`docs/methodology.md` both state the synthetic origin.

---

## Project structure

```
tools/        make_dataset.py · clean_transactions.py · verify_cleaning.py · analyse.py
              build_workbook.py · recalc_workbook.py · reconcile_workbook.py
              shots_workbook.py · write_docs.py
data/         raw_transactions.csv (50,382) · cleaned_transactions.csv (50,140)
evidence/     oracle is regenerated · defect-ledger.json · cleaning-stats.json
              rejected_rows.csv · analysis.json · the verification and reconciliation logs
analysis/     summary.md
workbook/     savannah-mart-performance-2026.xlsx · recalculated.xlsx · the PDF export
docs/         methodology.md · data-dictionary.md · case-study.md · images/
```

The 14 sheets: *Read me · Dashboard · KPIs · Monthly trend · Category · Location ·
Channel · Products · Data quality · Data dictionary · Methodology · Findings ·
Recommendations · Transactions*.

---

## Known limitations

- **No pivot tables.** `openpyxl` cannot author a real Excel PivotTable object,
  so the workbook carries SUMIFS/COUNTIFS summary grids and a category-by-month
  matrix instead, which is the equivalent summary and is labelled as such on the
  *Read me* sheet.
- **No Power BI report.** Power BI Desktop is not installed on the machine this
  was built on, so no Power BI deliverable exists and none is claimed.
- **Formulas need a recalculation.** `openpyxl` writes formulas without values,
  so the shipped workbook shows blanks until Excel or LibreOffice calculates it.
  `workbook/recalculated.xlsx` is that calculated copy and is what the
  screenshots show.
- **The data is synthetic**, including the seasonality, the outlet mix and the
  clearance lines. The recommendations follow from the synthetic figures and are
  a demonstration of analysis method, not advice to a real business.
- **Charts are static ranges.** Each chart points at a fixed grid, so adding
  rows to the *Transactions* sheet does not extend a chart automatically; a real
  deployment would use table references.

---

## Documentation

- [`docs/case-study.md`](docs/case-study.md) — the project as a case study: the brief, the decisions, the verification, the limits.
- [`docs/methodology.md`](docs/methodology.md) — the 15-step workflow, from raw inspection to recommendations.
- [`docs/data-dictionary.md`](docs/data-dictionary.md) — every field: type, rule, null handling, derivation.
- [`analysis/summary.md`](analysis/summary.md) — the analysis written out in full.
- [`evidence/`](evidence/) — the raw material behind every number on this page.

Built as a portfolio project (December 2026). Fictional business, synthetic data,
real cleaning rules, real formulas.
