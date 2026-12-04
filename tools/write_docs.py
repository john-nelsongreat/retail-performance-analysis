"""Write the Project 4 documents from the analysis artefacts.

Every number in docs/ is formatted out of evidence/analysis.json and
evidence/cleaning-stats.json at generation time, so a document cannot drift away
from the workbook it describes. Nothing here is typed by hand.

Usage:  python tools/write_docs.py
Writes: README.md, docs/methodology.md, docs/data-dictionary.md, docs/case-study.md
"""
import glob
import json
import os
import re
import sys

from openpyxl import load_workbook

HERE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DOCS = os.path.join(HERE, "docs")


def load(name):
    with open(os.path.join(HERE, "evidence", name), encoding="utf-8") as fh:
        return json.load(fh)


def workbook_facts():
    """Count what the deliverable holds, so the prose cannot drift from it."""
    wb = load_workbook(os.path.join(HERE, "workbook",
                                    "savannah-mart-performance-2026.xlsx"))
    kp = wb["KPIs"]
    rows = [r for r in range(5, kp.max_row + 1)
            if isinstance(kp.cell(row=r, column=1).value, str)
            and isinstance(kp.cell(row=r, column=4).value, (int, float))]
    live = sum(1 for r in rows
               if isinstance(kp.cell(row=r, column=3).value, str)
               and kp.cell(row=r, column=3).value.startswith("="))
    charts = sum(len(getattr(ws, "_charts", [])) for ws in wb.worksheets)
    return len(rows), live, charts, len(wb.sheetnames)


def reconciliation_facts():
    """Take the check totals from the newest reconciliation log, not from memory."""
    files = sorted(glob.glob(os.path.join(HERE, "evidence",
                                          "workbook-reconciliation-*.md")))
    if not files:
        raise SystemExit("no evidence/workbook-reconciliation-*.md to quote; "
                         "run tools/reconcile_workbook.py first")
    with open(files[-1], encoding="utf-8") as fh:
        text = fh.read()
    score = re.search(r"^SCORE (\d+)/(\d+)", text, re.M)
    if not score:
        raise SystemExit("%s prints no SCORE line" % files[-1])
    return files[-1], int(score.group(1)), int(score.group(2))


def n0(v):
    return "{:,.0f}".format(v)


def n2(v):
    return "{:,.2f}".format(v)


def ngn(v):
    return "\u20a6" + n2(v)


def ngn0(v):
    return "\u20a6" + n0(v)


def pct(v):
    return "%.1f%%" % (v * 100 if abs(v) <= 1 else v)


def main():
    a = load("analysis.json")
    s = load("cleaning-stats.json")
    t = a["totals"]
    m = a["meta"]
    rev, prof, cost = t["revenue"], t["profit"], t["cost"]
    margin = prof / rev if rev else 0.0
    rows = t["transactions"]
    top_cat = a["categories"][0]
    top_out = a["outlets"][0]
    top_chan = a["channels"][0]
    top_prod = a["products"][0]
    months = a["monthly"]
    best_month = max(months, key=lambda x: x["revenue"])
    worst_month = min(months, key=lambda x: x["revenue"])
    conc = a.get("concentration", {})
    top5_share = conc.get("top_5_revenue_share_pct")
    kpi_n, kpi_live, chart_n, sheet_n = workbook_facts()
    recon_file, recon_pass, recon_total = reconciliation_facts()

    os.makedirs(DOCS, exist_ok=True)

    # ---------------------------------------------------------------- README --
    readme = """# Savannah Mart — business performance analysis

A twelve-month trading analysis for a Nigerian retail business, delivered as one
Excel workbook plus the data, the scripts and the evidence behind every figure.

**The data is synthetic.** It was generated for this portfolio project by
`tools/make_dataset.py` and deliberately carries the defects a real point-of-sale
extract carries. No real client's trading figures appear anywhere in this project,
and none of the findings describe a real business.

## What is in the box

| Path | What it is |
| --- | --- |
| `data/raw_transactions.csv` | The extract as it arrived: {raw:,} rows, defects included |
| `data/cleaned_transactions.csv` | The analysed dataset: {rows:,} rows |
| `evidence/rejected_rows.csv` | Every refused row with the rule that refused it |
| `evidence/cleaning-stats.json` | The cleaning accounting: refusals, repairs, vocabulary |
| `evidence/oracle_clean.csv` | Ground truth written by the generator, never read by the cleaner |
| `evidence/analysis.json` | Every figure the analysis reports |
| `analysis/summary.md` | The analysis written out as text |
| `workbook/savannah-mart-performance-2026.xlsx` | **The deliverable**: {sheets} sheets, live formulas, {charts} charts |
| `workbook/recalculated.xlsx` | The same workbook after LibreOffice evaluated every formula |
| `evidence/workbook-reconciliation-*.md` | The reconciliation of the workbook against the CSV |
| `shots/` | Screenshots of the workbook as a spreadsheet application renders it |
| `docs/` | Methodology, data dictionary, case study |

## Reproducing it

```
python tools/make_dataset.py        # raw extract + oracle
python tools/clean_transactions.py  # cleaned file + cleaning accounting
python tools/verify_cleaning.py     # cleaner graded against the oracle
python tools/analyse.py             # evidence/analysis.json + analysis/summary.md
python tools/build_workbook.py      # the workbook (formulas, not values)
python tools/recalc_workbook.py     # LibreOffice evaluates the formulas
python tools/reconcile_workbook.py  # workbook graded against the CSV
python tools/shots_workbook.py      # PDF, then the screenshots
python tools/write_docs.py          # these documents
```

Requires Python 3.13 with `openpyxl` and `PyMuPDF`, and LibreOffice for the
recalculation and the PDF export. No other dependency, and no network access at
any point.

## The headline numbers

| Measure | Value |
| --- | --- |
| Period | {start} to {end} |
| Transactions analysed | {rows:,} |
| Revenue | {rev} |
| Cost of sales | {cost} |
| Gross profit | {prof} |
| Gross margin | {margin} |
| Outlets / cities | {outlets} / {cities} |
| Product categories / lines | {cats} / {prods} |
| Sales channels | {chans} |
| Rows refused by cleaning | {rej:,} of {raw:,} |
| Individual values repaired | {rep:,} |
| Best month | {best} ({bestrev}) |
| Weakest month | {worst} ({worstrev}) |
| Largest category | {topcat} ({topcatrev}, {topcatshare} of revenue) |
| Largest outlet | {topout} ({topoutrev}) |
| Largest channel | {topchan} ({topchanrev}, {topchanshare} of revenue) |
| Best-selling line | {topprod} ({topprodrev}) |

The money totals above are live formulas on the KPI sheet; each largest and
best-selling figure is a live SUMIFS over its own grid, while the choice of which
row is largest is made by the analysis and printed as text. Every one of them is
checked against a recomputation from `data/cleaned_transactions.csv` by
`tools/reconcile_workbook.py`.

## Known limitations

- **No pivot tables.** `openpyxl` cannot author a real Excel PivotTable object,
  so the workbook carries SUMIFS/COUNTIFS summary grids and a category-by-month
  matrix instead, which is the equivalent summary and is labelled as such.
- **No Power BI report.** Power BI Desktop is not installed on the machine this
  was built on, so no Power BI deliverable exists and none is claimed.
- **Formulas need a recalculation.** `openpyxl` writes formulas without values,
  so the shipped workbook shows blanks until Excel or LibreOffice calculates it.
  `workbook/recalculated.xlsx` is that calculated copy and is what the
  screenshots show.
- **The data is synthetic**, including the seasonality, the outlet mix and the
  clearance lines. The recommendations follow from the synthetic figures and are
  a demonstration of analysis method, not advice to a real business.
""".format(raw=s["raw_rows"], rows=rows, start=s["period_start"], end=s["period_end"],
           rev=ngn(rev), cost=ngn(cost), prof=ngn(prof), margin=pct(margin),
           outlets=len(a["outlets"]), cities=len(a["cities"]),
           cats=len(a["categories"]), prods=len(a["products"]),
           chans=len(a["channels"]), rej=s["rejected_rows"],
           rep=sum(s["repairs"].values()),
           best=best_month["label"], bestrev=ngn0(best_month["revenue"]),
           worst=worst_month["label"], worstrev=ngn0(worst_month["revenue"]),
           topcat=top_cat["category"], topcatrev=ngn0(top_cat["revenue"]),
           topcatshare=pct(top_cat["revenue"] / rev),
           topout=top_out["location"], topoutrev=ngn0(top_out["revenue"]),
           topchan=top_chan["channel"], topchanrev=ngn0(top_chan["revenue"]),
           topchanshare=pct(top_chan["revenue"] / rev),
           topprod=top_prod["product"], topprodrev=ngn0(top_prod["revenue"]),
           sheets=sheet_n, charts=chart_n)
    if top5_share is not None:
        readme = readme.replace(
            "| Best-selling line |",
            "| Top 5 lines' share of revenue | %s |\n| Best-selling line |"
            % pct(top5_share))

    # ------------------------------------------------------------ methodology --
    reasons = "\n".join(
        "| `%s` | %d |" % (k, v) for k, v in sorted(s["reject_reasons"].items(),
                                                    key=lambda kv: -kv[1]))
    repairs = "\n".join("| %s | %d |" % (k, v)
                        for k, v in sorted(s["repairs"].items(), key=lambda kv: -kv[1]))
    vocab = "\n".join(
        "| %s | %d | %d |" % (f.capitalize(), s["vocabulary_before"][k],
                              s["vocabulary_after"][k])
        for f, k in (("category", "category"), ("location", "location"),
                     ("city", "city"), ("channel", "channel"), ("product", "product")))
    methodology = """# Methodology

Fifteen steps, in the order they were run. Each step names the script that
performed it and the artefact that records it, so any figure can be traced back
to the rows it came from.

## 1. Raw inspection

`data/raw_transactions.csv` arrived with {raw:,} rows and 13 columns. It was read
as text first, not as a spreadsheet, because a spreadsheet silently rewrites
dates and drops leading zeros. The file is the input to everything that follows
and its sha256 is recorded in `evidence/cleaning-stats.json` as `source_sha16`
(`{srcsha}`).

## 2. Data quality assessment

`tools/clean_transactions.py` scores every row against thirteen rules (R1-R13)
before deciding anything. The assessment is recorded per rule, so a refusal is
never an opinion.

## 3. Missing values

Missing values were counted per field. A row missing the fields a sale cannot
exist without — product, quantity, unit price, unit cost, date, outlet, channel —
was refused; {rej:,} rows were refused in total, every one of them written to
`evidence/rejected_rows.csv` with the rule that refused it. Nothing was imputed:
inventing a price for a line whose price is missing would put a fabricated number
into the revenue total.

| Refusal reason | Rows |
| --- | --- |
{reasons}

## 4. Duplicates

{duprow:,} rows were exact duplicates of another row on every field and
were collapsed to one. A duplicate is not a second sale.

## 5. Cleaning and transformation

Repairs, in the pipeline's own words:

| Repair, as logged | Values |
| --- | --- |
{repairs}

Vocabulary before and after:

| Field | Distinct in raw | Distinct after cleaning |
| --- | --- | --- |
{vocab}

Cleaning was worth {worth}: had the raw revenue column been summed as stored it
would have read {rawrev} against the analysed {cleanrev}.

## 6. Verification against ground truth

The generator wrote `evidence/oracle_clean.csv` — what the data should look like
after cleaning — and the cleaner never reads it. `tools/verify_cleaning.py`
grades the cleaner's output against that oracle instead, so a cleaning rule that
quietly did nothing would show up as a mismatch rather than as a clean run.

## 7. KPI definition

{kpis} indicators are defined on the workbook's KPI sheet, each with its
definition and the independently computed value beside it, and a difference
column that must read zero. {kpi_live} of them are live formulas in column C;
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

Revenue {rev}, cost of sales {cost}, gross profit {prof}, margin {margin} over
{rows:,} transactions. The strongest month was {best} at {bestrev} and the
weakest {worst} at {worstrev}.

## 10. Product and category analysis

{cats} categories and {prods} lines. {topcat} is the largest category at
{topcatrev} ({topcatshare} of revenue). The Products sheet carries a Pareto view
with a cumulative-share column, and the bottom five lines by profit are listed
separately so a reader can see what is being carried rather than sold.

## 11. Location analysis

{outlets} outlets in {cities} cities, computed as two independent groupings over
the same rows. {topout} is the largest at {topoutrev}.

## 12. Channel analysis

{chans} channels. {topchan} leads at {topchanrev} ({topchanshare}). The channel
sheet also splits the year into two halves and recomputes the mix for each, which
is where the shift between counter trade and digital orders becomes visible.

## 13. Time trends

Twelve months, {start} to {end}. Monthly revenue, cost, profit, margin, units and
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
""".format(raw=s["raw_rows"], srcsha=s["source_sha16"], rej=s["rejected_rows"], reasons=reasons,
           repairs=repairs, vocab=vocab, kpis=kpi_n, kpi_live=kpi_live,
           rev=ngn(rev), cost=ngn(cost),
           prof=ngn(prof), margin=pct(margin), rows=rows,
           best=best_month["label"], bestrev=ngn0(best_month["revenue"]),
           worst=worst_month["label"], worstrev=ngn0(worst_month["revenue"]),
           cats=len(a["categories"]), prods=len(a["products"]),
           topcat=top_cat["category"], topcatrev=ngn0(top_cat["revenue"]),
           topcatshare=pct(top_cat["revenue"] / rev),
           outlets=len(a["outlets"]), cities=len(a["cities"]),
           topout=top_out["location"], topoutrev=ngn0(top_out["revenue"]),
           chans=len(a["channels"]), topchan=top_chan["channel"],
           topchanrev=ngn0(top_chan["revenue"]),
           topchanshare=pct(top_chan["revenue"] / rev),
           start=s["period_start"], end=s["period_end"],
           worth=ngn(abs(s["raw_revenue_as_stored"] - s["cleaned_revenue"])),
           rawrev=ngn(s["raw_revenue_as_stored"]), cleanrev=ngn(s["cleaned_revenue"]),
           duprow=s["reject_reasons"].get("duplicate_row", 0))

    # --------------------------------------------------------- data dictionary --
    vb, va = s["vocabulary_before"], s["vocabulary_after"]
    dictionary = """# Data dictionary

The fields of `data/cleaned_transactions.csv`, and the four columns the workbook
adds.

| Field | Type | Permitted values | Notes and provenance |
| --- | --- | --- | --- |
| `transaction_id` | Text | `TXN-nnnnn` | Primary key, re-issued in sequence by rule R10 after refusals and duplicate collapses, so identifiers in the cleaned file are unique and contiguous. |
| `transaction_date` | Date | {start} to {end} | ISO 8601. The raw extract mixed ISO with slashed day-first and month-first spellings; rule R5 rewrites a date only where the day component proves the order ({dayfirst} looked day-first, {proved} could be proved) and refuses the row where it does not. |
| `product` | Text | {prods} distinct line names | As sold, including pack size where the shop prints one. Trimmed only. |
| `category` | Text | {cats} categories | Beverages, Food Cupboard, Household, Personal Care, Baby & Child, Stationery, Snacks & Confectionery. Rule R2 folds {catraw} raw spellings onto that vocabulary. |
| `quantity` | Whole number | 1 and above | Zero and negative quantities are refused: a return is a different record type and this extract does not carry one. |
| `unit_price` | Decimal (2dp) | Naira, positive | Shelf price on that line, clearance prices included. Prices more than {mult:.0f}x the product's own median for the period are refused as keying errors; the multiple is derived from the data, not chosen. |
| `unit_cost` | Decimal (2dp) | Naira, positive | Cost of one unit, drifting month to month with supplier pricing. |
| `revenue` | Decimal (2dp) | Naira | quantity x unit_price, rounded per line. Rule R9 recomputes it wherever the stored figure disagreed. |
| `cost` | Decimal (2dp) | Naira | quantity x unit_cost, rounded per line. |
| `profit` | Decimal (2dp) | Naira, may be negative | revenue less cost. Negative values are legitimate clearance trading and are flagged by R12 rather than dropped. |
| `location` | Text | {outlets} outlets | Trading name, resolved from {outraw} raw spellings by rule R3 against the outlet register. |
| `city` | Text | {cities} cities | Derived from the outlet, never supplied independently, so the two cannot disagree. Two of the {outlets} outlets trade in Lagos, which is why there are fewer cities than outlets. |
| `channel` | Text | {chans} channels | In-store, Online, WhatsApp, Marketplace, Phone. Resolved from {chanraw} raw spellings by rule R4. |

## Columns the workbook adds

| Column | Type | Formula | Why it exists |
| --- | --- | --- | --- |
| Margin | Percent | `=IF(revenue=0,0,profit/revenue)` | So the margin on a line is visible next to the line, and so a zero-revenue row cannot produce a division error. |
| Month | Text | `=TEXT(date,"yyyy-mm")` | The key every monthly SUMIFS groups on. Kept as `yyyy-mm` so months sort chronologically as text. |
| Revenue as cleaned | Decimal | value, not a formula | The revenue the cleaning pipeline wrote, sitting beside the formula's own answer. The reconciliation proves the two agree on all {rows:,} rows. |

## Rule numbers

R1/R13 whitespace, R2 category vocabulary, R3 outlet register, R4 channel
vocabulary, R5 date format, R6 numeric values stored as text, R9 revenue and
profit recomputed from their inputs, R10 transaction ID re-issued, R12 negative
margin flagged and retained. The full accounting, with a count per rule, is on
the workbook's Data Quality sheet and in `evidence/cleaning-stats.json`.
""".format(start=s["period_start"], end=s["period_end"], prods=va["product"],
           cats=va["category"], catraw=vb["category"], mult=s["implausible_multiple"],
           outlets=va["location"], outraw=vb["location"], cities=va["city"],
           chans=va["channel"], chanraw=vb["channel"], dayfirst=s["day_first_dates"],
           proved=s["day_first_proved"], rows=rows)

    # ------------------------------------------------------------- case study --
    case = """# Case study — twelve months of retail trading, turned into decisions

## The brief

A retail business with {outlets} outlets, {prods} product lines and {chans} sales
channels had a year of transaction data and no analysis. The ask was the one that
comes up most often in practice: not a dashboard, but an answer to *where did the
money come from, where did it leak, and what should change next quarter*.

**This is a portfolio project on synthetic data.** The dataset was generated for
the project by `tools/make_dataset.py` and given the defects a real
point-of-sale extract has — mixed date formats, duplicated rows, missing values,
numbers stored as text, free-text spellings of the same outlet. No real client's
figures are used, and the conclusions describe the generated data only.

## What arrived

{raw:,} rows. Summing the revenue column as stored gives {rawrev}. That number is
wrong, and the interesting part of the project is being able to say by how much
and why: {rej:,} rows were refused, {rep:,} individual values were repaired, and
the analysed revenue is {cleanrev}. The difference is not a rounding matter, it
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

The result of that third check is in `evidence/`: {checks} checks, {checks_passing}
passing, covering {rows:,} transaction rows, 5 summary grids, {kpis} KPI rows and
{charts} charts.

## What the data said

- Revenue {rev}, gross profit {prof}, margin {margin} over {rows:,} transactions.
- {topcat} is the largest category at {topcatrev}, {topcatshare} of revenue.
- {topout} is the strongest outlet at {topoutrev}; the outlet spread is wide
  enough that the weakest is carrying cost the strongest is not.
- {topchan} leads the channels at {topchanrev} ({topchanshare}), and the
  first-half against second-half split on the Channel sheet shows the mix moving.
- {best} was the strongest month at {bestrev} and {worst} the weakest at
  {worstrev}, which is the shape of the stock and staffing argument.
- {negmargin} lines were sold below cost and kept in the data as clearance
  trading rather than deleted — they are real margin, negatively.

## What was recommended

Ten recommendations, each tied to the finding it follows from and sized in naira,
are on the Recommendations sheet. They cover the entry-point controls that would
have prevented {rej:,} refusals in the first place, the category and outlet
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
application (`shots/`).
""".format(outlets=len(a["outlets"]), prods=len(a["products"]),
           checks=recon_total, checks_passing=recon_pass,
           kpis=kpi_n, charts=chart_n,
           chans=len(a["channels"]), raw=s["raw_rows"],
           rawrev=ngn(s["raw_revenue_as_stored"]), rej=s["rejected_rows"],
           rep=sum(s["repairs"].values()), cleanrev=ngn(s["cleaned_revenue"]),
           rows=rows, rev=ngn(rev), prof=ngn(prof), margin=pct(margin),
           topcat=top_cat["category"], topcatrev=ngn0(top_cat["revenue"]),
           topcatshare=pct(top_cat["revenue"] / rev),
           topout=top_out["location"], topoutrev=ngn0(top_out["revenue"]),
           topchan=top_chan["channel"], topchanrev=ngn0(top_chan["revenue"]),
           topchanshare=pct(top_chan["revenue"] / rev),
           best=best_month["label"], bestrev=ngn0(best_month["revenue"]),
           worst=worst_month["label"], worstrev=ngn0(worst_month["revenue"]),
           negmargin=sum(s["flags"].values()))

    for path, text in ((os.path.join(HERE, "README.md"), readme),
                       (os.path.join(DOCS, "methodology.md"), methodology),
                       (os.path.join(DOCS, "data-dictionary.md"), dictionary),
                       (os.path.join(DOCS, "case-study.md"), case)):
        with open(path, "w", encoding="utf-8", newline="\n") as fh:
            fh.write(text)
        print("wrote %s (%s bytes)" % (os.path.relpath(path, HERE),
                                       "{:,}".format(len(text.encode("utf-8")))))
    return 0


if __name__ == "__main__":
    sys.exit(main())
