# Cleaning verification

`tools/verify_cleaning.py` compared `data/cleaned_transactions.csv` (50,140 rows) against `evidence/oracle_clean.csv` (50,342 rows) and `evidence/defect-ledger.json` (25 defect classes, 1,497 instances).

The cleaner never reads the oracle, so agreement between the two is evidence
about the cleaner rather than a restatement of its own assumptions.

**30 of 30 checks PASS, 0 FAIL.**

| # | check | verdict | measured |
| --- | --- | --- | --- |
| 1 | A1 raw row count matches the ledger | PASS | 50,382 rows read, ledger says 50,382 |
| 2 | A2 oracle row count matches the ledger | PASS | 50,342 rows read, ledger says 50,342 |
| 3 | A3 the ledger names a distinct row per injected defect instance | PASS | 1,497 distinct transaction IDs across 1,497 instances in 25 defect classes |
| 4 | A4 clearance lines are marked as trading rather than defects, and held out of the defect pool | PASS | 18 lines, 0 of which also carry an injected defect |
| 5 | A5 the raw extract really does carry the defects the ledger claims | PASS | 30 category spellings, 20 outlet spellings, 21 channel spellings, 242 non-ISO dates |
| 6 | B1 cleaned row count equals oracle minus the fatally defective rows | PASS | 50,140 cleaned vs 50,342 oracle - 202 fatal = 50,140 |
| 7 | B2 no row was dropped that should have survived | PASS | 0 unexpected absences |
| 8 | B3 no row survived that should have been dropped | PASS | 0 unexpected presences |
| 9 | B4 transaction IDs are unique in the cleaned file | PASS | 50,140 rows, 50,140 distinct IDs |
| 10 | C1 every cleaned field equals the ground-truth value byte for byte | PASS | 0 mismatches across 13 columns |
| 11 | D1 revenue equals quantity x unit price on every row | PASS | 0 of 50,140 rows disagree |
| 12 | D2 cost equals quantity x unit cost on every row | PASS | 0 of 50,140 rows disagree |
| 13 | D3 profit equals revenue less cost on every row | PASS | 0 of 50,140 rows disagree |
| 14 | D4 the rows whose money was stale were repaired, not dropped | PASS | 165 rows carried a revenue or profit that disagreed with its inputs |
| 15 | E1 every category is in the controlled vocabulary | PASS | 7 distinct: all canonical |
| 16 | E2 every outlet is in the register | PASS | 5 distinct: all canonical |
| 17 | E3 every channel is in the controlled vocabulary | PASS | 5 distinct: all canonical |
| 18 | E4 city agrees with the outlet register on every row | PASS | 0 rows disagree, 4 distinct cities |
| 19 | E5 every date is ISO-8601 and inside the period | PASS | 0 unparseable, 0 outside 2025-12-01..2026-11-30 |
| 20 | E6 every transaction ID has the canonical shape | PASS | 0 malformed |
| 21 | E7 quantity is a positive whole number and both prices are positive | PASS | 0 rows violate it |
| 22 | F1 every loss-making clearance line was retained | PASS | 18 of 18 present |
| 23 | F2 those lines really are below cost, so the retention is observable | PASS | 18 of 18 have negative profit |
| 24 | F3 every rejected row carries a reason | PASS | 242 rejected rows across 14 reasons |
| 25 | F4 raw rows reconcile with cleaned plus rejected | PASS | 50,382 = 50,140 + 242 -> OK |
| 26 | F5 a rejected row never also appears in the cleaned file | PASS | 0 overlaps (the 40 duplicate collapses are excluded: their twin survives) |
| 27 | F6 the number of rows refused for a fatal defect equals the ledger's prediction | PASS | 202 refused vs 202 predicted |
| 28 | G1 total revenue equals the ground truth summed over the same rows | PASS | cleaned NGN 340,633,736.13 vs oracle NGN 340,633,736.13 |
| 29 | G2 total profit equals the ground truth summed over the same rows | PASS | cleaned NGN 52,635,654.30 vs oracle NGN 52,635,654.30 |
| 30 | G3 revenue less cost equals profit in total | PASS | NGN 340,633,736.13 - NGN 287,998,081.83 = NGN 52,635,654.30 vs NGN 52,635,654.30 |

## Figures the workbook is graded against

```
cleaned rows              50,140
total revenue     NGN 340,633,736.13
total cost        NGN 287,998,081.83
total profit      NGN  52,635,654.30
margin                        15.45%
average basket    NGN       6,793.65
```

These are the independent oracles. `tools/reconcile_workbook.py` recalculates
the workbook in LibreOffice and requires its own figures to equal them.
