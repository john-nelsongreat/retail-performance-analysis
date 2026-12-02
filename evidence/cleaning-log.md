# Cleaning log

Source: `data/raw_transactions.csv` (50,382 data rows, 13 columns).
Output: `data/cleaned_transactions.csv` (50,140 rows).
Rejected: `evidence/rejected_rows.csv` (242 rows, each carrying the reason it was refused).

Every number below was counted during this run. Nothing is carried over
from an earlier run or written by hand.

## Reconciliation

```
rows in the raw extract          50,382
rows rejected by a rule            -242
rows in the cleaned dataset      50,140
check  50,382 - 242 = 50,140  -> OK
```

## Why each row was refused

| reason | rows | rule |
| --- | ---: | --- |
| `missing_location` | 55 | R11 |
| `missing_channel` | 40 | R11 |
| `duplicate_row` | 40 | R10 |
| `negative_quantity` | 25 | R7 |
| `missing_quantity` | 18 | R11 |
| `missing_unit_price` | 12 | R11 |
| `zero_unit_price` | 10 | R8 |
| `missing_unit_cost` | 10 | R11 |
| `missing_product` | 8 | R11 |
| `zero_quantity` | 8 | R7 |
| `unparseable_date` | 6 | R5 |
| `date_out_of_period` | 4 | R5 |
| `implausible_unit_price` | 3 | R8 |
| `missing_transaction_date` | 3 | R11 |
| **total** | **242** | |

## What was repaired rather than removed

| repair | rows |
| --- | ---: |
| R5 date text re-written as ISO-8601 | 240 |
| R2 category mapped to the controlled vocabulary | 175 |
| R4 channel mapped to the controlled vocabulary | 170 |
| R6 numeric written as text parsed back to a number | 146 |
| R3 outlet mapped to the register | 140 |
| R10 transaction ID re-emitted as TXN-##### | 110 |
| R9 revenue recomputed: the stored figure disagreed with quantity x unit price | 95 |
| R1/R13 whitespace trimmed or collapsed | 85 |
| R9 profit recomputed: the stored figure disagreed with revenue less cost | 70 |

## Retained on purpose

- R12 negative-margin line retained as clearance trading: **18** rows. Selling below cost is a trading decision,
  not a data defect, so these rows stay in the analysis and are visible
  in the margin figures rather than being filtered out.

## Vocabulary before and after

| field | distinct values in the raw extract | distinct values after cleaning |
| --- | ---: | ---: |
| `category` | 30 | 7 |
| `location` | 20 | 5 |
| `city` | 4 | 4 |
| `channel` | 21 | 5 |
| `product` | 44 | 44 |

## Date handling

- 66 rows carried a date as `DD/MM/YYYY` text; in 40 of them the
  first component is above 12, which is only possible if the source system
  writes day first. Day-first parsing is therefore an observation about this
  extract, not an assumption imposed on it.
- Accepted period: 2025-12-01 to 2026-11-30. Anything outside it is
  rejected as out of scope and counted above.

## Effect on the money

```
revenue as stored in the raw extract   NGN     391,849,576.33
revenue recomputed from cleaned rows   NGN     340,633,736.13
cost  recomputed from cleaned rows     NGN     287,998,081.83
profit recomputed from cleaned rows    NGN      52,635,654.30
margin on cleaned rows                              15.45%
```

The stored and recomputed revenue columns are not comparable as they stand: the
raw figure includes duplicate rows, rows the rules rejected, and the stale
figures R9 replaced. The cleaned column is the one the workbook is built on, and
`tools/verify_cleaning.py` checks it against the ground truth the generator kept.

## Judgement calls, stated

- A unit price more than 20x the product's own median price in
  this extract is treated as a keying error and rejected. The median is computed
  from the data in a first pass, so the threshold moves with the data.
- Negative quantities are rejected rather than netted off. The analysis scope is
  completed sales; a returns ledger would be a separate question.
- One rejection reason is recorded per row: the first rule it fails. A row that
  fails several rules is counted once, which is why the reason table sums to the
  number of rejected rows exactly.
- City is never trusted from the extract. It is re-derived from the outlet
  register, so a mis-keyed city cannot move a sale between states.
- A category that is a truncation of one controlled term, or a plural family of
  it, is mapped to that term (R2 fallback). The match has to be unique and at
  least six characters long; anything else is refused as `unmapped_category`
  rather than guessed at.
