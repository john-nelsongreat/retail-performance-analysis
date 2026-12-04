# Workbook reconciliation, 2026-12-04 09:15 UTC
# graded file: workbook/recalculated.xlsx  sha256 f48cdfd496b88671
# source of truth: data/cleaned_transactions.csv  sha256 cc89005f971e5ab5
# recomputed independently in Python from the CSV, then compared cell-by-cell

recomputed from data\cleaned_transactions.csv: 50,140 rows, revenue 340633736.13, profit 52635654.30

PASS | Transactions sheet carries every column the reconciliation reads | missing=none columns=16 rows=50140
PASS | the revenue formula column sums to the CSV revenue | workbook=340633736.13 csv=340633736.13 delta=0.0000
PASS | the cost formula column sums to the CSV cost | workbook=287998081.83 csv=287998081.83
PASS | the profit formula column sums to the CSV profit | workbook=52635654.30 csv=52635654.30
PASS | the formula column and the value the cleaner wrote agree on revenue | formula=340633736.13 cleaned_value=340633736.13
PASS | the month formula reproduces the transaction date on every row | mismatched=0 of 50140
PASS | the margin formula equals profit / revenue on every row | mismatched=0 of 50140
PASS | no transaction row was left uncalculated by the recalculation | blank=0

PASS | Monthly trend grid lists every month in the data | rows=12 missing=none
PASS | Monthly trend grid figures equal the transaction-level recomputation | cells compared=60 mismatches=0
PASS | Category grid lists every category in the data | rows=7 missing=none
PASS | Category grid figures equal the transaction-level recomputation | cells compared=35 mismatches=0
PASS | Location grid lists every location in the data | rows=5 missing=none
PASS | Location grid figures equal the transaction-level recomputation | cells compared=20 mismatches=0
PASS | Channel grid lists every channel in the data | rows=5 missing=none
PASS | Channel grid figures equal the transaction-level recomputation | cells compared=20 mismatches=0
PASS | Products grid lists every product in the data | rows=44 missing=none
PASS | Products grid figures equal the transaction-level recomputation | cells compared=176 mismatches=0

PASS | every KPI row's workbook value equals the independently computed value | indicators compared=20 want=20 mismatches=0

PASS | every chart draws on real, populated cells inside its grid | charts=13 ranges checked=13 problems=0
  chart on Dashboard      Revenue by month                           'Monthly trend'!$B$5:$B$16
  chart on Dashboard      Revenue by category                        'Category'!$B$5:$B$11
  chart on Dashboard      Share of revenue by channel                'Channel'!$B$5:$B$9
  chart on Dashboard      Revenue by outlet                          'Location'!$B$6:$B$10
  chart on Monthly trend  Revenue and gross profit by month          'Monthly trend'!$B$5:$B$16, 'Monthly trend'!$D$5:$D$16
  chart on Monthly trend  Transactions and units by month            'Monthly trend'!$F$5:$F$16, 'Monthly trend'!$G$5:$G$16
  chart on Category       Revenue by category                        'Category'!$B$5:$B$11
  chart on Category       Gross margin by category                   'Category'!$E$5:$E$11
  chart on Location       Revenue by outlet                          'Location'!$B$6:$B$10
  chart on Location       Gross margin by city                       'Location'!$D$16:$D$19
  chart on Channel        Share of revenue by channel                'Channel'!$B$5:$B$9
  chart on Channel        Revenue by channel: first half against sec 'Channel'!$B$14:$B$18, 'Channel'!$D$14:$D$18
  chart on Products       Top 15 products by revenue, with cumulativ 'Products'!$C$5:$C$19

PASS | no cell in the recalculated workbook evaluated to an error | sheets=14 error cells=0

SCORE 21/21
RESULT: PASS
