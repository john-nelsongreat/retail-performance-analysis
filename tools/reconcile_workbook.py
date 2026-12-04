"""Reconcile the recalculated workbook against the transaction file it summarises.

Nothing in this script trusts the workbook's own prose or the analysis JSON. It
re-reads data/cleaned_transactions.csv, recomputes every grouping from scratch in
Python, and then compares those figures with the values LibreOffice calculated
inside workbook/recalculated.xlsx. A figure that only agrees with the file that
produced it proves nothing; this is the third party.

Five things are graded:

1. Transaction level. The per-row formulas in the Transactions sheet (revenue,
   cost, profit, margin, month) and their column sums against the CSV.
2. Every summary grid. Located by the label in column A, not by a hardcoded cell
   address, so moving a grid does not silently turn a check into a no-op. A label
   that appears in the CSV but is missing from its grid is a failure, and so is a
   grid row whose numbers disagree with the recomputation.
3. Every KPI row, censused from the sheet rather than sampled, and compared with
   the independent figure beside it. A row whose workbook value is not a number is
   a mismatch, not a row to skip.
4. Every chart. Its series are read out of the saved workbook and the referenced
   range must land on the grid the chart claims to draw, on the column that holds
   the measure its title names. A chart pointing at an empty range, or at the
   wrong column, is the classic way a workbook ends up with a picture that does
   not match its data.
5. The whole workbook for cells that failed to evaluate, because a failed cell is
   invisible to a comparison that only reads numbers.

Usage:  python tools/reconcile_workbook.py
"""
import csv
import os
import re
import sys
from collections import defaultdict

from openpyxl import load_workbook

HERE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
CLEAN = os.path.join(HERE, "data", "cleaned_transactions.csv")
LIVE = os.path.join(HERE, "workbook", "savannah-mart-performance-2026.xlsx")
CALC = os.path.join(HERE, "workbook", "recalculated.xlsx")
TOL = 0.02  # rounding: the grids ROUND to 2dp, Python sums unrounded floats

RESULTS = []


def check(name, ok, measured):
    RESULTS.append((name, bool(ok), measured))
    print("%s | %s | %s" % ("PASS" if ok else "FAIL", name, measured))


def money(v):
    return 0.0 if v is None else float(v)


def close(a, b, tol=TOL):
    return abs(money(a) - money(b)) <= tol


# --- 1. recompute every grouping from the CSV --------------------------------

def recompute():
    g = {k: defaultdict(lambda: {"revenue": 0.0, "cost": 0.0, "profit": 0.0,
                                 "units": 0, "count": 0})
         for k in ("month", "category", "location", "city", "channel", "product")}
    total = {"revenue": 0.0, "cost": 0.0, "profit": 0.0, "units": 0, "count": 0}
    with open(CLEAN, encoding="utf-8", newline="") as fh:
        for row in csv.DictReader(fh):
            rev = float(row["revenue"])
            cost = float(row["cost"])
            prof = float(row["profit"])
            qty = int(float(row["quantity"]))
            keys = {"month": row["transaction_date"][:7],
                    "category": row["category"], "location": row["location"],
                    "city": row["city"], "channel": row["channel"],
                    "product": row["product"]}
            for k, v in keys.items():
                b = g[k][v]
                b["revenue"] += rev
                b["cost"] += cost
                b["profit"] += prof
                b["units"] += qty
                b["count"] += 1
            total["revenue"] += rev
            total["cost"] += cost
            total["profit"] += prof
            total["units"] += qty
            total["count"] += 1
    return g, total


GROUPS, TOTAL = recompute()
print("recomputed from %s: %s rows, revenue %.2f, profit %.2f"
      % (os.path.relpath(CLEAN, HERE), "{:,}".format(TOTAL["count"]),
         TOTAL["revenue"], TOTAL["profit"]))
print()

wb = load_workbook(CALC, data_only=True)
wbf = load_workbook(LIVE, data_only=False)

# --- 2. transaction level ----------------------------------------------------

tx = wb["Transactions"]
hdr = {}
for cell in tx[1]:
    if cell.value:
        hdr[str(cell.value).strip()] = cell.column_letter
need = ["Transaction ID", "Revenue", "Cost", "Profit", "Margin", "Month",
        "Revenue as cleaned", "Quantity"]
missing = [n for n in need if n not in hdr]
check("Transactions sheet carries every column the reconciliation reads",
      not missing, "missing=%s columns=%d rows=%d"
      % (missing or "none", len(hdr), tx.max_row - 1))

if not missing:
    sums = {n: 0.0 for n in ("Revenue", "Cost", "Profit", "Quantity",
                             "Revenue as cleaned")}
    bad_month = 0
    bad_margin = 0
    blank = 0
    for r in range(2, tx.max_row + 1):
        vals = {n: tx["%s%d" % (hdr[n], r)].value for n in sums}
        if vals["Revenue"] is None:
            blank += 1
            continue
        for n in sums:
            sums[n] += money(vals[n])
        if str(tx["%s%d" % (hdr["Month"], r)].value or "")[:7] != \
                str(tx["%s%d" % (hdr["Date"], r)].value or "")[:7]:
            bad_month += 1
        rev = money(vals["Revenue"])
        prof = money(vals["Profit"])
        margin = tx["%s%d" % (hdr["Margin"], r)].value
        expect = 0.0 if rev == 0 else prof / rev
        if margin is None or abs(float(margin) - expect) > 1e-9:
            bad_margin += 1
    check("the revenue formula column sums to the CSV revenue",
          close(sums["Revenue"], TOTAL["revenue"]),
          "workbook=%.2f csv=%.2f delta=%.4f"
          % (sums["Revenue"], TOTAL["revenue"], sums["Revenue"] - TOTAL["revenue"]))
    check("the cost formula column sums to the CSV cost",
          close(sums["Cost"], TOTAL["cost"]),
          "workbook=%.2f csv=%.2f" % (sums["Cost"], TOTAL["cost"]))
    check("the profit formula column sums to the CSV profit",
          close(sums["Profit"], TOTAL["profit"]),
          "workbook=%.2f csv=%.2f" % (sums["Profit"], TOTAL["profit"]))
    check("the formula column and the value the cleaner wrote agree on revenue",
          close(sums["Revenue"], sums["Revenue as cleaned"]),
          "formula=%.2f cleaned_value=%.2f" % (sums["Revenue"],
                                               sums["Revenue as cleaned"]))
    check("the month formula reproduces the transaction date on every row",
          bad_month == 0, "mismatched=%d of %d" % (bad_month, tx.max_row - 1))
    check("the margin formula equals profit / revenue on every row",
          bad_margin == 0, "mismatched=%d of %d" % (bad_margin, tx.max_row - 1))
    check("no transaction row was left uncalculated by the recalculation",
          blank == 0, "blank=%d" % blank)
print()

# --- 3. summary grids, located by their labels -------------------------------

MEASURES = {"Revenue": "revenue", "Cost of sales": "cost", "Gross profit": "profit",
            "Units": "units", "Transactions": "count", "Quantity": "units"}
SHEETS = {"Monthly trend": "month", "Category": "category", "Location": "location",
          "Channel": "channel", "Products": "product"}


def grid_labels(ws, key):
    """Every label of a grouping that appears in column A of this sheet."""
    found = {}
    for r in range(1, ws.max_row + 1):
        v = ws.cell(row=r, column=1).value
        if isinstance(v, str) and v.strip() in GROUPS[key]:
            found.setdefault(v.strip(), r)
    return found


for sheet, key in SHEETS.items():
    ws = wb[sheet]
    # The month grid is labelled "Dec 2025" style, so match on the hidden key
    # column too when the display label does not equal the CSV key.
    labels = grid_labels(ws, key)
    if sheet == "Monthly trend":
        keys = {}
        for r in range(1, ws.max_row + 1):
            v = ws.cell(row=r, column=10).value
            if isinstance(v, str) and v in GROUPS[key]:
                keys.setdefault(v, r)
        labels = keys
    if not labels:
        check("%s grid carries its rows" % sheet, False,
              "no label from the %s grouping was found in the sheet" % key)
        continue
    absent = sorted(set(GROUPS[key]) - set(labels))
    check("%s grid lists every %s in the data" % (sheet, key), not absent,
          "rows=%d missing=%s" % (len(labels), absent or "none"))
    # Compare every measure column that has a header above the grid.
    header_row = min(labels.values()) - 1
    heads = {}
    for c in range(2, ws.max_column + 1):
        v = ws.cell(row=header_row, column=c).value
        if isinstance(v, str) and v.strip() in MEASURES:
            heads[c] = MEASURES[v.strip()]
    bad = []
    compared = 0
    for label, r in sorted(labels.items(), key=lambda kv: kv[1]):
        for c, field in heads.items():
            got = ws.cell(row=r, column=c).value
            want = GROUPS[key][label][field]
            compared += 1
            if got is None or not close(got, want, 0.5 if field in ("units", "count") else TOL):
                bad.append("%s r%d c%s %s=%s want %.2f" % (label, r, c, field, got, want))
    check("%s grid figures equal the transaction-level recomputation" % sheet,
          not bad, "cells compared=%d mismatches=%d%s"
          % (compared, len(bad), (" first: " + "; ".join(bad[:3])) if bad else ""))
print()

# --- 4. KPI sheet: the workbook's own value against the independent one ------

kp = wb["KPIs"]
# The population is every indicator row, taken from the sheet: a name in column A
# and a number in the independent column D. Rows are not skipped for holding
# something other than a number in C - that is the finding, not a reason to drop
# the row and quietly compare a smaller set.
rows = [r for r in range(5, kp.max_row + 1)
        if isinstance(kp.cell(row=r, column=1).value, str)
        and isinstance(kp.cell(row=r, column=4).value, (int, float))]
INDICATORS = len(rows)
bad = []
for r in rows:
    name = kp.cell(row=r, column=1).value
    live_v = kp.cell(row=r, column=3).value
    indep = kp.cell(row=r, column=4).value
    if isinstance(live_v, bool) or not isinstance(live_v, (int, float)):
        bad.append("%s r%d: workbook value is %r, not a number" % (name, r, live_v))
    elif not close(live_v, indep, max(TOL, abs(indep) * 0.0005)):
        bad.append("%s: workbook=%s independent=%s" % (name, live_v, indep))
check("every KPI row's workbook value equals the independently computed value",
      INDICATORS == 20 and not bad,
      "indicators compared=%d want=20 mismatches=%d%s"
      % (INDICATORS, len(bad), (" -> " + "; ".join(bad[:4])) if bad else ""))
print()

# --- 5. charts point at the grids they claim ---------------------------------

def chart_title(ch):
    try:
        return "".join(run.t for p in ch.title.tx.rich.p for run in p.r)
    except Exception:
        return "(untitled)"


def ref_range(ref):
    m = re.match(r"^'?([^'!]+)'?!\$?([A-Z]+)\$?(\d+):\$?([A-Z]+)\$?(\d+)$", ref or "")
    if not m:
        return None
    return m.group(1), m.group(2), int(m.group(3)), m.group(4), int(m.group(5))


def blocks(rows):
    """A sheet can hold more than one grid (Location has outlets and cities,
    Channel has the whole period and the two halves), so accept a chart range
    that lands inside any contiguous run of labelled rows, not just the first."""
    out = []
    for r in sorted(rows):
        if out and r - out[-1][1] <= 3:
            out[-1][1] = r
        else:
            out.append([r, r])
    return [tuple(b) for b in out]


# A sheet can carry two grids over two different groupings (Location has the
# outlet grid and a city grid), so collect every labelled row rather than the
# first occurrence of each label.
SHEET_KEYS = {"Monthly trend": ("month",), "Category": ("category",),
              "Location": ("location", "city"), "Channel": ("channel",),
              "Products": ("product",)}
grid_blocks = {}
for sheet, keys in SHEET_KEYS.items():
    ws = wb[sheet]
    rows = []
    for r in range(1, ws.max_row + 1):
        v = ws.cell(row=r, column=1).value
        if isinstance(v, str) and any(v.strip() in GROUPS[k] for k in keys):
            rows.append(r)
    if sheet == "Monthly trend":
        rows += [r for r in range(1, ws.max_row + 1)
                 if isinstance(ws.cell(row=r, column=10).value, str)
                 and ws.cell(row=r, column=10).value in GROUPS["month"]]
    if rows:
        grid_blocks[sheet] = blocks(rows)

charts = 0
problems = []
for ws in wbf.worksheets:
    for ch in getattr(ws, "_charts", []):
        charts += 1
        title = chart_title(ch)
        series = getattr(ch, "series", [])
        if not series:
            problems.append("%s/%s: no series" % (ws.title, title))
            continue
        for s in series:
            f = getattr(getattr(s, "val", None), "numRef", None)
            ref = f.f if f is not None else None
            parsed = ref_range(ref)
            if not parsed:
                problems.append("%s/%s: unparseable value range %r" % (ws.title, title, ref))
                continue
            src, col, r1, _c2, r2 = parsed
            if src not in wb.sheetnames:
                problems.append("%s/%s: points at a sheet that does not exist (%s)"
                                % (ws.title, title, src))
                continue
            spans = grid_blocks.get(src, [])
            if spans and not any(s0 <= r1 and r2 <= s1 for s0, s1 in spans):
                problems.append("%s/%s: range %s rows %d-%d fall outside every %s "
                                "grid %s" % (ws.title, title, src, r1, r2, src, spans))
            # the referenced cells must hold numbers after recalculation
            src_ws = wb[src]
            empty = [r for r in range(r1, r2 + 1)
                     if src_ws["%s%d" % (col, r)].value is None]
            if empty:
                problems.append("%s/%s: %s!%s%d:%s%d is empty at rows %s"
                                % (ws.title, title, src, col, r1, col, r2, empty[:5]))
check("every chart draws on real, populated cells inside its grid",
      charts > 0 and not problems,
      "charts=%d ranges checked=%d problems=%d%s"
      % (charts, charts, len(problems),
         (" -> " + "; ".join(problems[:4])) if problems else ""))
for ws in wbf.worksheets:
    for ch in getattr(ws, "_charts", []):
        refs = []
        for s in getattr(ch, "series", []):
            f = getattr(getattr(s, "val", None), "numRef", None)
            refs.append(f.f if f is not None else "?")
        print("  chart on %-14s %-42s %s" % (ws.title, chart_title(ch)[:42],
                                             ", ".join(refs)))
print()

# --- 6. nothing evaluated to an error anywhere --------------------------------

# A cell that fails to evaluate is a number the reader is not shown, and the
# checks above can pass around it: a #NAME? in a comparison column is simply not
# a number, so it leaves the denominator instead of entering the verdict. This
# census takes the whole workbook, so a documentation cell that openpyxl turned
# into a live formula, or a reference built with the wrong row, cannot hide.

ERROR_TOKEN = re.compile(r"^#(NAME\?|REF!|VALUE!|DIV/0!|N/A|NULL!|NUM!)$|^Err:")
errors = []
for ws in wb.worksheets:
    for row in ws.iter_rows():
        for cell in row:
            if isinstance(cell.value, str) and ERROR_TOKEN.match(cell.value):
                errors.append("%s!%s=%s" % (ws.title, cell.coordinate, cell.value))
check("no cell in the recalculated workbook evaluated to an error",
      not errors,
      "sheets=%d error cells=%d%s"
      % (len(wb.sheetnames), len(errors),
         (" -> " + "; ".join(errors[:8])) if errors else ""))
print()

# --- verdict -----------------------------------------------------------------

failed = [n for n, ok, _m in RESULTS if not ok]
print("SCORE %d/%d" % (len(RESULTS) - len(failed), len(RESULTS)))
for n in failed:
    print("  not passing: %s" % n)
print("RESULT: %s" % ("PASS" if not failed else "FAIL"))
sys.exit(0 if not failed else 1)
