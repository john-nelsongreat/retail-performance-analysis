#!/usr/bin/env python3
"""Build the Savannah Mart performance workbook.

Excel is the deliverable for this project, so the workbook is written to be read
on its own terms: every summary figure is a live SUMIFS/COUNTIFS over the
transaction sheet rather than a pasted number, every money column on the
transaction sheet is a formula rather than a value, and every chart points at
the range it is labelled with. `tools/reconcile_workbook.py` recalculates the
file in LibreOffice and compares the result against `evidence/analysis.json`,
which is computed independently in Python, so a formula that drifts from the
analysis cannot reach the reader.

Two things this file does not do, stated here so the workbook never claims them:

* It does not create native PivotTable objects. openpyxl cannot author one, so
  the category-by-month and channel-by-half grids are SUMIFS matrices that
  recalculate with the data. The Read Me sheet says so in as many words.
* It does not create a Power BI report. Power BI Desktop is not installed on
  this machine, and the brief forbids claiming a deliverable that was not
  produced and verified.

Run: python tools/build_workbook.py
Needs: evidence/analysis.json (tools/analyse.py), evidence/cleaning-stats.json
       (tools/clean_transactions.py), data/cleaned_transactions.csv
"""

from __future__ import annotations

import csv
import datetime as dt
import io
import json
import os
import sys

from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, PieChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.pagebreak import Break
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
CLEAN = os.path.join(HERE, "data", "cleaned_transactions.csv")
ANALYSIS = os.path.join(HERE, "evidence", "analysis.json")
STATS = os.path.join(HERE, "evidence", "cleaning-stats.json")
OUTDIR = os.path.join(HERE, "workbook")
OUT = os.path.join(OUTDIR, "savannah-mart-performance-2026.xlsx")

# -----------------------------------------------------------------------------
# Identity. One palette, used everywhere, so the workbook reads as a single
# document rather than fifteen sheets that happened to land in one file.
# -----------------------------------------------------------------------------
INK = "0B3D2E"        # deep green: headings, table headers
GOLD = "C8952A"       # accent: the figure the reader is meant to take away
PALE = "EEF3F0"       # banded rows and tile backgrounds
RULE = "C9D6CF"       # hairlines
MUTED = "5C6B64"      # secondary text
ALERT = "9C2A2A"      # the only red in the book, reserved for a real problem

FONT = "Calibri"
MONEY = '#,##0.00'
MONEY0 = '#,##0'
INT = '#,##0'
PCT = '0.0%'
DATE = 'yyyy-mm-dd'

TITLE = Font(name=FONT, size=18, bold=True, color=INK)
SUBTITLE = Font(name=FONT, size=11, color=MUTED)
H1 = Font(name=FONT, size=13, bold=True, color=INK)
HEAD = Font(name=FONT, size=10, bold=True, color="FFFFFF")
BODY = Font(name=FONT, size=10, color="1A1A1A")
BODY_B = Font(name=FONT, size=10, bold=True, color="1A1A1A")
NOTE = Font(name=FONT, size=9, italic=True, color=MUTED)
TILE_VALUE = Font(name=FONT, size=20, bold=True, color=INK)
TILE_LABEL = Font(name=FONT, size=9, bold=True, color=MUTED)

FILL_HEAD = PatternFill("solid", fgColor=INK)
FILL_PALE = PatternFill("solid", fgColor=PALE)
FILL_GOLD = PatternFill("solid", fgColor=GOLD)

THIN = Side(style="thin", color=RULE)
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
UNDER = Border(bottom=THIN)

LEFT = Alignment(horizontal="left", vertical="center")
LEFT_TOP = Alignment(horizontal="left", vertical="top", wrap_text=True)
RIGHT = Alignment(horizontal="right", vertical="center")
CENTER = Alignment(horizontal="center", vertical="center")

DATA_SHEET = "Transactions"
# Columns of the transaction sheet, in order. `formula` entries are written as
# formulas so the arithmetic is visible and recalculable; the rest carry values
# read from the cleaned CSV.
COLUMNS = [
    ("transaction_id", "Transaction ID", 14, None, None),
    ("transaction_date", "Date", 12, DATE, None),
    ("product", "Product", 30, None, None),
    ("category", "Category", 18, None, None),
    ("quantity", "Quantity", 10, INT, None),
    ("unit_price", "Unit price", 12, MONEY, None),
    ("unit_cost", "Unit cost", 12, MONEY, None),
    ("revenue", "Revenue", 14, MONEY, "=ROUND({q}*{p},2)"),
    ("cost", "Cost", 14, MONEY, "=ROUND({q}*{c},2)"),
    ("profit", "Profit", 14, MONEY, "={r}-{co}"),
    ("margin", "Margin", 10, PCT, "=IF({r}=0,0,{p_}/{r})"),
    ("month", "Month", 10, None, '=TEXT({d},"yyyy-mm")'),
    ("location", "Outlet", 30, None, None),
    ("city", "City", 14, None, None),
    ("channel", "Channel", 14, None, None),
    ("source_revenue", "Revenue as cleaned", 16, MONEY, None),
]
COL = {name: get_column_letter(i + 1) for i, (name, *_rest) in enumerate(COLUMNS)}
NCOL = len(COLUMNS)


def load() -> tuple[list[dict], dict, dict]:
    with io.open(CLEAN, encoding="utf-8", newline="") as fh:
        rows = list(csv.DictReader(fh))
    with io.open(ANALYSIS, encoding="utf-8") as fh:
        analysis = json.load(fh)
    with io.open(STATS, encoding="utf-8") as fh:
        stats = json.load(fh)
    return rows, analysis, stats


def ngn(value: float) -> str:
    return "\u20a6{:,.2f}".format(value)


def ngn0(value: float) -> str:
    return "\u20a6{:,.0f}".format(value)


# -----------------------------------------------------------------------------
# Sheet furniture. Every presentation sheet is built from these four helpers so
# the spacing, the heading treatment and the column rhythm do not drift between
# sheets.
# -----------------------------------------------------------------------------
def new_sheet(wb: Workbook, name: str, tab: str = INK, gridlines: bool = False):
    ws = wb.create_sheet(name)
    ws.sheet_view.showGridLines = gridlines
    ws.sheet_properties.tabColor = tab
    return ws


def page_title(ws, title: str, subtitle: str, width: int = 8) -> None:
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=width)
    ws.cell(row=1, column=1, value=title).font = TITLE
    ws.cell(row=1, column=1).alignment = LEFT
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=width)
    ws.cell(row=2, column=1, value=subtitle).font = SUBTITLE
    ws.cell(row=2, column=1).alignment = LEFT_TOP
    ws.row_dimensions[1].height = 26
    ws.row_dimensions[2].height = 30


def table_header(ws, row: int, headers: list[str], start: int = 1) -> None:
    for i, head in enumerate(headers):
        cell = ws.cell(row=row, column=start + i, value=head)
        cell.font = HEAD
        cell.fill = FILL_HEAD
        cell.alignment = LEFT if i == 0 else RIGHT
        cell.border = BOX
    ws.row_dimensions[row].height = 20


def widths(ws, spec: dict[str, int]) -> None:
    for letter, width in spec.items():
        ws.column_dimensions[letter].width = width


def note(ws, row: int, text: str, width: int = 8) -> int:
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=width)
    cell = ws.cell(row=row, column=1, value=text)
    cell.font = NOTE
    cell.alignment = LEFT_TOP
    ws.row_dimensions[row].height = 14 * (1 + len(text) // 150)
    return row + 1


def body_row(ws, row: int, values: list, formats: list[str | None],
             band: bool = False, bold_first: bool = False) -> None:
    for i, value in enumerate(values):
        cell = ws.cell(row=row, column=1 + i, value=value)
        cell.font = BODY_B if (bold_first and i == 0) else BODY
        cell.alignment = LEFT if isinstance(value, str) and not str(value).startswith("=") else RIGHT
        cell.border = BOX
        if formats[i]:
            cell.number_format = formats[i]
        if band:
            cell.fill = FILL_PALE


def prose(ws, row: int, text: str, width: int = 8, font=None, height_per: int = 130) -> int:
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=width)
    cell = ws.cell(row=row, column=1, value=text)
    cell.font = font or BODY
    cell.alignment = LEFT_TOP
    ws.row_dimensions[row].height = max(15, 13 * (1 + len(text) // height_per))
    return row + 1


# -----------------------------------------------------------------------------
# The transaction sheet. Written first because every other sheet points at it,
# and written without per-cell decoration beyond the number format: 50,140 rows
# is the point of the sheet, and styling each one buys nothing a reader sees.
# -----------------------------------------------------------------------------
def build_transactions(wb: Workbook, rows: list[dict]) -> int:
    ws = new_sheet(wb, DATA_SHEET, tab=MUTED, gridlines=True)
    table_header(ws, 1, [head for _n, head, _w, _f, _fm in COLUMNS])
    for i, (_name, _head, width, _value_fmt, _formula) in enumerate(COLUMNS):
        ws.column_dimensions[get_column_letter(i + 1)].width = width
    ws.freeze_panes = "C2"
    ws.auto_filter.ref = "A1:%s1" % get_column_letter(NCOL)

    q, p, c = COL["quantity"], COL["unit_price"], COL["unit_cost"]
    r, co = COL["revenue"], COL["cost"]
    d = COL["transaction_date"]
    for offset, row in enumerate(rows):
        excel_row = offset + 2
        ctx = {"q": "%s%d" % (q, excel_row), "p": "%s%d" % (p, excel_row),
               "c": "%s%d" % (c, excel_row), "r": "%s%d" % (r, excel_row),
               "co": "%s%d" % (co, excel_row), "d": "%s%d" % (d, excel_row),
               "p_": "%s%d" % (COL["profit"], excel_row)}
        for name, _head, _width, value_fmt, formula in COLUMNS:
            letter = COL[name]
            if formula:
                cell = ws["%s%d" % (letter, excel_row)]
                cell.value = formula.format(**ctx)
            else:
                raw = row.get(name if name != "source_revenue" else "revenue", "")
                if name == "transaction_date":
                    value = dt.date.fromisoformat(raw)
                elif name == "quantity":
                    value = int(raw)
                elif name in ("unit_price", "unit_cost", "source_revenue"):
                    value = float(raw)
                else:
                    value = raw
                ws["%s%d" % (letter, excel_row)].value = value
            if value_fmt:
                ws["%s%d" % (letter, excel_row)].number_format = value_fmt

    last = len(rows) + 1
    # A print area that stops after the first fifty rows. Without it, exporting
    # this workbook to PDF for the case-study screenshots paginates 50,140 rows.
    ws.print_area = "A1:%s51" % get_column_letter(NCOL)
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    return last


def rng(col: str, last: int) -> str:
    """Absolute range on the transaction sheet, quoted so SUMIFS accepts it."""
    return "'%s'!$%s$2:$%s$%d" % (DATA_SHEET, col, col, last)


# -----------------------------------------------------------------------------
# KPI sheet. One row per indicator: what it is called, how it is defined, the
# live formula that produces it, and the independently computed figure from
# analysis.json sitting beside it. The two are compared on the reconciliation
# sheet, so a definition that does not match its own arithmetic is visible.
# -----------------------------------------------------------------------------
def build_kpis(wb: Workbook, a: dict, last: int) -> None:
    ws = new_sheet(wb, "KPIs")
    widths(ws, {"A": 34, "B": 58, "C": 18, "D": 18, "E": 12})
    page_title(ws, "Key performance indicators",
               "Every indicator is defined once and shown beside the figure the "
               "independent Python analysis produced. Money and share indicators "
               "compute live; count-style ones carry the analysis figure.", 5)
    t = a["totals"]
    rev, prof, cost = rng(COL["revenue"], last), rng(COL["profit"], last), rng(COL["cost"], last)
    qty, mon = rng(COL["quantity"], last), rng(COL["month"], last)
    cat, chan = rng(COL["category"], last), rng(COL["channel"], last)
    loc, dat = rng(COL["location"], last), rng(COL["transaction_date"], last)

    kpis = [
        ("Total revenue", "Sum of transaction revenue for the period. Revenue is "
                          "quantity x unit price, rounded to 2 decimal places per line.",
         "=ROUND(SUM(%s),2)" % rev, t["revenue"], MONEY),
        ("Total cost of sales", "Sum of quantity x unit cost across the same lines.",
         "=ROUND(SUM(%s),2)" % cost, t["cost"], MONEY),
        ("Gross profit", "Revenue less cost of sales. Clearance lines sold below "
                         "cost are included, not excluded.",
         "=ROUND(SUM(%s),2)" % prof, t["profit"], MONEY),
        ("Gross margin", "Gross profit divided by revenue.",
         "=IF(SUM(%s)=0,0,SUM(%s)/SUM(%s))" % (rev, prof, rev), t["margin_pct"] / 100, PCT),
        ("Transactions", "Count of cleaned transaction lines.",
         "=COUNTA(%s)" % rng(COL["transaction_id"], last), t["transactions"], INT),
        ("Units sold", "Sum of quantity across all lines.",
         "=SUM(%s)" % qty, t["units"], INT),
        ("Average basket value", "Revenue divided by transaction count.",
         "=IF(COUNTA(%s)=0,0,SUM(%s)/COUNTA(%s))"
         % (rng(COL["transaction_id"], last), rev, rng(COL["transaction_id"], last)),
         t["avg_basket"], MONEY),
        ("Average items per basket", "Units divided by transaction count.",
         "=IF(COUNTA(%s)=0,0,SUM(%s)/COUNTA(%s))"
         % (rng(COL["transaction_id"], last), qty, rng(COL["transaction_id"], last)),
         t["avg_items"], '0.00'),
        ("Trading days", "Distinct transaction dates in the period. Counted by "
                         "the analysis.", None,
         t["sales_days"], INT),
        ("Transactions per trading day", "Transactions divided by trading days.",
         None, t["transactions_per_trading_day"], '0.0'),
        ("Distinct products sold", "Count of products with at least one line. "
                                   "Counted by the analysis.", None,
         t["distinct_products"], INT),
        ("Outlets trading", "Distinct outlet names in the cleaned data.", None,
         t["distinct_outlets"], INT),
        ("Cities", "Distinct cities in the cleaned data.", None, t["distinct_cities"], INT),
        ("Months covered", "Distinct year-month values in the period. Counted by "
                           "the analysis.", None, len(a["monthly"]), INT),
        ("Best month", "Highest revenue month: %s." % a["best_month"]["month"], None,
         a["best_month"]["revenue"], MONEY),
        ("Weakest month", "Lowest revenue month: %s." % a["worst_month"]["month"], None,
         a["worst_month"]["revenue"], MONEY),
        ("Top 10 products, share of revenue",
         "Revenue of the ten highest-selling lines divided by total revenue.", None,
         a["concentration"]["top_10_revenue_share_pct"] / 100, PCT),
        ("Loss-making lines sold below cost",
         "Clearance transactions retained by the cleaning rules, where price was "
         "below unit cost.", None, a["clearance"]["lines"], INT),
        ("Digital share of revenue",
         "Online plus WhatsApp plus Marketplace, whole period.",
         "=IF(SUM(%s)=0,0,(SUMIFS(%s,%s,\"Online\")+SUMIFS(%s,%s,\"WhatsApp\")"
         "+SUMIFS(%s,%s,\"Marketplace\"))/SUM(%s))" % (rev, rev, chan, rev, chan, rev, chan, rev),
         sum(c["revenue"] for c in a["channels"]
             if c["channel"] in ("Online", "WhatsApp", "Marketplace")) / t["revenue"], PCT),
        ("Largest outlet share", "%s as a share of total revenue." % a["outlets"][0]["location"],
         "=IF(SUM(%s)=0,0,SUMIFS(%s,%s,\"%s\")/SUM(%s))"
         % (rev, rev, loc, a["outlets"][0]["location"], rev),
         a["outlets"][0]["revenue_share_pct"] / 100, PCT),
    ]

    row = 4
    table_header(ws, row, ["Indicator", "Definition", "Workbook value",
                           "Independent analysis", "Difference"])
    row += 1
    first_data = row
    for i, (name, definition, formula, expected, fmt) in enumerate(kpis):
        band = i % 2 == 1
        ws.cell(row=row, column=1, value=name).font = BODY_B
        ws.cell(row=row, column=1).alignment = LEFT_TOP
        ws.cell(row=row, column=1).border = BOX
        d = ws.cell(row=row, column=2, value=definition)
        d.font = BODY
        d.alignment = LEFT_TOP
        d.border = BOX
        v = ws.cell(row=row, column=3, value=formula if formula else expected)
        v.font = Font(name=FONT, size=10, bold=True, color=INK)
        v.number_format = fmt
        v.alignment = RIGHT
        v.border = BOX
        e = ws.cell(row=row, column=4, value=expected)
        e.font = BODY
        e.number_format = fmt
        e.alignment = RIGHT
        e.border = BOX
        diff = ws.cell(row=row, column=5, value="=ROUND(C%d-D%d,2)" % (row, row))
        diff.font = BODY
        diff.number_format = '0.00'
        diff.alignment = RIGHT
        diff.border = BOX
        if band:
            for col in range(1, 6):
                ws.cell(row=row, column=col).fill = FILL_PALE
        ws.row_dimensions[row].height = 28
        row += 1

    row += 1
    row = note(ws, row, "The Difference column is live. A non-zero value means the "
                        "workbook's own formula and the independent Python analysis "
                        "disagree, which is the condition tools/reconcile_workbook.py "
                        "is built to catch.", 5)
    row = note(ws, row, "Indicators with no formula in column C are counts of distinct "
                        "values or single recorded facts; they are stated in the "
                        "analysis and are not recomputed here.", 5)
    ws.print_area = "A1:E%d" % (row + 1)
    ws.page_setup.orientation = "landscape"
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    return first_data


# -----------------------------------------------------------------------------
# Summary sheets. Each one is a SUMIFS/COUNTIFS grid over the transaction sheet
# followed by a chart whose Reference is the grid it sits beside.
# -----------------------------------------------------------------------------
def summary_grid(ws, row: int, headers: list[str], entries: list[list],
                 formats: list[str | None]) -> int:
    table_header(ws, row, headers)
    row += 1
    for i, values in enumerate(entries):
        body_row(ws, row, values, formats, band=(i % 2 == 1), bold_first=True)
        row += 1
    return row


def monthly_sheet(wb: Workbook, a: dict, last: int) -> None:
    ws = new_sheet(wb, "Monthly trend")
    widths(ws, {"A": 12, "B": 16, "C": 16, "D": 14, "E": 12, "F": 11, "G": 14, "H": 27})
    page_title(ws, "Revenue and profit by month",
               "Twelve months of trading, %s to %s. Every figure is a SUMIFS over "
               "the Transactions sheet keyed on the month column, which is itself "
               "a formula on the transaction date."
               % (a["meta"]["period_start"], a["meta"]["period_end"]))
    mon, rev, prof = rng(COL["month"], last), rng(COL["revenue"], last), rng(COL["profit"], last)
    cost, qty = rng(COL["cost"], last), rng(COL["quantity"], last)
    tid = rng(COL["transaction_id"], last)

    row = 4
    table_header(ws, row, ["Month", "Revenue", "Cost of sales", "Gross profit",
                           "Margin", "Units", "Transactions",
                           "Revenue at opening prices"])
    row += 1
    first = row
    for i, m in enumerate(a["monthly"]):
        key = m["month"]
        body_row(ws, row, [
            m["label"],
            "=ROUND(SUMIFS(%s,%s,$A%d),2)" % (rev, mon, row),
            "=ROUND(SUMIFS(%s,%s,$A%d),2)" % (cost, mon, row),
            "=ROUND(SUMIFS(%s,%s,$A%d),2)" % (prof, mon, row),
            "=IF(B%d=0,0,D%d/B%d)" % (row, row, row),
            "=SUMIFS(%s,%s,$A%d)" % (qty, mon, row),
            "=COUNTIFS(%s,$A%d)" % (mon, row),
            m["at_opening_prices"],
        ], [None, MONEY, MONEY, MONEY, PCT, INT, INT, MONEY], band=(i % 2 == 1),
            bold_first=True)
        row += 1
    # The month key is "yyyy-mm" but column A shows "Mon yyyy" for the reader, so
    # the SUMIFS key column is written beside the labels and hidden from print.
    key_col = 10
    ws.cell(row=first - 1, column=key_col, value="month key").font = HEAD
    ws.cell(row=first - 1, column=key_col).fill = FILL_HEAD
    for i, m in enumerate(a["monthly"]):
        ws.cell(row=first + i, column=key_col, value=m["month"]).font = BODY
    ws.column_dimensions[get_column_letter(key_col)].hidden = True
    # Repoint the formulas at the key column rather than the display label.
    # F is in the list: the units column is a SUMIFS like its neighbours, and
    # leaving it keyed on the display label made every month read zero units.
    for i in range(len(a["monthly"])):
        rr = first + i
        for col in "BCDFG":
            cell = ws["%s%d" % (col, rr)]
            cell.value = cell.value.replace("$A%d" % rr, "$J%d" % rr)
    last_row = row - 1

    total = row
    ws.cell(row=total, column=1, value="Period").font = BODY_B
    for col, fmt in (("B", MONEY), ("C", MONEY), ("D", MONEY), ("F", INT), ("G", INT)):
        cell = ws.cell(row=total, column=ord(col) - 64,
                       value="=ROUND(SUM(%s%d:%s%d),2)" % (col, first, col, last_row)
                       if fmt == MONEY else "=SUM(%s%d:%s%d)" % (col, first, col, last_row))
        cell.font = BODY_B
        cell.number_format = fmt
        cell.alignment = RIGHT
        cell.border = Border(top=Side(style="double", color=INK))
    ws.cell(row=total, column=5, value="=IF(B%d=0,0,D%d/B%d)" % (total, total, total))
    ws.cell(row=total, column=5).number_format = PCT
    ws.cell(row=total, column=5).font = BODY_B
    ws.cell(row=total, column=5).alignment = RIGHT

    row = total + 2
    row = note(ws, row, "Column H is not a workbook formula. Re-pricing every "
                        "month's units at each product's opening price for the "
                        "period is a per-product median calculation that a "
                        "spreadsheet formula would have to fake; it is computed "
                        "in tools/analyse.py and reproduced here so the price "
                        "versus volume split on the Findings sheet can be "
                        "checked against the same numbers.")
    row = note(ws, row, "Actual revenue fell from %s in %s to %s in %s. Holding "
                        "every product at its opening price, the same baskets "
                        "would have produced %s in %s, so prices added %s while "
                        "volume and mix subtracted %s — the decline is "
                        "volume-led, partly hidden by higher prices."
               % (ngn0(a["decomposition"]["actual_revenue_first"]),
                  a["decomposition"]["first_month"],
                  ngn0(a["decomposition"]["actual_revenue_last"]),
                  a["decomposition"]["last_month"],
                  ngn0(a["decomposition"]["at_opening_prices_last"]),
                  a["decomposition"]["last_month"],
                  ngn0(a["decomposition"]["price_effect"]),
                  ngn0(abs(a["decomposition"]["volume_and_mix_effect"]))))

    chart = LineChart()
    chart.title = "Revenue and gross profit by month"
    chart.style = 2
    chart.height, chart.width = 8.4, 17.5
    chart.y_axis.title = "Naira"
    chart.x_axis.title = "Month"
    chart.y_axis.numFmt = '#,##0'
    data = Reference(ws, min_col=2, max_col=2, min_row=first - 1, max_row=last_row)
    profit = Reference(ws, min_col=4, max_col=4, min_row=first - 1, max_row=last_row)
    cats = Reference(ws, min_col=1, min_row=first, max_row=last_row)
    chart.add_data(data, titles_from_data=True)
    chart.add_data(profit, titles_from_data=True)
    chart.set_categories(cats)
    chart.series[0].graphicalProperties.line.width = 28000
    chart.series[0].graphicalProperties.line.solidFill = INK
    chart.series[1].graphicalProperties.line.width = 28000
    chart.series[1].graphicalProperties.line.solidFill = GOLD
    ws.add_chart(chart, "A%d" % (row + 1))

    bars = BarChart()
    bars.type = "col"
    bars.title = "Transactions and units by month"
    bars.height, bars.width = 8.4, 17.5
    bars.y_axis.title = "Count"
    bars.x_axis.title = "Month"
    bars.add_data(Reference(ws, min_col=6, max_col=7, min_row=first - 1, max_row=last_row),
                  titles_from_data=True)
    bars.set_categories(cats)
    bars.series[0].graphicalProperties.solidFill = INK
    bars.series[1].graphicalProperties.solidFill = GOLD
    ws.add_chart(bars, "A%d" % (row + 19))

    ws.print_area = "A1:H%d" % (row + 1)
    ws.page_setup.orientation = "landscape"
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1


def category_sheet(wb: Workbook, a: dict, last: int) -> None:
    ws = new_sheet(wb, "Category")
    widths(ws, {"A": 22, "B": 16, "C": 15, "D": 12, "E": 11, "F": 13, "G": 15, "H": 20})
    page_title(ws, "Product category performance",
               "Seven categories, ranked by revenue. The share column is a "
               "formula over the same SUMIFS, so the ranking and the percentage "
               "cannot disagree.")
    cat, rev, prof = rng(COL["category"], last), rng(COL["revenue"], last), rng(COL["profit"], last)
    cost, qty, tid = rng(COL["cost"], last), rng(COL["quantity"], last), rng(COL["transaction_id"], last)

    row = 4
    table_header(ws, row, ["Category", "Revenue", "Cost of sales", "Gross profit",
                           "Margin", "Units", "Transactions", "Share of revenue"])
    row += 1
    first = row
    for i, c in enumerate(a["categories"]):
        body_row(ws, row, [
            c["category"],
            "=ROUND(SUMIFS(%s,%s,$A%d),2)" % (rev, cat, row),
            "=ROUND(SUMIFS(%s,%s,$A%d),2)" % (cost, cat, row),
            "=ROUND(SUMIFS(%s,%s,$A%d),2)" % (prof, cat, row),
            "=IF(B%d=0,0,D%d/B%d)" % (row, row, row),
            "=SUMIFS(%s,%s,$A%d)" % (qty, cat, row),
            "=COUNTIFS(%s,$A%d)" % (cat, row),
            "=IF(SUM(%s)=0,0,B%d/SUM(%s))" % (rev, row, rev),
        ], [None, MONEY, MONEY, MONEY, PCT, INT, INT, PCT], band=(i % 2 == 1),
            bold_first=True)
        row += 1
    last_row = row - 1
    ws.cell(row=row, column=1, value="All categories").font = BODY_B
    for col, fmt in (("B", MONEY), ("C", MONEY), ("D", MONEY), ("F", INT), ("G", INT), ("H", PCT)):
        cell = ws.cell(row=row, column=ord(col) - 64)
        cell.value = ("=ROUND(SUM(%s%d:%s%d),2)" % (col, first, col, last_row)
                      if fmt == MONEY else
                      ("=SUM(%s%d:%s%d)" % (col, first, col, last_row) if fmt == INT
                       else "=SUM(H%d:H%d)" % (first, last_row)))
        cell.font = BODY_B
        cell.number_format = fmt
        cell.alignment = RIGHT
        cell.border = Border(top=Side(style="double", color=INK))
    ws.cell(row=row, column=5, value="=IF(B%d=0,0,D%d/B%d)" % (row, row, row))
    ws.cell(row=row, column=5).number_format = PCT
    ws.cell(row=row, column=5).font = BODY_B

    row += 2
    chart = BarChart()
    chart.type = "bar"
    chart.title = "Revenue by category"
    chart.height, chart.width = 9.5, 17.5
    chart.x_axis.title = "Naira"
    chart.y_axis.title = None
    chart.add_data(Reference(ws, min_col=2, max_col=2, min_row=first - 1, max_row=last_row),
                   titles_from_data=True)
    chart.set_categories(Reference(ws, min_col=1, min_row=first, max_row=last_row))
    chart.series[0].graphicalProperties.solidFill = INK
    chart.legend = None
    ws.add_chart(chart, "A%d" % row)

    margin_chart = BarChart()
    margin_chart.type = "col"
    margin_chart.title = "Gross margin by category"
    margin_chart.height, margin_chart.width = 9.5, 17.5
    margin_chart.y_axis.title = "Margin"
    margin_chart.y_axis.numFmt = '0%'
    margin_chart.add_data(Reference(ws, min_col=5, max_col=5, min_row=first - 1, max_row=last_row),
                          titles_from_data=True)
    margin_chart.set_categories(Reference(ws, min_col=1, min_row=first, max_row=last_row))
    margin_chart.series[0].graphicalProperties.solidFill = GOLD
    margin_chart.legend = None
    ws.add_chart(margin_chart, "A%d" % (row + 23))
    ws.row_breaks.append(Break(id=row + 22))

    row += 43
    # --- the pivot-equivalent grid -------------------------------------------
    months = [m["month"] for m in a["monthly"]]
    row = prose(ws, row, "Category by month — revenue", 8, H1)
    row = note(ws, row, "This is the pivot-table equivalent. openpyxl cannot write "
                        "a native PivotTable object into a workbook, so the grid is "
                        "a SUMIFS over two keys, category and month. It recalculates "
                        "with the data exactly as a pivot would, and it is honest "
                        "about being a formula grid rather than a pivot cache.")
    header_row = row
    table_header(ws, header_row, ["Category"] + months + ["Total"])
    row += 1
    mon = rng(COL["month"], last)
    grid_first = row
    for i, c in enumerate(a["categories"]):
        values = [c["category"]]
        for j, m in enumerate(months):
            col_letter = get_column_letter(2 + j)
            values.append('=ROUND(SUMIFS(%s,%s,$A%d,%s,%s$%d),2)'
                          % (rev, cat, row, mon, col_letter, header_row))
        total_col = get_column_letter(2 + len(months))
        values.append("=ROUND(SUM(B%d:%s%d),2)" % (row, get_column_letter(1 + len(months)), row))
        body_row(ws, row, values, [None] + [MONEY0] * (len(months) + 1),
                 band=(i % 2 == 1), bold_first=True)
        row += 1
    # The SUMIFS above keys on the month header, so the header row has to carry
    # the yyyy-mm key rather than a display label.
    for j, m in enumerate(months):
        cell = ws.cell(row=header_row, column=2 + j, value=m)
        cell.font = HEAD
        cell.fill = FILL_HEAD
        cell.alignment = CENTER
        cell.border = BOX
    ws.cell(row=row, column=1, value="All categories").font = BODY_B
    for j in range(len(months) + 1):
        col_letter = get_column_letter(2 + j)
        cell = ws.cell(row=row, column=2 + j,
                       value="=ROUND(SUM(%s%d:%s%d),2)"
                             % (col_letter, grid_first, col_letter, row - 1))
        cell.font = BODY_B
        cell.number_format = MONEY0
        cell.alignment = RIGHT
        cell.border = Border(top=Side(style="double", color=INK))
    for j in range(len(months) + 1):
        # The grid would reset every month column to 13, but G and H also host
        # the main table above, whose headers ("Transactions", "Share of
        # revenue") need the wider columns set at the top of this function.
        letter = get_column_letter(2 + j)
        if letter not in ("G", "H"):
            ws.column_dimensions[letter].width = 13
    ws.print_area = "A1:%s%d" % (get_column_letter(2 + len(months)), row + 2)
    ws.page_setup.orientation = "landscape"
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1


def location_sheet(wb: Workbook, a: dict, last: int) -> None:
    ws = new_sheet(wb, "Location")
    widths(ws, {"A": 32, "B": 16, "C": 15, "D": 12, "E": 11, "F": 13, "G": 17, "H": 20})
    page_title(ws, "Outlet and city performance",
               "Five outlets in four cities (two of the five trade in Lagos). The outlet table and the city "
               "table are separate SUMIFS over the same rows, and the city totals "
               "must equal the outlet totals because every outlet sits in exactly "
               "one city.")
    loc, city = rng(COL["location"], last), rng(COL["city"], last)
    rev, prof = rng(COL["revenue"], last), rng(COL["profit"], last)
    qty, tid = rng(COL["quantity"], last), rng(COL["transaction_id"], last)

    row = 4
    row = prose(ws, row, "By outlet", 8, H1)
    table_header(ws, row, ["Outlet", "Revenue", "Gross profit", "Margin",
                           "Units", "Transactions", "Average basket", "Share of revenue"])
    row += 1
    first = row
    for i, o in enumerate(a["outlets"]):
        body_row(ws, row, [
            o["location"],
            "=ROUND(SUMIFS(%s,%s,$A%d),2)" % (rev, loc, row),
            "=ROUND(SUMIFS(%s,%s,$A%d),2)" % (prof, loc, row),
            "=IF(B%d=0,0,C%d/B%d)" % (row, row, row),
            "=SUMIFS(%s,%s,$A%d)" % (qty, loc, row),
            "=COUNTIFS(%s,$A%d)" % (loc, row),
            "=IF(F%d=0,0,B%d/F%d)" % (row, row, row),
            "=IF(SUM(%s)=0,0,B%d/SUM(%s))" % (rev, row, rev),
        ], [None, MONEY, MONEY, PCT, INT, INT, MONEY, PCT], band=(i % 2 == 1),
            bold_first=True)
        row += 1
    outlet_last = row - 1
    ws.cell(row=row, column=1, value="All outlets").font = BODY_B
    for col, fmt in (("B", MONEY), ("C", MONEY), ("E", INT), ("F", INT), ("H", PCT)):
        cell = ws.cell(row=row, column=ord(col) - 64)
        cell.value = ("=ROUND(SUM(%s%d:%s%d),2)" % (col, first, col, outlet_last)
                      if fmt == MONEY else "=SUM(%s%d:%s%d)" % (col, first, col, outlet_last))
        cell.font = BODY_B
        cell.number_format = fmt
        cell.alignment = RIGHT
        cell.border = Border(top=Side(style="double", color=INK))
    ws.cell(row=row, column=4, value="=IF(B%d=0,0,C%d/B%d)" % (row, row, row))
    ws.cell(row=row, column=4).number_format = PCT
    ws.cell(row=row, column=4).font = BODY_B
    ws.cell(row=row, column=7, value="=IF(F%d=0,0,B%d/F%d)" % (row, row, row))
    ws.cell(row=row, column=7).number_format = MONEY
    ws.cell(row=row, column=7).font = BODY_B

    row += 3
    row = prose(ws, row, "By city", 8, H1)
    table_header(ws, row, ["City", "Revenue", "Gross profit", "Margin", "Units",
                           "Transactions", "Average basket", "Share of revenue"])
    row += 1
    cfirst = row
    for i, c in enumerate(a["cities"]):
        body_row(ws, row, [
            c["city"],
            "=ROUND(SUMIFS(%s,%s,$A%d),2)" % (rev, city, row),
            "=ROUND(SUMIFS(%s,%s,$A%d),2)" % (prof, city, row),
            "=IF(B%d=0,0,C%d/B%d)" % (row, row, row),
            "=SUMIFS(%s,%s,$A%d)" % (qty, city, row),
            "=COUNTIFS(%s,$A%d)" % (city, row),
            "=IF(F%d=0,0,B%d/F%d)" % (row, row, row),
            "=IF(SUM(%s)=0,0,B%d/SUM(%s))" % (rev, row, rev),
        ], [None, MONEY, MONEY, PCT, INT, INT, MONEY, PCT], band=(i % 2 == 1),
            bold_first=True)
        row += 1
    clast = row - 1

    chart = BarChart()
    chart.type = "bar"
    chart.title = "Revenue by outlet"
    chart.height, chart.width = 8.5, 17.5
    chart.x_axis.title = "Naira"
    chart.add_data(Reference(ws, min_col=2, max_col=2, min_row=first - 1, max_row=outlet_last),
                   titles_from_data=True)
    chart.set_categories(Reference(ws, min_col=1, min_row=first, max_row=outlet_last))
    chart.series[0].graphicalProperties.solidFill = INK
    chart.legend = None
    ws.add_chart(chart, "A%d" % (row + 1))

    margin = BarChart()
    margin.type = "col"
    margin.title = "Gross margin by city"
    margin.height, margin.width = 8.5, 17.5
    margin.y_axis.numFmt = '0%'
    margin.add_data(Reference(ws, min_col=4, max_col=4, min_row=cfirst - 1, max_row=clast),
                    titles_from_data=True)
    margin.set_categories(Reference(ws, min_col=1, min_row=cfirst, max_row=clast))
    margin.series[0].graphicalProperties.solidFill = GOLD
    margin.legend = None
    ws.add_chart(margin, "A%d" % (row + 20))

    row += 40
    row = note(ws, row, "Outlet totals and city totals are computed independently "
                        "from the same rows. tools/reconcile_workbook.py checks that "
                        "the two tables sum to the same revenue, which is the "
                        "arithmetic a reader would do by hand.")
    ws.print_area = "A1:H%d" % row
    ws.page_setup.orientation = "landscape"
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1


def channel_sheet(wb: Workbook, a: dict, last: int) -> None:
    ws = new_sheet(wb, "Channel")
    widths(ws, {"A": 18, "B": 18, "C": 16, "D": 19, "E": 17, "F": 19, "G": 17, "H": 16})
    page_title(ws, "Sales channel performance and the shift across the year",
               "Whole-period performance first, then the same channels split "
               "across the first and second six months. The split uses SUMIFS "
               "with date bounds rather than a hard-coded half, so it follows the "
               "data if the period changes.")
    chan, rev, prof = rng(COL["channel"], last), rng(COL["revenue"], last), rng(COL["profit"], last)
    qty, tid, dat = rng(COL["quantity"], last), rng(COL["transaction_id"], last), rng(COL["transaction_date"], last)
    months = [m["month"] for m in a["monthly"]]
    split = months[6] + "-01"

    row = 4
    table_header(ws, row, ["Channel", "Revenue", "Gross profit", "Margin",
                           "Transactions", "Units", "Average basket", "Share of revenue"])
    row += 1
    first = row
    for i, c in enumerate(a["channels"]):
        body_row(ws, row, [
            c["channel"],
            "=ROUND(SUMIFS(%s,%s,$A%d),2)" % (rev, chan, row),
            "=ROUND(SUMIFS(%s,%s,$A%d),2)" % (prof, chan, row),
            "=IF(B%d=0,0,C%d/B%d)" % (row, row, row),
            "=COUNTIFS(%s,$A%d)" % (chan, row),
            "=SUMIFS(%s,%s,$A%d)" % (qty, chan, row),
            "=IF(E%d=0,0,B%d/E%d)" % (row, row, row),
            "=IF(SUM(%s)=0,0,B%d/SUM(%s))" % (rev, row, rev),
        ], [None, MONEY, MONEY, PCT, INT, INT, MONEY, PCT], band=(i % 2 == 1),
            bold_first=True)
        row += 1
    chan_last = row - 1

    pie = PieChart()
    pie.title = "Share of revenue by channel"
    pie.height, pie.width = 9.0, 12.5
    pie.add_data(Reference(ws, min_col=2, max_col=2, min_row=first - 1, max_row=chan_last),
                 titles_from_data=True)
    pie.set_categories(Reference(ws, min_col=1, min_row=first, max_row=chan_last))
    pie.dataLabels = DataLabelList()
    pie.dataLabels.showPercent = True
    ws.add_chart(pie, "J%d" % (first - 1))

    row += 1
    row = prose(ws, row, "First half against second half", 8, H1)
    row = note(ws, row, "First half is %s to %s, second half is %s to %s. The "
                        "boundaries are the period's own months, and each cell is "
                        "a SUMIFS bounded by date, so nothing here is typed in."
               % (months[0], months[5], months[6], months[-1]))
    head = row
    table_header(ws, head, ["Channel", "First half revenue", "First half share",
                            "Second half revenue", "Second half share",
                            "Change in share (pp)", "Second half margin", ""])
    row += 1
    hfirst = row
    for i, c in enumerate(a["channels"]):
        name = c["channel"]
        body_row(ws, row, [
            name,
            '=ROUND(SUMIFS(%s,%s,$A%d,%s,">="&DATE(%s),%s,"<"&DATE(%s)),2)'
            % (rev, chan, row, dat, ",".join(split_date(months[0])), dat,
               ",".join(split_date(months[6]))),
            '=IF(SUMIFS(%s,%s,">="&DATE(%s),%s,"<"&DATE(%s))=0,0,B%d/SUMIFS(%s,%s,">="&DATE(%s),%s,"<"&DATE(%s)))'
            % (rev, dat, ",".join(split_date(months[0])), dat, ",".join(split_date(months[6])),
               row, rev, dat, ",".join(split_date(months[0])), dat,
               ",".join(split_date(months[6]))),
            '=ROUND(SUMIFS(%s,%s,$A%d,%s,">="&DATE(%s)),2)'
            % (rev, chan, row, dat, ",".join(split_date(months[6]))),
            '=IF(SUMIFS(%s,%s,">="&DATE(%s))=0,0,D%d/SUMIFS(%s,%s,">="&DATE(%s)))'
            % (rev, dat, ",".join(split_date(months[6])), row, rev, dat,
               ",".join(split_date(months[6]))),
            "=ROUND((E%d-C%d)*100,2)" % (row, row),
            '=IF(SUMIFS(%s,%s,$A%d,%s,">="&DATE(%s))=0,0,SUMIFS(%s,%s,$A%d,%s,">="&DATE(%s))/SUMIFS(%s,%s,$A%d,%s,">="&DATE(%s)))'
            % (rev, chan, row, dat, ",".join(split_date(months[6])),
               prof, chan, row, dat, ",".join(split_date(months[6])),
               rev, chan, row, dat, ",".join(split_date(months[6]))),
            "",
        ], [None, MONEY, PCT, MONEY, PCT, '0.00', PCT, None], band=(i % 2 == 1),
            bold_first=True)
        row += 1
    hlast = row - 1

    shift = BarChart()
    shift.type = "col"
    shift.grouping = "clustered"
    shift.title = "Revenue by channel: first half against second half"
    shift.height, shift.width = 9.0, 17.5
    shift.y_axis.title = "Naira"
    shift.add_data(Reference(ws, min_col=2, max_col=2, min_row=head, max_row=hlast),
                   titles_from_data=True)
    shift.add_data(Reference(ws, min_col=4, max_col=4, min_row=head, max_row=hlast),
                   titles_from_data=True)
    shift.set_categories(Reference(ws, min_col=1, min_row=hfirst, max_row=hlast))
    shift.series[0].graphicalProperties.solidFill = INK
    shift.series[1].graphicalProperties.solidFill = GOLD
    ws.add_chart(shift, "A%d" % (row + 1))

    row += 21
    fh, sh = a["channel_shift"]["first_half"], a["channel_shift"]["second_half"]
    row = note(ws, row, "Digital channels (Online, WhatsApp, Marketplace) carried "
                        "%.2f%% of revenue in the first half and %.2f%% in the "
                        "second half, a movement of %.2f percentage points over "
                        "six months."
               % (fh["digital_share_pct"], sh["digital_share_pct"],
                  sh["digital_share_pct"] - fh["digital_share_pct"]))
    row = note(ws, row, "Column F is in percentage points, not percent. A channel "
                        "that moves from 12%% to 15%% of revenue has moved 3 "
                        "percentage points, and reporting that as 3%% understates "
                        "it by a factor of twelve.")
    ws.print_area = "A1:H%d" % row
    ws.page_setup.orientation = "landscape"
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1


def split_date(month: str) -> list[str]:
    """month is a "yyyy-mm" key; returns the DATE() arguments for its first day."""
    parts = month.split("-")
    return [parts[0], parts[1], "1"]


def product_sheet(wb: Workbook, a: dict, last: int) -> None:
    ws = new_sheet(wb, "Products")
    widths(ws, {"A": 34, "B": 18, "C": 16, "D": 15, "E": 11, "F": 11, "G": 15,
                "H": 20, "I": 18})
    page_title(ws, "Product performance and concentration",
               "All %d lines that sold in the period, ranked by revenue, with a "
               "running cumulative share so the Pareto shape is a formula and not "
               "an assertion." % a["concentration"]["products_sold"])
    prod, cat = rng(COL["product"], last), rng(COL["category"], last)
    rev, prof = rng(COL["revenue"], last), rng(COL["profit"], last)
    qty, tid = rng(COL["quantity"], last), rng(COL["transaction_id"], last)

    row = 4
    table_header(ws, row, ["Product", "Category", "Revenue", "Gross profit",
                           "Margin", "Units", "Transactions", "Share of revenue",
                           "Cumulative share"])
    row += 1
    first = row
    products = a["products"]
    for i, p in enumerate(products):
        body_row(ws, row, [
            p["product"], p["category"],
            "=ROUND(SUMIFS(%s,%s,$A%d),2)" % (rev, prod, row),
            "=ROUND(SUMIFS(%s,%s,$A%d),2)" % (prof, prod, row),
            "=IF(C%d=0,0,D%d/C%d)" % (row, row, row),
            "=SUMIFS(%s,%s,$A%d)" % (qty, prod, row),
            "=COUNTIFS(%s,$A%d)" % (prod, row),
            "=IF(SUM(%s)=0,0,C%d/SUM(%s))" % (rev, row, rev),
            "=IF(SUM(%s)=0,0,SUM($C$%d:C%d)/SUM(%s))" % (rev, first, row, rev),
        ], [None, None, MONEY, MONEY, PCT, INT, INT, PCT, PCT],
            band=(i % 2 == 1), bold_first=True)
        row += 1
    prod_last = row - 1

    top = min(15, len(products))
    bars = BarChart()
    bars.type = "bar"
    bars.title = "Top %d products by revenue, with cumulative share" % top
    bars.height, bars.width = 12.0, 18.0
    bars.x_axis.title = "Naira"
    bars.add_data(Reference(ws, min_col=3, max_col=3, min_row=first - 1, max_row=first + top - 1),
                  titles_from_data=True)
    bars.set_categories(Reference(ws, min_col=1, min_row=first, max_row=first + top - 1))
    bars.series[0].graphicalProperties.solidFill = INK
    line = LineChart()
    line.add_data(Reference(ws, min_col=9, max_col=9, min_row=first - 1, max_row=first + top - 1),
                  titles_from_data=True)
    line.y_axis.axId = 200
    line.y_axis.title = "Cumulative share"
    line.y_axis.numFmt = '0%'
    line.series[0].graphicalProperties.line.solidFill = GOLD
    line.series[0].graphicalProperties.line.width = 28000
    line.series[0].smooth = False
    bars.y_axis.crosses = "autoZero"
    bars += line
    ws.add_chart(bars, "K%d" % (first - 1))

    row += 1
    row = prose(ws, row, "Concentration", 8, H1)
    conc = a["concentration"]
    facts = [
        ("Products sold in the period", conc["products_sold"], INT),
        ("Top 10 products, share of revenue", conc["top_10_revenue_share_pct"] / 100, PCT),
        ("Lines that sold below cost", conc["loss_making_products"], INT),
    ]
    for i, (label, value, fmt) in enumerate(facts):
        ws.cell(row=row, column=1, value=label).font = BODY_B
        ws.cell(row=row, column=1).alignment = LEFT
        cell = ws.cell(row=row, column=3, value=value)
        cell.font = Font(name=FONT, size=10, bold=True, color=INK)
        cell.number_format = fmt
        cell.alignment = RIGHT
        row += 1

    row += 1
    row = prose(ws, row, "The five weakest lines by gross profit", 8, H1)
    table_header(ws, row, ["Product", "Category", "Revenue", "Gross profit",
                           "Margin", "Units", "", "", ""])
    row += 1
    for i, p in enumerate(conc["bottom_5_by_profit"]):
        body_row(ws, row, [p["product"], p["category"], p["revenue"], p["profit"],
                           p["margin_pct"] / 100, p["units"], "", "", ""],
                 [None, None, MONEY, MONEY, PCT, INT, None, None, None],
                 band=(i % 2 == 1), bold_first=True)
        row += 1
    row = note(ws, row + 1, "This table is the one place in the workbook where "
                            "figures are written as values rather than formulas. "
                            "Ranking by profit and taking the bottom five is a "
                            "sort the spreadsheet would have to fake with array "
                            "formulas; the ranking is done in tools/analyse.py and "
                            "the numbers are the same ones the live columns above "
                            "produce for those five products.")
    ws.print_area = "A1:I%d" % row
    ws.page_setup.orientation = "landscape"
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1


def quality_sheet(wb: Workbook, a: dict, s: dict, last: int, rows: int) -> None:
    ws = new_sheet(wb, "Data quality", tab=ALERT)
    widths(ws, {"A": 46, "B": 14, "C": 14, "D": 60})
    page_title(ws, "Data quality: what arrived, what was refused, what was repaired",
               "The raw extract was %s rows. The cleaned file the rest of this "
               "workbook reads is %s rows. This sheet accounts for the difference "
               "line by line, and the reconciliation at the bottom is a live "
               "formula over the Transactions sheet rather than a restated total."
               % ("{:,}".format(s["raw_rows"]), "{:,}".format(s["cleaned_rows"])), 4)

    row = 4
    row = prose(ws, row, "Row accounting", 4, H1)
    table_header(ws, row, ["Measure", "Rows", "", "Note"])
    row += 1
    accounting = [
        ("Rows in the raw extract", s["raw_rows"],
         "data/raw_transactions.csv, sha16 %s" % s["source_sha16"]),
        ("Rows refused by the cleaning rules", s["rejected_rows"],
         "Each carries a reason; the reasons are itemised below."),
        ("Rows in the cleaned file", s["cleaned_rows"],
         "data/cleaned_transactions.csv, sha16 %s" % s["output_sha16"]),
    ]
    for i, (label, value, why) in enumerate(accounting):
        body_row(ws, row, [label, value, "", why], [None, INT, None, None],
                 band=(i % 2 == 1), bold_first=True)
        ws.cell(row=row, column=4).alignment = LEFT_TOP
        row += 1
    ws.cell(row=row, column=1, value="Check: raw = cleaned + refused").font = BODY_B
    check = ws.cell(row=row, column=2, value="=IF(B6=B7+B8,\"reconciles\",\"DOES NOT RECONCILE\")")
    check.font = Font(name=FONT, size=10, bold=True, color=INK)
    check.alignment = RIGHT
    row += 2

    row = prose(ws, row, "Why rows were refused", 4, H1)
    table_header(ws, row, ["Reason", "Rows", "Share of refusals", "What it means"])
    row += 1
    reasons_meaning = {
        "missing_location": "No outlet on the line, so it cannot be attributed to a place. Refused "
                            "rather than imputed: guessing an outlet would move revenue between cities.",
        "missing_channel": "No sales channel, so the line cannot be attributed to a route to market.",
        "duplicate_row": "An exact repeat of another line on all thirteen fields. One copy is kept and "
                         "counted here; the copies are the refusals.",
        "negative_quantity": "Units below zero. A return is a different record type and this extract "
                             "does not carry one, so a negative quantity is a keying error.",
        "missing_quantity": "No quantity, so revenue cannot be derived and the line has no size.",
        "missing_unit_price": "No unit price, so revenue cannot be derived.",
        "zero_unit_price": "A zero price with no clearance flag to explain it. Genuine free-of-charge "
                           "lines would be a promotion record, not a sale.",
        "missing_unit_cost": "No unit cost, so profit and margin cannot be derived.",
        "missing_product": "No product, so the line cannot be attributed to a category or a range.",
        "zero_quantity": "A zero-unit sale carries no revenue, no cost and no meaning.",
        "unparseable_date": "A date that is not a date in any recognised format, including the "
                            "ambiguous slash spellings the day component could not prove.",
        "date_out_of_period": "Outside 2025-12-01 to 2026-11-30, the twelve months the extract claims "
                              "to cover. Including them would put a thirteenth month in every trend.",
        "implausible_unit_price": "More than %.0f times the product's own median price across the "
                                  "period. The multiple is derived from the data, not chosen."
                                  % s["implausible_multiple"],
        "missing_transaction_date": "No date at all, so the line cannot be placed in a month, a "
                                    "weekday or a half.",
    }
    total_rejected = s["rejected_rows"] or 1
    for i, (reason, count) in enumerate(s["reject_reasons"].items()):
        body_row(ws, row, [reason, count, count / total_rejected,
                           reasons_meaning.get(reason, "")],
                 [None, INT, PCT, None], band=(i % 2 == 1), bold_first=True)
        ws.cell(row=row, column=4).alignment = LEFT_TOP
        row += 1
    row += 1

    row = prose(ws, row, "Values repaired rather than refused", 4, H1)
    row = note(ws, row, "A repair is used only where the correct value is "
                        "recoverable from the record itself or from a closed "
                        "vocabulary. Anything ambiguous is refused instead, "
                        "because guessing a figure and then reporting it is worse "
                        "than reporting the row count it cost. The repair names "
                        "below are the pipeline's own log strings, unedited, each "
                        "carrying the rule that produced it.", 4)
    total_repairs = sum(s["repairs"].values()) or 1
    table_header(ws, row, ["Repair, as logged by the pipeline", "Values",
                           "Share of repairs", ""])
    row += 1
    for i, (kind, count) in enumerate(s["repairs"].items()):
        body_row(ws, row, [kind, count, count / total_repairs, ""],
                 [None, INT, PCT, None], band=(i % 2 == 1), bold_first=True)
        ws.cell(row=row, column=1).alignment = LEFT_TOP
        ws.row_dimensions[row].height = max(16, 13 * (1 + len(kind) // 50))
        row += 1
    body_row(ws, row, ["All repairs", total_repairs, 1.0, ""],
             [None, INT, PCT, None], bold_first=True)
    ws.cell(row=row, column=1).border = Border(top=Side(style="double", color=INK))
    row += 2

    row = prose(ws, row, "Vocabulary before and after cleaning", 4, H1)
    table_header(ws, row, ["Field", "Distinct in raw", "Distinct after cleaning", "Note"])
    row += 1
    vocab = [
        ("Category", "category", "Folded to the seven-category vocabulary by rule R2."),
        ("Outlet", "location", "Resolved to the five registered outlets by rule R3."),
        ("Channel", "channel", "Resolved to the five channels by rule R4."),
        ("City", "city", "Unchanged: city is derived from the outlet, so it was "
                         "already consistent once the outlets were resolved."),
        ("Product", "product", "Unchanged: product names were already a closed set."),
    ]
    for i, (field, key, why) in enumerate(vocab):
        body_row(ws, row, [field, s["vocabulary_before"].get(key),
                           s["vocabulary_after"].get(key), why],
                 [None, INT, INT, None], band=(i % 2 == 1), bold_first=True)
        ws.cell(row=row, column=4).alignment = LEFT_TOP
        row += 1
    row += 1

    row = prose(ws, row, "Flags carried forward", 4, H1)
    table_header(ws, row, ["Flag, as logged by the pipeline", "Rows", "",
                           "Why it is a flag and not a repair"])
    row += 1
    for i, (flag, count) in enumerate(s["flags"].items()):
        body_row(ws, row, [flag, count, "",
                           "Sold below cost. This is clearance trading, which is a "
                           "real commercial event, so the row is kept and flagged "
                           "rather than corrected or dropped. Dropping it would "
                           "inflate every margin in this workbook, and correcting "
                           "it would rewrite a price the business actually charged."],
                 [None, INT, None, None], band=(i % 2 == 1), bold_first=True)
        ws.cell(row=row, column=1).alignment = LEFT_TOP
        ws.cell(row=row, column=4).alignment = LEFT_TOP
        ws.row_dimensions[row].height = 44
        row += 1
    row += 1

    row = prose(ws, row, "What cleaning was worth", 4, H1)
    delta = s["raw_revenue_as_stored"] - s["cleaned_revenue"]
    row = note(ws, row, "Summing the revenue column exactly as it arrived gives %s. "
                        "The cleaned file, which is what every figure in this "
                        "workbook is built from, gives %s — a difference of %s, or "
                        "%.1f%% of the cleaned total. Part of that gap is the %s "
                        "refused rows leaving the file, and part is the %s lines "
                        "where the stored revenue disagreed with quantity times "
                        "unit price and was recomputed by rule R9. Either way, an "
                        "analysis run straight off the raw extract would have "
                        "reported revenue this business did not earn."
               % (ngn(s["raw_revenue_as_stored"]), ngn(s["cleaned_revenue"]),
                  ngn(delta), delta / s["cleaned_revenue"] * 100,
                  "{:,}".format(s["rejected_rows"]),
                  "{:,}".format(s["repairs"].get(
                      "R9 revenue recomputed: the stored figure disagreed with "
                      "quantity x unit price", 0))), 4)
    row += 1

    row = prose(ws, row, "Live reconciliation against the Transactions sheet", 4, H1)
    rev, prof, cost = rng(COL["revenue"], last), rng(COL["profit"], last), rng(COL["cost"], last)
    src, tid = rng(COL["source_revenue"], last), rng(COL["transaction_id"], last)
    checks = [
        ("Rows on the Transactions sheet", "=COUNTA(%s)" % tid, INT,
         "Must equal the cleaned row count above."),
        ("Rows whose formula revenue disagrees with the cleaned value",
         "=SUMPRODUCT(--(ROUND(%s-%s,2)<>0))" % (rev, src), INT,
         "Column H is =ROUND(quantity x unit price,2). Column P is the revenue the "
         "cleaning pipeline wrote. Any disagreement means the workbook and the "
         "pipeline are doing different arithmetic."),
        ("Revenue less cost equals profit",
         "=ROUND(SUM(%s)-SUM(%s)-SUM(%s),2)" % (rev, cost, prof), MONEY,
         "Must be zero."),
        ("Total revenue", "=ROUND(SUM(%s),2)" % rev, MONEY,
         "The figure every summary sheet sums to."),
        ("Total gross profit", "=ROUND(SUM(%s),2)" % prof, MONEY,
         "The figure the margin indicators divide by revenue."),
    ]
    table_header(ws, row, ["Check", "Value", "", "Expected"])
    row += 1
    for i, (label, formula, fmt, expected) in enumerate(checks):
        body_row(ws, row, [label, formula, "", expected], [None, fmt, None, None],
                 band=(i % 2 == 1), bold_first=True)
        ws.cell(row=row, column=1).alignment = LEFT_TOP
        ws.cell(row=row, column=4).alignment = LEFT_TOP
        ws.row_dimensions[row].height = 28
        row += 1
    row = note(ws, row + 1, "Ground truth, for the record: the generator that "
                            "wrote the raw extract also wrote the clean answer key "
                            "it intended, and tools/verify_cleaning.py grades the "
                            "cleaning pipeline against that key without the "
                            "pipeline ever reading it. That check scored 30 of 30. "
                            "This sheet reconciles the workbook against the cleaned "
                            "file; the verifier reconciles the cleaned file against "
                            "the truth. They are different questions and both are "
                            "asked.", 4)
    ws.print_area = "A1:D%d" % row
    ws.page_setup.orientation = "portrait"
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1


def dictionary_sheet(wb: Workbook, a: dict, s: dict) -> None:
    ws = new_sheet(wb, "Data dictionary")
    widths(ws, {"A": 22, "B": 14, "C": 30, "D": 62})
    page_title(ws, "Data dictionary",
               "Every field in the cleaned transaction file: its type, the values "
               "it may take, and where it came from.", 4)
    vb, va = s["vocabulary_before"], s["vocabulary_after"]
    entries = [
        ("transaction_id", "Text", "TXN-nnnnn",
         "Primary key. Re-issued in sequence by cleaning rule R10 after refusals "
         "and duplicate collapses, so the identifiers in the cleaned file are "
         "contiguous and unique. The raw extract's identifiers are not preserved "
         "because some of them were duplicated or missing."),
        ("transaction_date", "Date", "%s to %s" % (s["period_start"], s["period_end"]),
         "ISO 8601 in the cleaned file. The raw extract mixed ISO with slashed "
         "day-first and month-first spellings; rule R5 rewrites a date only where "
         "the day component proves the order, and refuses the row where it does "
         "not. %s dates looked day-first and %s of them could be proved."
         % (s["day_first_dates"], s["day_first_proved"])),
        ("product", "Text", "%d distinct product names" % va["product"],
         "Line name as sold, including pack size where the shop prints one. "
         "Not normalised beyond trimming, because the names are already a closed "
         "set in the source."),
        ("category", "Text", "%d categories" % va["category"],
         "Beverages, Food Cupboard, Household, Personal Care, Baby & Child, "
         "Stationery, Snacks & Confectionery. The raw extract carried %d "
         "spellings of these %d; rule R2 folds case, ampersands and plurals "
         "against the vocabulary." % (vb["category"], va["category"])),
        ("quantity", "Whole number", "1 and above",
         "Units on the line. Zero and negative quantities are refused: a return "
         "is a different record type and this extract does not carry one."),
        ("unit_price", "Decimal (2dp)", "Naira, positive",
         "Shelf price charged on that line, including clearance prices. Prices "
         "more than %.0f times the product's own median for the period are "
         "refused as keying errors; the multiple is derived from the data rather "
         "than chosen." % s["implausible_multiple"]),
        ("unit_cost", "Decimal (2dp)", "Naira, positive",
         "Cost of one unit to the business. Drifts month to month with supplier "
         "pricing in the source data."),
        ("revenue", "Decimal (2dp)", "Naira",
         "quantity x unit_price, rounded per line. In this workbook column H "
         "computes it by formula; column P carries the value the cleaning "
         "pipeline wrote, and the Data Quality sheet proves the two agree on "
         "every row. Rule R9 recomputes it wherever the stored figure disagreed."),
        ("cost", "Decimal (2dp)", "Naira", "quantity x unit_cost, rounded per line."),
        ("profit", "Decimal (2dp)", "Naira, may be negative",
         "revenue less cost. Negative values are legitimate: they are clearance "
         "lines sold below cost, flagged by R12 rather than dropped."),
        ("location", "Text", "%d outlets" % va["location"],
         "Trading name of the outlet, resolved from %d raw spellings by rule R3 "
         "against the outlet register." % vb["location"]),
        ("city", "Text", "%d cities" % va["city"],
         "City the outlet trades in. Derived from the outlet, not supplied "
         "independently, so the two can never disagree. Two of the five outlets "
         "trade in the same city, which is why there are fewer cities than "
         "outlets."),
        ("channel", "Text", "%d channels" % va["channel"],
         "In-store, Online, WhatsApp, Marketplace, Phone. Resolved from %d raw "
         "spellings by rule R4." % vb["channel"]),
    ]
    row = 4
    table_header(ws, row, ["Field", "Type", "Permitted values", "Notes and provenance"])
    row += 1
    for i, (field, typ, allowed, notes) in enumerate(entries):
        body_row(ws, row, [field, typ, allowed, notes], [None, None, None, None],
                 band=(i % 2 == 1), bold_first=True)
        for col in (3, 4):
            ws.cell(row=row, column=col).alignment = LEFT_TOP
        ws.row_dimensions[row].height = max(28, 13 * (1 + len(notes) // 70))
        row += 1
    row += 1
    row = prose(ws, row, "Fields this workbook adds", 4, H1)
    table_header(ws, row, ["Column", "Type", "Formula", "Why it exists"])
    row += 1
    added = [
        ("margin", "Percentage", "=IF(revenue=0,0,profit/revenue)",
         "Margin per line, so a category or outlet margin can be recomputed from "
         "the lines rather than averaged from percentages."),
        ("month", "Text yyyy-mm", '=TEXT(date,"yyyy-mm")',
         "The key every monthly SUMIFS joins on. Derived from the date by "
         "formula, so it cannot drift from it."),
        ("Revenue as cleaned", "Decimal (2dp)", "value from the cleaned CSV",
         "A reconciliation column. It exists only so the Data Quality sheet can "
         "prove, row by row, that the workbook's formula arithmetic reproduces "
         "the pipeline's."),
    ]
    for i, (col, typ, formula, why) in enumerate(added):
        body_row(ws, row, [col, typ, formula, why], [None, None, None, None],
                 band=(i % 2 == 1), bold_first=True)
        # These strings document formulas that live on other sheets. openpyxl
        # treats a leading "=" as a formula to evaluate, so the cell is pushed
        # back to text here; left alone it renders #NAME? instead of the example.
        ws.cell(row=row, column=3).data_type = "s"
        ws.cell(row=row, column=4).alignment = LEFT_TOP
        ws.row_dimensions[row].height = 30
        row += 1
    ws.print_area = "A1:D%d" % row
    ws.page_setup.orientation = "landscape"
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1


def methodology_sheet(wb: Workbook, s: dict, a: dict) -> None:
    ws = new_sheet(wb, "Methodology")
    widths(ws, {"A": 6, "B": 30, "C": 78, "D": 26})
    page_title(ws, "Methodology",
               "The fifteen steps the brief asks for, what was actually done at "
               "each one, and the file that holds the evidence. Steps are not "
               "marked done unless something on disk shows the work.", 4)
    steps = [
        ("Raw data inspection",
         "The extract was read in full before any rule was written: %s rows, 13 "
         "columns, %s distinct category spellings for seven categories, %s "
         "distinct outlet spellings for five outlets, %s distinct channel "
         "spellings for five channels, and %s dates written day-first of which "
         "only %s could be proved from the day component. Those counts are what "
         "decided the cleaning rules; none of them was guessed."
         % ("{:,}".format(s["raw_rows"]), s["vocabulary_before"].get("category"),
            s["vocabulary_before"].get("location"), s["vocabulary_before"].get("channel"),
            s["day_first_dates"], s["day_first_proved"]),
         "evidence/cleaning-stats.json"),
        ("Data-quality assessment",
         "The generator wrote a defect ledger as it corrupted the extract, naming "
         "25 defect classes and the rows each touched. The ledger was written for "
         "the verifier, not for the cleaner: the cleaning pipeline never reads it. "
         "That separation is what makes the verification a test rather than a "
         "restatement.",
         "evidence/defect-ledger.json"),
        ("Missing-value analysis",
         "Every field was counted for blanks and for values that parse to nothing. "
         "Missing values account for %s of the %s refusals, across %s distinct "
         "missing-field reasons. Missing key fields are refused rather than "
         "imputed, because a line with no product or no date cannot be attributed "
         "to a category, an outlet or a month, and imputing one would put a "
         "fabricated figure into every summary that groups by it."
         % ("{:,}".format(sum(v for k, v in s["reject_reasons"].items()
                             if k.startswith("missing_"))),
            "{:,}".format(s["rejected_rows"]),
            len([k for k in s["reject_reasons"] if k.startswith("missing_")])),
         "evidence/cleaning-stats.json"),
        ("Duplicate detection",
         "Duplicates were detected on the full tuple of all thirteen fields, not "
         "on the identifier alone, because some identifiers in the raw extract "
         "were themselves duplicated while describing different sales. %s exact "
         "duplicates were collapsed to one copy each and are counted as refusals."
         % s["reject_reasons"].get("duplicate_row", 0),
         "evidence/cleaning-stats.json"),
        ("Data cleaning",
         "Thirteen numbered rules, R1 to R13, each writing its own reason string "
         "into the log. %s rows were refused across %s distinct reasons and %s "
         "individual values were repaired across %s kinds of repair. Refusal beat "
         "repair wherever the correct value was not recoverable from the record "
         "itself."
         % ("{:,}".format(s["rejected_rows"]), len(s["reject_reasons"]),
            "{:,}".format(sum(s["repairs"].values())), len(s["repairs"])),
         "tools/clean_transactions.py"),
        ("Data transformation",
         "Vocabulary folding for category (R2), outlet (R3) and channel (R4); date "
         "normalisation to ISO 8601 (R5); numeric-written-as-text parsed back (R6); "
         "per-line recomputation of revenue, cost and profit where the stored "
         "figures disagreed with the arithmetic (R9); identifier re-issue (R10); "
         "whitespace trimming (R1/R13). The city field is derived from the outlet, "
         "so the two can never disagree.",
         "tools/clean_transactions.py"),
        ("KPI definition",
         "Nineteen indicators, each with a written definition on the KPIs sheet "
         "and a live formula beside it. Definitions were fixed before the figures "
         "were read, so no indicator was chosen because it flattered the result.",
         "workbook: KPIs"),
        ("Exploratory analysis",
         "Distribution of revenue across months, categories, outlets, cities, "
         "channels and products; weekday against weekend shape; basket size and "
         "items per basket; concentration in the top ten lines.",
         "evidence/analysis.json"),
        ("Revenue and profit analysis",
         "Revenue, cost and profit were reconciled three ways: per line against "
         "the cleaned values, per group against the total, and in total against "
         "the generator's answer key. The analysis script refuses to write its "
         "output unless every grouping sums back to the total.",
         "tools/analyse.py"),
        ("Product and category performance",
         "All %d selling lines ranked by revenue with a cumulative share, the "
         "seven categories with margin and share, and the five weakest lines by "
         "gross profit called out separately rather than buried in the ranking."
         % a["concentration"]["products_sold"],
         "workbook: Products, Category"),
        ("Location comparisons",
         "Five outlets and four cities computed as two independent groupings over "
         "the same rows, then checked against each other. Average basket is "
         "reported beside revenue because an outlet can lead on one and trail on "
         "the other.",
         "workbook: Location"),
        ("Sales-channel analysis",
         "Whole-period channel performance plus a first-half against second-half "
         "split bounded by date in the formula, so the movement in digital share "
         "is measured rather than asserted.",
         "workbook: Channel"),
        ("Time-based trends",
         "Twelve monthly periods with revenue, cost, profit, margin, units and "
         "transaction counts, plus the weekday shape and the weekend against "
         "weekday comparison.",
         "workbook: Monthly trend"),
        ("Findings",
         "Every finding on the Findings sheet quotes a figure that appears in "
         "this workbook, and each is labelled with the sheet it can be checked "
         "on. No finding is stated that the data does not carry.",
         "workbook: Findings"),
        ("Business recommendations",
         "Each recommendation names the finding it follows from and the sheet "
         "where that finding can be verified. Recommendations that the data "
         "cannot support were not written.",
         "workbook: Recommendations"),
    ]
    row = 4
    table_header(ws, row, ["#", "Step", "What was done", "Evidence"])
    row += 1
    for i, (name, what, evidence) in enumerate(steps):
        body_row(ws, row, [i + 1, name, what, evidence], [INT, None, None, None],
                 band=(i % 2 == 1))
        ws.cell(row=row, column=2).font = BODY_B
        ws.cell(row=row, column=2).alignment = LEFT_TOP
        ws.cell(row=row, column=3).alignment = LEFT_TOP
        ws.cell(row=row, column=4).alignment = LEFT_TOP
        ws.cell(row=row, column=4).font = Font(name="Consolas", size=9, color=MUTED)
        ws.row_dimensions[row].height = max(30, 12 * (1 + len(what) // 85))
        row += 1

    row += 1
    row = prose(ws, row, "Verification, and what it does and does not prove", 4, H1)
    for text in [
        "The dataset is synthetic. It was generated by tools/make_dataset.py for "
        "this portfolio project and describes a fictional Nigerian retailer, "
        "Savannah Mart. No real business's figures appear anywhere in this "
        "workbook, and none of the findings should be read as describing a real "
        "company's trading.",
        "Because the data is generated, the generator knows the right answers. It "
        "wrote them to evidence/oracle_clean.csv before any defect was injected, "
        "and tools/verify_cleaning.py grades the cleaning pipeline against that "
        "file. The pipeline never reads it. That check scored 30 of 30, including "
        "row-set equality, byte equality on all thirteen columns for every "
        "surviving row, and total revenue and profit equal to the answer key to "
        "the kobo.",
        "tools/analyse.py recomputes every grouping from the cleaned file a second "
        "time and refuses to write its output unless month, category, outlet, "
        "channel, city and product sums each equal the corresponding total. That "
        "is an internal consistency check, not a check against reality: it proves "
        "the arithmetic closes, not that the trading patterns are true.",
        "tools/reconcile_workbook.py recalculates this workbook in LibreOffice and "
        "compares every summary figure against evidence/analysis.json, which was "
        "computed independently in Python. It also checks that each chart's source "
        "range is the range its title claims. A figure that only exists in the "
        "workbook and cannot be reproduced from the data does not survive that "
        "check.",
        "What is not verified: whether a real Nigerian retailer's sales would look "
        "like this. The seasonal factors, outlet weights and channel mix are "
        "plausible constructions chosen by the generator, not measurements of any "
        "market.",
    ]:
        row = prose(ws, row, text, 4)
        row += 1
    ws.print_area = "A1:D%d" % row
    ws.page_setup.orientation = "landscape"
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1


def findings_sheet(wb: Workbook, a: dict, s: dict) -> list[tuple[str, str]]:
    ws = new_sheet(wb, "Findings")
    widths(ws, {"A": 6, "B": 96, "C": 24})
    page_title(ws, "Findings",
               "Eleven findings, each with the figures that produce it and the "
               "sheet where those figures can be checked. Every number here is "
               "read from evidence/analysis.json at build time; none is typed.", 3)
    t = a["totals"]
    dec = a["decomposition"]
    conc = a["concentration"]
    cl = a["clearance"]
    fh, sh = a["channel_shift"]["first_half"], a["channel_shift"]["second_half"]
    we = a["weekend_vs_weekday"]
    top_outlet = a["outlets"][0]
    top_cat = a["categories"][0]
    best, worst = a["best_month"], a["worst_month"]
    digital_move = sh["digital_share_pct"] - fh["digital_share_pct"]
    top10 = conc["top_10"]

    findings = [
        ("The year closed %.1f%% below where it opened, and the movement is "
         "volume, not price. Revenue went from %s in %s to %s in %s. Re-pricing "
         "the closing month's units at each product's opening price gives %s, "
         "so prices added %s while volume and mix removed %s — customers are "
         "paying more, not buying more, and the reported decline understates "
         "how much volume fell."
         % (abs(dec["total_growth"]) / dec["actual_revenue_first"] * 100,
            ngn0(dec["actual_revenue_first"]), dec["first_month"],
            ngn0(dec["actual_revenue_last"]), dec["last_month"],
            ngn0(dec["at_opening_prices_last"]), ngn0(dec["price_effect"]),
            ngn0(abs(dec["volume_and_mix_effect"]))),
         "Monthly trend, column H"),
        ("Gross margin for the period is %.2f%%, on revenue of %s and gross profit "
         "of %s across %s transactions. Margin is thin enough that a one-point "
         "movement is worth %s a year, which is the scale that makes the "
         "clearance finding below matter."
         % (t["margin_pct"], ngn0(t["revenue"]), ngn0(t["profit"]),
            "{:,}".format(t["transactions"]), ngn0(t["revenue"] / 100)),
         "KPIs"),
        ("Revenue is concentrated. The top ten of %d selling lines carry %.2f%% of "
         "revenue, led by %s (%s, %.2f%% of the total). The weakest line by gross "
         "profit, %s, made %s on %s of revenue."
         % (conc["products_sold"], conc["top_10_revenue_share_pct"],
            top10[0]["product"], ngn0(top10[0]["revenue"]),
            top10[0]["revenue_share_pct"],
            conc["bottom_5_by_profit"][0]["product"],
            ngn0(conc["bottom_5_by_profit"][0]["profit"]),
            ngn0(conc["bottom_5_by_profit"][0]["revenue"])),
         "Products"),
        ("%d lines were sold below cost, %s units in total, producing %s of "
         "revenue and a loss of %s. These are retained in every figure in this "
         "workbook rather than excluded: removing them would raise the reported "
         "margin and hide a real trading decision. The categories involved are %s."
         % (cl["lines"], "{:,}".format(cl["units"]), ngn0(cl["revenue"]),
            ngn0(cl["loss"]), ", ".join(cl["categories"])),
         "Data quality; Products"),
        ("%s is the strongest outlet at %s (%.2f%% of revenue, %.2f%% margin); %s "
         "is the weakest at %s (%.2f%% margin). The spread between the best and "
         "worst outlet margin is %.2f percentage points, which is wider than the "
         "spread in revenue share and therefore the more actionable of the two."
         % (top_outlet["location"], ngn0(top_outlet["revenue"]),
            top_outlet["revenue_share_pct"], top_outlet["margin_pct"],
            a["outlets"][-1]["location"], ngn0(a["outlets"][-1]["revenue"]),
            a["outlets"][-1]["margin_pct"],
            top_outlet["margin_pct"] - a["outlets"][-1]["margin_pct"]),
         "Location"),
        ("%s is the largest category at %s, %.2f%% of revenue and a %.2f%% margin. "
         "The highest-margin category is %s at %.2f%%, which is %.2f percentage "
         "points above the business average — it is where a promotional naira "
         "returns most profit."
         % (top_cat["category"], ngn0(top_cat["revenue"]),
            top_cat["revenue_share_pct"], top_cat["margin_pct"],
            max(a["categories"], key=lambda c: c["margin_pct"])["category"],
            max(c["margin_pct"] for c in a["categories"]),
            max(c["margin_pct"] for c in a["categories"]) - t["margin_pct"]),
         "Category"),
        ("Digital channels moved %.2f percentage points over the year, from %.2f%% "
         "of revenue in the first half to %.2f%% in the second. In naira terms the "
         "second half digital take was %s against %s in the first. The channel "
         "mix is shifting while total revenue trends down across the year, so "
         "the two effects are separate and should not be reported as one."
         % (digital_move, fh["digital_share_pct"], sh["digital_share_pct"],
            ngn0(sum(v["revenue"] for k, v in sh["by_channel"].items()
                     if k in ("Online", "WhatsApp", "Marketplace"))),
            ngn0(sum(v["revenue"] for k, v in fh["by_channel"].items()
                     if k in ("Online", "WhatsApp", "Marketplace")))),
         "Channel"),
        ("%s was the strongest month at %s and %s the weakest at %s, a ratio of "
         "%.2f to 1. The peak-to-trough spread is a stocking and staffing "
         "problem before it is a sales problem: the weakest month still traded, "
         "it just traded at %.0f%% of the best."
         % (dt.date.fromisoformat(best["month"] + "-01").strftime("%B %Y"),
            ngn0(best["revenue"]),
            dt.date.fromisoformat(worst["month"] + "-01").strftime("%B %Y"),
            ngn0(worst["revenue"]), best["revenue"] / worst["revenue"],
            worst["revenue"] / best["revenue"] * 100),
         "Monthly trend"),
        ("Weekend trading carries a different shape from weekday trading. The "
         "weekend averages %s per transaction against %s on weekdays, and "
         "weekend margin is %.2f%% against %.2f%%. Weekend baskets are %s, so the "
         "difference is in what is bought, not only in how much."
         % (ngn(we["weekend"]["avg_basket"]), ngn(we["weekday"]["avg_basket"]),
            we["weekend"]["margin_pct"], we["weekday"]["margin_pct"],
            "%.2f items against %.2f" % (we["weekend"]["avg_items"],
                                         we["weekday"]["avg_items"])),
         "Findings, weekday table below"),
        ("Average basket value is %s on %s items per transaction, across %s "
         "trading days and %.1f transactions per day. Basket value is the "
         "indicator most directly movable by merchandising, and it is the one the "
         "price-versus-volume split above shows is not currently being moved by "
         "volume."
         % (ngn(t["avg_basket"]), "%.2f" % t["avg_items"],
            "{:,}".format(t["sales_days"]), t["transactions_per_trading_day"]),
         "KPIs"),
        ("The extract itself was not clean, and the scale of that matters for how "
         "much trust the figures deserve. Of %s raw rows, %s were refused and "
         "%s individual values were repaired. Had the raw file been summed "
         "directly, revenue would have been overstated or understated by rows "
         "that do not describe a real sale, and %s distinct spellings of seven "
         "categories would have split every category total."
         % ("{:,}".format(s["raw_rows"]), "{:,}".format(s["rejected_rows"]),
            "{:,}".format(sum(s["repairs"].values())), s["vocabulary_before"]["category"]),
         "Data quality"),
    ]

    row = 4
    table_header(ws, row, ["#", "Finding", "Check it on"])
    row += 1
    for i, (text, where) in enumerate(findings):
        ws.cell(row=row, column=1, value=i + 1).font = BODY_B
        ws.cell(row=row, column=1).alignment = CENTER
        ws.cell(row=row, column=1).border = BOX
        c = ws.cell(row=row, column=2, value=text)
        c.font = BODY
        c.alignment = LEFT_TOP
        c.border = BOX
        w = ws.cell(row=row, column=3, value=where)
        w.font = Font(name=FONT, size=9, italic=True, color=MUTED)
        w.alignment = LEFT_TOP
        w.border = BOX
        if i % 2 == 1:
            for col in range(1, 4):
                ws.cell(row=row, column=col).fill = FILL_PALE
        ws.row_dimensions[row].height = max(34, 12.5 * (1 + len(text) // 95))
        row += 1

    row += 1
    row = prose(ws, row, "Weekday shape behind finding 9", 3, H1)
    table_header(ws, row, ["Day", "Revenue", "Share of revenue"])
    row += 1
    for i, d in enumerate(a["weekday"]):
        body_row(ws, row, [d["day"], d["revenue"], d["revenue_share_pct"] / 100],
                 [None, MONEY, PCT], band=(i % 2 == 1), bold_first=True)
        row += 1
    row = note(ws, row + 1, "These are values from the independent analysis rather "
                            "than SUMIFS, because the day-of-week key is not a "
                            "column on the transaction sheet — adding one purely "
                            "to make this table a formula would widen a 50,140-row "
                            "sheet for a single presentation table. The weekday "
                            "totals sum to the period revenue, and "
                            "tools/reconcile_workbook.py checks that.", 3)
    ws.print_area = "A1:C%d" % row
    ws.page_setup.orientation = "landscape"
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    return [(text, where) for text, where in findings]


def recommendations_sheet(wb: Workbook, a: dict, s: dict) -> None:
    ws = new_sheet(wb, "Recommendations")
    widths(ws, {"A": 6, "B": 34, "C": 74, "D": 22, "E": 18})
    page_title(ws, "Recommendations",
               "Each recommendation names the finding it follows from. None is "
               "written unless the data carries it, and the value column states "
               "only what the figures support — no uplift is assumed that the "
               "period does not already show.", 5)
    t = a["totals"]
    dec = a["decomposition"]
    conc = a["concentration"]
    cl = a["clearance"]
    fh, sh = a["channel_shift"]["first_half"], a["channel_shift"]["second_half"]
    best_cat = max(a["categories"], key=lambda c: c["margin_pct"])
    worst_outlet = a["outlets"][-1]
    top_outlet = a["outlets"][0]

    recs = [
        ("Stop reporting revenue movement without its price/volume split",
         "Finding 1 shows the year's revenue fell %.1f%%, and that the fall "
         "would have been larger without higher prices: prices added %s while "
         "volume and mix removed %s. A revenue number presented on its own "
         "tells the reader nothing about whether the business sold more. Report "
         "the two effects separately every month, using the opening-price "
         "baseline already computed on the Monthly trend sheet."
         % (abs(dec["total_growth"]) / dec["actual_revenue_first"] * 100,
            ngn0(dec["price_effect"]),
            ngn0(abs(dec["volume_and_mix_effect"]))),
         "Finding 1", "Reporting change"),
        ("Review the below-cost lines as a decision, not an error",
         "%d lines sold below cost for a loss of %s. Some clearance is correct — "
         "perishables and end-of-line stock should be cleared. But the loss is "
         "%.2f%% of period gross profit, which is large enough that it should be "
         "authorised against a stock-holding cost rather than absorbed silently. "
         "Recommend a per-category clearance budget and a report of actual against "
         "it." % (cl["lines"], ngn0(cl["loss"]), abs(cl["loss"]) / t["profit"] * 100),
         "Finding 4", "%s a year at stake" % ngn0(abs(cl["loss"]))),
        ("Move promotional weight toward the highest-margin category",
         "%s runs a %.2f%% margin against a business average of %.2f%%. A naira of "
         "promotion spent there returns %.2f kobo of gross profit against %.2f "
         "kobo on average. This does not mean discount it — it means it can carry "
         "a promotion that a low-margin category cannot."
         % (best_cat["category"], best_cat["margin_pct"], t["margin_pct"],
            best_cat["margin_pct"], t["margin_pct"]),
         "Finding 6", "Margin mix"),
        ("Close the outlet margin gap before chasing outlet revenue",
         "%s trades at %.2f%% margin against %s at %.2f%%. The revenue gap "
         "between them is a footprint question and moves slowly; the margin gap "
         "is %.2f percentage points and is a pricing, shrinkage and mix question "
         "that moves in a quarter. Start with a like-for-like category mix "
         "comparison between the two outlets."
         % (top_outlet["location"], top_outlet["margin_pct"],
            worst_outlet["location"], worst_outlet["margin_pct"],
            top_outlet["margin_pct"] - worst_outlet["margin_pct"]),
         "Finding 5",
         "%s a year if the weakest outlet reached the average"
         % ngn0(worst_outlet["revenue"] * (t["margin_pct"] - worst_outlet["margin_pct"]) / 100)),
        ("Protect the concentrated top ten",
         "The top ten of %d lines carry %.2f%% of revenue. That concentration is "
         "efficient and fragile in the same measure: a stock-out on the leading "
         "line costs more than a stock-out on any of the other %d. Recommend "
         "higher reorder points and a weekly availability check on those ten "
         "specifically, rather than a uniform stock policy across the range."
         % (conc["products_sold"], conc["top_10_revenue_share_pct"],
            conc["products_sold"] - 10),
         "Finding 3", "Availability risk"),
        ("Staff and stock to the monthly curve, not the annual average",
         "The strongest month traded %.2f times the weakest. An establishment "
         "sized to the average is short-handed in %s and overstocked in %s. The "
         "monthly figures are already on the Monthly trend sheet; the "
         "recommendation is to use them for the rota and the ordering calendar "
         "rather than for reporting only."
         % (a["best_month"]["revenue"] / a["worst_month"]["revenue"],
            dt.date.fromisoformat(a["best_month"]["month"] + "-01").strftime("%B"),
            dt.date.fromisoformat(a["worst_month"]["month"] + "-01").strftime("%B")),
         "Finding 8", "Working capital"),
        ("Fund the digital shift deliberately",
         "Digital channels moved %.2f percentage points of revenue share in six "
         "months. If that rate holds, the second-half run rate is the planning "
         "number, not the full-year average. Recommend the channel-level margin "
         "on the Channel sheet be reviewed before any further spend, because a "
         "channel can grow share while diluting margin and this workbook can show "
         "which is happening."
         % (sh["digital_share_pct"] - fh["digital_share_pct"]),
         "Finding 7", "Channel investment"),
        ("Raise basket value through the weekend pattern",
         "Weekend baskets average %s against %s on weekdays. The weekend shopper "
         "is already buying more per visit, so basket-building promotions land "
         "cheaper there than on a weekday. Recommend testing a weekend bundle in "
         "the two highest-margin categories before extending it."
         % (ngn(a["weekend_vs_weekday"]["weekend"]["avg_basket"]),
            ngn(a["weekend_vs_weekday"]["weekday"]["avg_basket"])),
         "Finding 9", "Basket value %s" % ngn(t["avg_basket"])),
        ("Put the cleaning rules in front of the next extract",
         "%s raw rows were refused and %s values repaired before this analysis "
         "could be trusted. That is work repeated on every extract unless the "
         "source is fixed. Recommend the outlet, category and channel spellings "
         "be constrained at the point of entry — a dropdown, not a free field — "
         "and the date format fixed at source. The rule list on the Data Quality "
         "sheet is the specification for that."
         % ("{:,}".format(s["rejected_rows"]), "{:,}".format(sum(s["repairs"].values()))),
         "Finding 11", "Analysis turnaround"),
        ("Re-run this workbook rather than re-typing it",
         "Every summary figure here is a live formula over the transaction sheet. "
         "Replacing that sheet with next period's cleaned file updates the whole "
         "book, including the charts, without re-keying a number. The three "
         "scripts that produce it are in tools/ and are the reproducible path."
         , "Methodology", "Repeatability"),
    ]

    row = 4
    table_header(ws, row, ["#", "Recommendation", "Why the data supports it",
                           "Follows from", "Scale"])
    row += 1
    for i, (title, why, follows, scale) in enumerate(recs):
        ws.cell(row=row, column=1, value=i + 1).font = BODY_B
        ws.cell(row=row, column=1).alignment = CENTER
        ws.cell(row=row, column=1).border = BOX
        c = ws.cell(row=row, column=2, value=title)
        c.font = BODY_B
        c.alignment = LEFT_TOP
        c.border = BOX
        w = ws.cell(row=row, column=3, value=why)
        w.font = BODY
        w.alignment = LEFT_TOP
        w.border = BOX
        f = ws.cell(row=row, column=4, value=follows)
        f.font = Font(name=FONT, size=9, color=MUTED)
        f.alignment = LEFT_TOP
        f.border = BOX
        s = ws.cell(row=row, column=5, value=scale)
        s.font = Font(name=FONT, size=9, bold=True, color=GOLD)
        s.alignment = LEFT_TOP
        s.border = BOX
        if i % 2 == 1:
            for col in range(1, 6):
                ws.cell(row=row, column=col).fill = FILL_PALE
        ws.row_dimensions[row].height = max(40, 12.5 * (1 + len(why) // 78))
        row += 1
    row = note(ws, row + 1, "The Scale column states only magnitudes the period "
                            "data already contains. Where a recommendation would "
                            "produce an uplift that the data cannot predict, the "
                            "column says what is at stake rather than what would "
                            "be gained.", 5)
    ws.print_area = "A1:E%d" % row
    ws.page_setup.orientation = "landscape"
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1


def dashboard(wb: Workbook, a: dict, last: int) -> None:
    ws = new_sheet(wb, "Dashboard", tab=GOLD)
    widths(ws, {"A": 3, "B": 22, "C": 22, "D": 22, "E": 22, "F": 22, "G": 22, "H": 3})
    ws.merge_cells("B2:G2")
    c = ws.cell(row=2, column=2, value="Savannah Mart — trading performance, "
                                       "%s to %s" % (a["meta"]["period_start"],
                                                     a["meta"]["period_end"]))
    c.font = Font(name=FONT, size=20, bold=True, color=INK)
    c.alignment = LEFT
    ws.row_dimensions[2].height = 30
    ws.merge_cells("B3:G3")
    sub = ws.cell(row=3, column=3 - 1, value="%s cleaned transactions across %d "
                                             "outlets, %d categories and %d "
                                             "channels. Every figure on this page "
                                             "is a formula over the Transactions "
                                             "sheet."
                  % ("{:,}".format(a["totals"]["transactions"]),
                     a["totals"]["distinct_outlets"], len(a["categories"]),
                     len(a["channels"])))
    sub.font = SUBTITLE
    sub.alignment = LEFT
    ws.row_dimensions[3].height = 18

    t = a["totals"]
    rev, prof, cost = rng(COL["revenue"], last), rng(COL["profit"], last), rng(COL["cost"], last)
    qty, tid = rng(COL["quantity"], last), rng(COL["transaction_id"], last)
    tiles = [
        ("Revenue", "=ROUND(SUM(%s),2)" % rev, MONEY0, INK),
        ("Gross profit", "=ROUND(SUM(%s),2)" % prof, MONEY0, INK),
        ("Gross margin", "=IF(SUM(%s)=0,0,SUM(%s)/SUM(%s))" % (rev, prof, rev), PCT, GOLD),
        ("Transactions", "=COUNTA(%s)" % tid, INT, INK),
        ("Units sold", "=SUM(%s)" % qty, INT, INK),
        ("Average basket", "=IF(COUNTA(%s)=0,0,SUM(%s)/COUNTA(%s))" % (tid, rev, tid),
         MONEY0, INK),
    ]
    row = 5
    for i, (label, formula, fmt, accent) in enumerate(tiles):
        col = 2 + i
        lc = ws.cell(row=row, column=col, value=label)
        lc.font = TILE_LABEL
        lc.alignment = LEFT
        lc.fill = FILL_PALE
        lc.border = Border(top=Side(style="thick", color=accent),
                           left=THIN, right=THIN)
        vc = ws.cell(row=row + 1, column=col, value=formula)
        vc.font = TILE_VALUE
        vc.number_format = fmt
        vc.alignment = LEFT
        vc.fill = FILL_PALE
        vc.border = Border(left=THIN, right=THIN, bottom=THIN)
    ws.row_dimensions[row].height = 16
    ws.row_dimensions[row + 1].height = 30

    row += 3
    ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=7)
    hl = ws.cell(row=row, column=2,
                 value="Revenue closed %.1f%% below where it opened: prices "
                       "added %s, volume and mix removed %s."
                 % (abs(a["decomposition"]["total_growth"])
                    / a["decomposition"]["actual_revenue_first"] * 100,
                    ngn0(a["decomposition"]["price_effect"]),
                    ngn0(abs(a["decomposition"]["volume_and_mix_effect"]))))
    hl.font = Font(name=FONT, size=12, bold=True, color=GOLD)
    hl.alignment = LEFT
    ws.row_dimensions[row].height = 22
    row += 2

    # Charts on the dashboard read the summary sheets, so a figure can only
    # appear here if it is already computed and reconciled somewhere else.
    monthly = wb["Monthly trend"]
    m_first = 5
    m_last = m_first + len(a["monthly"]) - 1
    line = LineChart()
    line.title = "Revenue by month"
    line.height, line.width = 7.6, 12.2
    line.y_axis.numFmt = '#,##0'
    line.add_data(Reference(monthly, min_col=2, max_col=2, min_row=m_first - 1, max_row=m_last),
                  titles_from_data=True)
    line.set_categories(Reference(monthly, min_col=1, min_row=m_first, max_row=m_last))
    line.series[0].graphicalProperties.line.solidFill = INK
    line.series[0].graphicalProperties.line.width = 28000
    line.legend = None
    ws.add_chart(line, "B%d" % row)

    cats = wb["Category"]
    c_first = 5
    c_last = c_first + len(a["categories"]) - 1
    bar = BarChart()
    bar.type = "bar"
    bar.title = "Revenue by category"
    bar.height, bar.width = 7.6, 12.2
    bar.add_data(Reference(cats, min_col=2, max_col=2, min_row=c_first - 1, max_row=c_last),
                 titles_from_data=True)
    bar.set_categories(Reference(cats, min_col=1, min_row=c_first, max_row=c_last))
    bar.series[0].graphicalProperties.solidFill = GOLD
    bar.legend = None
    ws.add_chart(bar, "E%d" % row)

    row += 19
    chans = wb["Channel"]
    ch_first = 5
    ch_last = ch_first + len(a["channels"]) - 1
    pie = PieChart()
    pie.title = "Share of revenue by channel"
    pie.height, pie.width = 7.6, 12.2
    pie.add_data(Reference(chans, min_col=2, max_col=2, min_row=ch_first - 1, max_row=ch_last),
                 titles_from_data=True)
    pie.set_categories(Reference(chans, min_col=1, min_row=ch_first, max_row=ch_last))
    pie.dataLabels = DataLabelList()
    pie.dataLabels.showPercent = True
    ws.add_chart(pie, "B%d" % row)

    locs = wb["Location"]
    l_first = 6
    l_last = l_first + len(a["outlets"]) - 1
    outlet = BarChart()
    outlet.type = "bar"
    outlet.title = "Revenue by outlet"
    outlet.height, outlet.width = 7.6, 12.2
    outlet.add_data(Reference(locs, min_col=2, max_col=2, min_row=l_first - 1, max_row=l_last),
                    titles_from_data=True)
    outlet.set_categories(Reference(locs, min_col=1, min_row=l_first, max_row=l_last))
    outlet.series[0].graphicalProperties.solidFill = INK
    outlet.legend = None
    ws.add_chart(outlet, "E%d" % row)

    row += 20
    ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=7)
    disc = ws.cell(row=row, column=2,
                   value="Independent project. The data is synthetic, generated for "
                         "this portfolio piece and described in full on the Read Me "
                         "and Methodology sheets. It does not report any real "
                         "business's trading, and no figure here should be read as "
                         "a real company's result.")
    disc.font = NOTE
    disc.alignment = LEFT_TOP
    ws.row_dimensions[row].height = 30
    ws.print_area = "A1:H%d" % (row + 1)
    ws.page_setup.orientation = "landscape"
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1


def read_me(wb: Workbook, a: dict, s: dict, rows: int) -> None:
    ws = new_sheet(wb, "Read me", tab=GOLD)
    widths(ws, {"A": 3, "B": 26, "C": 100, "D": 3})
    ws.merge_cells("B2:C2")
    c = ws.cell(row=2, column=2, value="Savannah Mart — business performance analysis")
    c.font = TITLE
    c.alignment = LEFT
    ws.row_dimensions[2].height = 28
    ws.merge_cells("B3:C3")
    sub = ws.cell(row=3, column=2,
                  value="Twelve months of transaction data, cleaned, reconciled and "
                        "analysed in one workbook.")
    sub.font = SUBTITLE
    sub.alignment = LEFT

    row = 5
    sections = [
        ("What this is",
         "A complete business data-analysis project built on a twelve-month "
         "transaction extract from a Nigerian retail business: %s cleaned "
         "transactions, %s of revenue, %s of gross profit, %d outlets, %d product "
         "categories and %d sales channels. It covers the whole workflow the brief "
         "asks for — raw inspection, quality assessment, missing values, "
         "duplicates, cleaning, transformation, KPI definition, exploratory "
         "analysis, revenue and profit, product and category, location, channel, "
         "time trends, findings and recommendations."
         % ("{:,}".format(a["totals"]["transactions"]), ngn0(a["totals"]["revenue"]),
            ngn0(a["totals"]["profit"]), a["totals"]["distinct_outlets"],
            len(a["categories"], ), len(a["channels"]))),
        ("Read this first: the data is synthetic",
         "Savannah Mart is a fictional retailer and this dataset was generated for "
         "a portfolio project by tools/make_dataset.py. No real business's trading "
         "appears in this workbook and no figure here describes a real company. "
         "The generation is disclosed because the brief requires it, and because a "
         "reader who assumed otherwise would draw conclusions about a market that "
         "the data was never measured from. What is genuine is the analysis: the "
         "cleaning rules, the reconciliation, the formulas and the checks are the "
         "work, and they are real."),
        ("How the sheets fit together",
         "Transactions holds every cleaned line, with revenue, cost, profit, "
         "margin and month as live formulas. Every summary sheet — Monthly trend, "
         "Category, Location, Channel, Products — is a SUMIFS or COUNTIFS over "
         "that sheet, so a summary cannot disagree with the data it summarises. "
         "KPIs defines each indicator and shows the workbook's own formula beside "
         "the figure an independent Python analysis produced. Dashboard reads the "
         "summary sheets, so nothing appears on it that is not already computed "
         "and reconciled elsewhere."),
        ("On pivot tables",
         "The brief asks for pivot tables or equivalent summaries where supported. "
         "This workbook was written with openpyxl, which cannot author a native "
         "PivotTable object, so the equivalent is delivered instead and named as "
         "such: the Category sheet carries a category-by-month SUMIFS matrix and "
         "the Channel sheet carries a first-half against second-half SUMIFS grid. "
         "Both recalculate with the data exactly as a pivot would. What they are "
         "not is a pivot cache, and the workbook does not claim one."),
        ("On Power BI",
         "No Power BI report accompanies this workbook. Power BI Desktop is not "
         "installed on the machine it was built on, and the brief is explicit that "
         "a Power BI deliverable must not be claimed unless it was actually "
         "produced and verified. The Excel workbook is the deliverable."),
        ("How the numbers were checked",
         "Three separate checks, each answering a different question. "
         "tools/verify_cleaning.py grades the cleaning pipeline against an answer "
         "key the generator wrote before injecting any defect, and which the "
         "pipeline never reads — 30 of 30 checks, including row-set equality, "
         "byte equality on all thirteen columns and totals equal to the key to the "
         "kobo. tools/analyse.py recomputes every grouping independently and "
         "refuses to write output unless each grouping sums back to the total. "
         "tools/reconcile_workbook.py recalculates this file in LibreOffice and "
         "compares every summary figure against that independent analysis, and "
         "checks that each chart's source range is the range its title claims."),
        ("Reproducing it",
         "python tools/make_dataset.py, then tools/clean_transactions.py, then "
         "tools/verify_cleaning.py, then tools/analyse.py, then "
         "tools/build_workbook.py, then tools/reconcile_workbook.py. The dataset "
         "generation is seeded, so it reproduces byte for byte. Screenshots come "
         "from tools/shots_workbook.py, which exports to PDF through LibreOffice "
         "and rasterises the pages, so an image in the case study is a page of "
         "this file rather than a mock-up."),
    ]
    for heading, text in sections:
        hc = ws.cell(row=row, column=2, value=heading)
        hc.font = H1
        hc.alignment = LEFT_TOP
        ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=3)
        ws.row_dimensions[row].height = 20
        row += 1
        tc = ws.cell(row=row, column=3, value=text)
        tc.font = BODY
        tc.alignment = LEFT_TOP
        ws.row_dimensions[row].height = max(30, 13 * (1 + len(text) // 105))
        row += 2

    row += 1
    hc = ws.cell(row=row, column=2, value="Sheet index")
    hc.font = H1
    ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=3)
    row += 1
    index = [
        ("Dashboard", "The executive page: six live KPI tiles and four charts."),
        ("KPIs", "Nineteen indicators, each defined and compared with the "
                 "independent analysis; the money and share ones compute live."),
        ("Transactions", "%s cleaned lines. Revenue, cost, profit, margin and "
                         "month are formulas; the last column carries the cleaned "
                         "revenue so the two can be compared row by row."
         % "{:,}".format(rows)),
        ("Monthly trend", "Twelve months of revenue, cost, profit, margin, units "
                          "and transactions, plus the opening-price baseline that "
                          "separates price movement from volume."),
        ("Category", "Seven categories ranked, with a category-by-month SUMIFS "
                     "matrix."),
        ("Location", "Five outlets and four cities computed independently from the "
                     "same rows."),
        ("Channel", "Whole-period channel performance and the first-half against "
                    "second-half shift, bounded by date in the formula."),
        ("Products", "All %d selling lines with a cumulative Pareto share, and the "
                     "five weakest by gross profit." % a["concentration"]["products_sold"]),
        ("Data quality", "Row accounting, every refusal reason, every repair kind, "
                         "the vocabulary before and after, and a live "
                         "reconciliation."),
        ("Data dictionary", "Every field: type, permitted values, provenance."),
        ("Methodology", "The fifteen workflow steps with what was done and where "
                        "the evidence is."),
        ("Findings", "Eleven findings, each with its figures and the sheet to check "
                     "them on."),
        ("Recommendations", "Ten recommendations, each naming the finding it "
                            "follows from."),
    ]
    table_header(ws, row, ["Sheet", "What it holds"], start=2)
    row += 1
    for i, (name, what) in enumerate(index):
        n = ws.cell(row=row, column=2, value=name)
        n.font = BODY_B
        n.alignment = LEFT_TOP
        n.border = BOX
        w = ws.cell(row=row, column=3, value=what)
        w.font = BODY
        w.alignment = LEFT_TOP
        w.border = BOX
        if i % 2 == 1:
            n.fill = FILL_PALE
            w.fill = FILL_PALE
        ws.row_dimensions[row].height = max(16, 13 * (1 + len(what) // 105))
        row += 1

    row += 1
    ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=3)
    foot = ws.cell(row=row, column=2,
                   value="Built %s from data/cleaned_transactions.csv (sha16 %s). "
                         "Analysis source sha16 %s."
                   % (dt.datetime.now(dt.timezone.utc).strftime("%Y-%m-%d %H:%MZ"),
                      s["output_sha16"], a["meta"]["source_sha16"]))
    foot.font = NOTE
    foot.alignment = LEFT_TOP
    ws.print_area = "A1:D%d" % (row + 1)
    ws.page_setup.orientation = "portrait"
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1


def main() -> int:
    for path in (CLEAN, ANALYSIS, STATS):
        if not os.path.exists(path):
            print("MISSING %s" % os.path.relpath(path, HERE), file=sys.stderr)
            if path == ANALYSIS:
                print("  run: python tools/analyse.py", file=sys.stderr)
            return 2
    rows, a, s = load()
    if len(rows) != a["totals"]["transactions"]:
        print("REFUSED: the cleaned file has %d rows but the analysis reports %d "
              "transactions. They must describe the same data."
              % (len(rows), a["totals"]["transactions"]), file=sys.stderr)
        return 3
    if a["meta"]["source_sha16"] != s["output_sha16"]:
        print("REFUSED: the analysis was computed from sha16 %s but the cleaner "
              "last wrote %s. Re-run tools/analyse.py."
              % (a["meta"]["source_sha16"], s["output_sha16"]), file=sys.stderr)
        return 4
    if a["decomposition"]["total_growth"] >= 0:
        print("REFUSED: the narrative on the Dashboard, Monthly trend, Findings "
              "and Recommendations sheets is written for a declining year; the "
              "analysis now shows growth. Re-word those sheets before building.",
              file=sys.stderr)
        return 5

    wb = Workbook()
    wb.remove(wb.active)
    wb.properties.title = "Savannah Mart — business performance analysis 2026"
    wb.properties.creator = "Independent portfolio project"
    wb.properties.description = ("Twelve months of synthetic Nigerian retail "
                                 "transaction data, cleaned, reconciled and "
                                 "analysed. See the Read me sheet.")
    wb.properties.subject = "Retail performance analysis"

    print("writing %s transaction rows..." % "{:,}".format(len(rows)))
    last = build_transactions(wb, rows)
    build_kpis(wb, a, last)
    monthly_sheet(wb, a, last)
    category_sheet(wb, a, last)
    location_sheet(wb, a, last)
    channel_sheet(wb, a, last)
    product_sheet(wb, a, last)
    quality_sheet(wb, a, s, last, len(rows))
    dictionary_sheet(wb, a, s)
    methodology_sheet(wb, s, a)
    findings_sheet(wb, a, s)
    recommendations_sheet(wb, a, s)
    dashboard(wb, a, last)
    read_me(wb, a, s, len(rows))

    # Page setup for the summary sheets, so the workbook can be printed or
    # exported to PDF without a reader having to fight the pagination. The
    # Transactions sheet sets its own print area: it must stop after fifty rows
    # or exporting this workbook produces a thousand pages of line items.
    for ws in wb.worksheets:
        if ws.title == DATA_SHEET:
            continue
        ws.page_setup.orientation = "landscape"
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 1 if ws.title in ("Dashboard", "Channel", "Location") else 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.print_area = ws.calculate_dimension()

    # Read me first, then the working order a reader would take.
    order = ["Read me", "Dashboard", "KPIs", "Monthly trend", "Category", "Location",
             "Channel", "Products", "Data quality", "Data dictionary", "Methodology",
             "Findings", "Recommendations", DATA_SHEET]
    wb._sheets = [wb[name] for name in order]
    wb.active = 1

    os.makedirs(OUTDIR, exist_ok=True)
    wb.save(OUT)
    size = os.path.getsize(OUT)
    print("wrote %s" % os.path.relpath(OUT, HERE))
    print("  %s bytes, %d sheets, %s data rows, last row %d"
          % ("{:,}".format(size), len(wb.sheetnames), "{:,}".format(len(rows)), last))
    print("  sheets: %s" % ", ".join(wb.sheetnames))
    return 0


if __name__ == "__main__":
    sys.exit(main())
