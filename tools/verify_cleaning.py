#!/usr/bin/env python3
"""Grade the cleaning pipeline against the ground truth it was not allowed to read.

`tools/clean_transactions.py` works from the raw extract and the outlet register
only. This script works from `evidence/oracle_clean.csv` — the uncorrupted table
the generator kept — and from `evidence/defect-ledger.json`, which names the rows
behind every injected defect. Comparing the two is what turns the cleaning log
from a claim into a measurement.

    python tools/verify_cleaning.py

Writes evidence/cleaning-verification.md and exits non-zero if any check fails.
"""

from __future__ import annotations

import csv
import datetime as dt
import json
import os
import re
import sys

HERE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
RAW = os.path.join(HERE, "data", "raw_transactions.csv")
CLEAN = os.path.join(HERE, "data", "cleaned_transactions.csv")
REJECTED = os.path.join(HERE, "evidence", "rejected_rows.csv")
ORACLE = os.path.join(HERE, "evidence", "oracle_clean.csv")
LEDGER = os.path.join(HERE, "evidence", "defect-ledger.json")
OUT = os.path.join(HERE, "evidence", "cleaning-verification.md")

PERIOD_START = dt.date(2025, 12, 1)
PERIOD_END = dt.date(2026, 11, 30)
ID_RE = re.compile(r"^TXN-\d{5}$")
TOLERANCE = 0.005

COLUMNS = [
    "transaction_id", "transaction_date", "product", "category", "quantity",
    "unit_price", "unit_cost", "revenue", "cost", "profit", "location", "city",
    "channel",
]
CATEGORIES = {"Baby & Child", "Beverages", "Groceries", "Home & Electrical",
              "Household Care", "Personal Care", "Staples"}
OUTLETS = {
    "Savannah Mart Ikeja Galleria": "Lagos",
    "Savannah Mart Lekki Phase 1": "Lagos",
    "Savannah Mart Wuse 2": "Abuja",
    "Savannah Mart GRA Port Harcourt": "Port Harcourt",
    "Savannah Mart Ring Road Ibadan": "Ibadan",
}
CHANNELS = {"In-store", "Online", "WhatsApp", "Phone delivery", "Marketplace"}

results: list[tuple[str, bool, str]] = []


def check(name: str, ok: bool, detail: str) -> bool:
    results.append((name, bool(ok), detail))
    print(f"{'PASS' if ok else 'FAIL'} | {name} | {detail}")
    return bool(ok)


def read_csv(path: str) -> list[dict]:
    with open(path, newline="", encoding="utf-8") as fh:
        return [dict(r) for r in csv.DictReader(fh)]


def main() -> int:
    for path in (RAW, CLEAN, REJECTED, ORACLE, LEDGER):
        if not os.path.exists(path):
            print(f"REFUSED: {path} does not exist", file=sys.stderr)
            return 2

    raw = read_csv(RAW)
    cleaned = read_csv(CLEAN)
    rejected = read_csv(REJECTED)
    oracle = read_csv(ORACLE)
    ledger = json.load(open(LEDGER, encoding="utf-8"))
    summary = ledger.pop("_summary")

    # ---- 1. the ledger describes the raw file that is actually on disk --------
    check("A1 raw row count matches the ledger",
          len(raw) == summary["raw_rows"],
          f"{len(raw):,} rows read, ledger says {summary['raw_rows']:,}")
    check("A2 oracle row count matches the ledger",
          len(oracle) == summary["oracle_rows"],
          f"{len(oracle):,} rows read, ledger says {summary['oracle_rows']:,}")

    defects = {k: v for k, v in ledger.items() if v.get("defect", True)}
    injected_ids = {tid for v in defects.values() for tid in v["transaction_ids"]}
    ledger_instances = sum(v["rows"] for v in defects.values())
    check("A3 the ledger names a distinct row per injected defect instance",
          len(injected_ids) == ledger_instances == summary["instances"],
          f"{len(injected_ids):,} distinct transaction IDs across {ledger_instances:,} "
          f"instances in {len(defects)} defect classes")

    clearance_ids = ledger["clearance_loss"]["transaction_ids"]
    check("A4 clearance lines are marked as trading rather than defects, and held out of the "
          "defect pool",
          ledger["clearance_loss"]["defect"] is False
          and not (set(clearance_ids) & injected_ids),
          f"{len(clearance_ids)} lines, {len(set(clearance_ids) & injected_ids)} of which "
          f"also carry an injected defect")

    # the raw file must still be dirty, or the cleaning story is about nothing
    raw_categories = {r["category"].strip() for r in raw if r["category"].strip()}
    raw_locations = {r["location"].strip() for r in raw if r["location"].strip()}
    raw_channels = {r["channel"].strip() for r in raw if r["channel"].strip()}
    raw_text_dates = sum(1 for r in raw
                         if r["transaction_date"].strip()
                         and not re.fullmatch(r"\d{4}-\d{2}-\d{2}", r["transaction_date"].strip()))
    check("A5 the raw extract really does carry the defects the ledger claims",
          len(raw_categories) > len(CATEGORIES) and len(raw_locations) > len(OUTLETS)
          and len(raw_channels) > len(CHANNELS) and raw_text_dates > 0,
          f"{len(raw_categories)} category spellings, {len(raw_locations)} outlet spellings, "
          f"{len(raw_channels)} channel spellings, {raw_text_dates} non-ISO dates")

    # ---- 2. the surviving row set is exactly the predicted one ----------------
    fatal_ids = {tid for v in defects.values() if v["fatal"] for tid in v["transaction_ids"]}
    expected_ids = {r["transaction_id"] for r in oracle} - fatal_ids
    cleaned_ids = [r["transaction_id"] for r in cleaned]
    cleaned_id_set = set(cleaned_ids)

    check("B1 cleaned row count equals oracle minus the fatally defective rows",
          len(cleaned) == len(expected_ids),
          f"{len(cleaned):,} cleaned vs {len(oracle):,} oracle - {len(fatal_ids)} fatal "
          f"= {len(expected_ids):,}")
    missing = sorted(expected_ids - cleaned_id_set)
    extra = sorted(cleaned_id_set - expected_ids)
    check("B2 no row was dropped that should have survived",
          not missing, f"{len(missing)} unexpected absences" +
          (f", e.g. {missing[:5]}" if missing else ""))
    check("B3 no row survived that should have been dropped",
          not extra, f"{len(extra)} unexpected presences" +
          (f", e.g. {extra[:5]}" if extra else ""))
    check("B4 transaction IDs are unique in the cleaned file",
          len(cleaned_ids) == len(cleaned_id_set),
          f"{len(cleaned_ids):,} rows, {len(cleaned_id_set):,} distinct IDs")

    # ---- 3. every surviving value equals the ground truth ---------------------
    oracle_by_id = {r["transaction_id"]: r for r in oracle}
    field_mismatch: dict[str, int] = {}
    examples: list[str] = []
    for row in cleaned:
        truth = oracle_by_id.get(row["transaction_id"])
        if truth is None:
            continue
        for column in COLUMNS:
            if str(row[column]).strip() != str(truth[column]).strip():
                field_mismatch[column] = field_mismatch.get(column, 0) + 1
                if len(examples) < 5:
                    examples.append(f"{row['transaction_id']}.{column}: "
                                    f"cleaned '{row[column]}' vs oracle '{truth[column]}'")
    check("C1 every cleaned field equals the ground-truth value byte for byte",
          not field_mismatch,
          f"{sum(field_mismatch.values())} mismatches across {len(COLUMNS)} columns"
          + (f" in {sorted(field_mismatch)}" if field_mismatch else "")
          + ("; e.g. " + "; ".join(examples) if examples else ""))

    # ---- 4. the repaired columns are internally consistent --------------------
    bad_revenue = bad_cost = bad_profit = 0
    for row in cleaned:
        qty = int(row["quantity"])
        price = float(row["unit_price"])
        cost_unit = float(row["unit_cost"])
        revenue = float(row["revenue"])
        cost = float(row["cost"])
        profit = float(row["profit"])
        if abs(revenue - round(qty * price, 2)) > TOLERANCE:
            bad_revenue += 1
        if abs(cost - round(qty * cost_unit, 2)) > TOLERANCE:
            bad_cost += 1
        if abs(profit - round(revenue - cost, 2)) > TOLERANCE:
            bad_profit += 1
    check("D1 revenue equals quantity x unit price on every row",
          bad_revenue == 0, f"{bad_revenue} of {len(cleaned):,} rows disagree")
    check("D2 cost equals quantity x unit cost on every row",
          bad_cost == 0, f"{bad_cost} of {len(cleaned):,} rows disagree")
    check("D3 profit equals revenue less cost on every row",
          bad_profit == 0, f"{bad_profit} of {len(cleaned):,} rows disagree")

    inconsistent = ledger["revenue_inconsistent"]["rows"] + ledger["profit_inconsistent"]["rows"]
    check("D4 the rows whose money was stale were repaired, not dropped",
          all(tid in cleaned_id_set
              for tid in ledger["revenue_inconsistent"]["transaction_ids"]
              + ledger["profit_inconsistent"]["transaction_ids"]),
          f"{inconsistent} rows carried a revenue or profit that disagreed with its inputs")

    # ---- 5. vocabulary, dates and identifiers are canonical -------------------
    cats = {r["category"] for r in cleaned}
    outs = {r["location"] for r in cleaned}
    chans = {r["channel"] for r in cleaned}
    cities = {r["city"] for r in cleaned}
    check("E1 every category is in the controlled vocabulary",
          cats <= CATEGORIES, f"{len(cats)} distinct: {sorted(cats - CATEGORIES) or 'all canonical'}")
    check("E2 every outlet is in the register",
          outs <= set(OUTLETS), f"{len(outs)} distinct: {sorted(outs - set(OUTLETS)) or 'all canonical'}")
    check("E3 every channel is in the controlled vocabulary",
          chans <= CHANNELS, f"{len(chans)} distinct: {sorted(chans - CHANNELS) or 'all canonical'}")
    bad_city = [r["transaction_id"] for r in cleaned if OUTLETS.get(r["location"]) != r["city"]]
    check("E4 city agrees with the outlet register on every row",
          not bad_city, f"{len(bad_city)} rows disagree, {len(cities)} distinct cities")

    bad_date = []
    out_of_period = []
    for row in cleaned:
        try:
            day = dt.date.fromisoformat(row["transaction_date"])
        except ValueError:
            bad_date.append(row["transaction_id"])
            continue
        if day < PERIOD_START or day > PERIOD_END:
            out_of_period.append(row["transaction_id"])
    check("E5 every date is ISO-8601 and inside the period",
          not bad_date and not out_of_period,
          f"{len(bad_date)} unparseable, {len(out_of_period)} outside "
          f"{PERIOD_START}..{PERIOD_END}")

    bad_id = [r["transaction_id"] for r in cleaned if not ID_RE.match(r["transaction_id"])]
    check("E6 every transaction ID has the canonical shape",
          not bad_id, f"{len(bad_id)} malformed" + (f", e.g. {bad_id[:5]}" if bad_id else ""))

    bad_numbers = [r["transaction_id"] for r in cleaned
                   if int(r["quantity"]) < 1 or float(r["unit_price"]) <= 0
                   or float(r["unit_cost"]) <= 0]
    check("E7 quantity is a positive whole number and both prices are positive",
          not bad_numbers, f"{len(bad_numbers)} rows violate it")

    # ---- 6. what cleaning refused to touch ------------------------------------
    retained = [r for r in cleaned if r["transaction_id"] in set(clearance_ids)]
    check("F1 every loss-making clearance line was retained",
          len(retained) == len(clearance_ids),
          f"{len(retained)} of {len(clearance_ids)} present")
    check("F2 those lines really are below cost, so the retention is observable",
          all(float(r["profit"]) < 0 for r in retained),
          f"{sum(1 for r in retained if float(r['profit']) < 0)} of {len(retained)} have negative profit")

    reasons = {}
    for row in rejected:
        reasons[row["reject_reason"]] = reasons.get(row["reject_reason"], 0) + 1
    check("F3 every rejected row carries a reason",
          all(row.get("reject_reason") for row in rejected),
          f"{len(rejected):,} rejected rows across {len(reasons)} reasons")
    check("F4 raw rows reconcile with cleaned plus rejected",
          len(raw) == len(cleaned) + len(rejected),
          f"{len(raw):,} = {len(cleaned):,} + {len(rejected):,} -> "
          f"{'OK' if len(raw) == len(cleaned) + len(rejected) else 'MISMATCH'}")

    dupe_ids = {r["transaction_id"] for r in rejected if r["reject_reason"] == "duplicate_row"}
    non_dupe_rejected = {r["transaction_id"] for r in rejected
                         if r["reject_reason"] != "duplicate_row"}
    check("F5 a rejected row never also appears in the cleaned file",
          not (non_dupe_rejected & cleaned_id_set),
          f"{len(non_dupe_rejected & cleaned_id_set)} overlaps "
          f"(the {len(dupe_ids)} duplicate collapses are excluded: their twin survives)")

    dropped_expected = summary["rows_expected_dropped"]
    check("F6 the number of rows refused for a fatal defect equals the ledger's prediction",
          len(non_dupe_rejected) == dropped_expected,
          f"{len(non_dupe_rejected)} refused vs {dropped_expected} predicted")

    # ---- 7. totals, so the workbook has an independent figure to match --------
    revenue = round(sum(float(r["revenue"]) for r in cleaned), 2)
    cost = round(sum(float(r["cost"]) for r in cleaned), 2)
    profit = round(sum(float(r["profit"]) for r in cleaned), 2)
    oracle_kept = [r for r in oracle if r["transaction_id"] in cleaned_id_set]
    oracle_revenue = round(sum(float(r["revenue"]) for r in oracle_kept), 2)
    oracle_profit = round(sum(float(r["profit"]) for r in oracle_kept), 2)
    check("G1 total revenue equals the ground truth summed over the same rows",
          abs(revenue - oracle_revenue) <= 0.01,
          f"cleaned NGN {revenue:,.2f} vs oracle NGN {oracle_revenue:,.2f}")
    check("G2 total profit equals the ground truth summed over the same rows",
          abs(profit - oracle_profit) <= 0.01,
          f"cleaned NGN {profit:,.2f} vs oracle NGN {oracle_profit:,.2f}")
    check("G3 revenue less cost equals profit in total",
          abs((revenue - cost) - profit) <= 0.01,
          f"NGN {revenue:,.2f} - NGN {cost:,.2f} = NGN {revenue - cost:,.2f} vs NGN {profit:,.2f}")

    passed = sum(1 for _n, ok, _d in results if ok)
    failed = len(results) - passed

    lines = ["# Cleaning verification", ""]
    lines.append(f"`tools/verify_cleaning.py` compared `data/cleaned_transactions.csv` "
                 f"({len(cleaned):,} rows) against `evidence/oracle_clean.csv` "
                 f"({len(oracle):,} rows) and `evidence/defect-ledger.json` "
                 f"({summary['classes']} defect classes, {summary['instances']:,} instances).")
    lines.append("")
    lines.append("The cleaner never reads the oracle, so agreement between the two is evidence")
    lines.append("about the cleaner rather than a restatement of its own assumptions.")
    lines.append("")
    lines.append(f"**{passed} of {len(results)} checks PASS, {failed} FAIL.**")
    lines.append("")
    lines.append("| # | check | verdict | measured |")
    lines.append("| --- | --- | --- | --- |")
    for i, (name, ok, detail) in enumerate(results, start=1):
        lines.append(f"| {i} | {name} | {'PASS' if ok else '**FAIL**'} | {detail} |")
    lines.append("")
    lines.append("## Figures the workbook is graded against")
    lines.append("")
    lines.append("```")
    lines.append(f"cleaned rows      {len(cleaned):>14,}")
    lines.append(f"total revenue     NGN {revenue:>14,.2f}")
    lines.append(f"total cost        NGN {cost:>14,.2f}")
    lines.append(f"total profit      NGN {profit:>14,.2f}")
    lines.append(f"margin            {profit / revenue * 100:>17.2f}%")
    lines.append(f"average basket    NGN {revenue / len(cleaned):>14,.2f}")
    lines.append("```")
    lines.append("")
    lines.append("These are the independent oracles. `tools/reconcile_workbook.py` recalculates")
    lines.append("the workbook in LibreOffice and requires its own figures to equal them.")
    lines.append("")

    with open(OUT, "w", newline="\n", encoding="utf-8") as fh:
        fh.write("\n".join(lines))

    print(f"SCORE {passed}/{len(results)}  FAILURES {failed}")
    print(f"log: {os.path.relpath(OUT, HERE)}")
    return 0 if failed == 0 else 1


if __name__ == "__main__":
    sys.exit(main())
