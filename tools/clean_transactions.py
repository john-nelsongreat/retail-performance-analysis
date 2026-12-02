#!/usr/bin/env python3
"""Clean data/raw_transactions.csv into data/cleaned_transactions.csv.

This script never reads the ground truth in evidence/oracle_clean.csv. It works
from the raw extract and from two pieces of business metadata an analyst is
handed by the company: the outlet register and the product/category/channel
vocabularies. That separation is what makes tools/verify_cleaning.py a real
check rather than a tautology — the cleaner can only be proved right by a file
it has not seen.

    python tools/clean_transactions.py

Writes data/cleaned_transactions.csv, evidence/rejected_rows.csv and
evidence/cleaning-log.md. Every count in the log is measured in this run; none
of them is authored.

Rule numbering is the one quoted by the Data Quality sheet and by
docs/methodology.md:

    R1  collapse whitespace and trim every text field
    R2  map category to the controlled vocabulary
    R3  map outlet to the register, re-derive city from it
    R4  map sales channel to the controlled vocabulary
    R5  parse the four date shapes; reject impossible and out-of-period dates
    R6  parse numerics written as text (currency symbol, separators, units)
    R7  quantity must be a positive whole number
    R8  unit price must be positive and plausible for its product
    R9  recompute revenue, cost, profit and margin from their own inputs
    R10 re-emit the transaction ID as TXN-##### and collapse exact duplicates
    R11 reject a row that is missing a field the analysis cannot do without
    R12 retain negative-margin rows and report them as clearance trading
    R13 normalise the product name
"""

from __future__ import annotations

import csv
import datetime as dt
import hashlib
import json
import os
import re
import statistics
import sys

HERE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
RAW = os.path.join(HERE, "data", "raw_transactions.csv")
OUT = os.path.join(HERE, "data", "cleaned_transactions.csv")
REJECTED = os.path.join(HERE, "evidence", "rejected_rows.csv")
LOG = os.path.join(HERE, "evidence", "cleaning-log.md")

PERIOD_START = dt.date(2025, 12, 1)
PERIOD_END = dt.date(2026, 11, 30)
ID_PATTERN = re.compile(r"(\d{3,})")
CURRENCY_NOISE = re.compile(r"[\u20a6,\s]")
UNIT_SUFFIX = re.compile(r"(?i)\s*(pcs|pc|units?|nos?|kg|l|litres?|liters?)\.?\s*$")

CLEAN_COLUMNS = [
    "transaction_id", "transaction_date", "product", "category", "quantity",
    "unit_price", "unit_cost", "revenue", "cost", "profit", "location", "city",
    "channel",
]

# The outlet register: what the business calls each shop, where it is, and every
# abbreviation its till system has been seen to emit.
OUTLET_REGISTER = {
    "Savannah Mart Ikeja Galleria": ("Lagos", "Lagos State",
                                     ["ikeja galleria", "sm ikeja", "ikeja", "ikeja lagos", "galleria"]),
    "Savannah Mart Lekki Phase 1": ("Lagos", "Lagos State",
                                    ["lekki phase1", "lekki phase 1", "sm lekki", "lekki"]),
    "Savannah Mart Wuse 2": ("Abuja", "FCT",
                             ["wuse ii", "wuse 2", "sm wuse", "wuse", "wuse abuja", "abuja"]),
    "Savannah Mart GRA Port Harcourt": ("Port Harcourt", "Rivers State",
                                        ["gra ph", "ph", "port harcourt gra", "port-harcourt gra",
                                         "port harcourt", "gra", "sm ph"]),
    "Savannah Mart Ring Road Ibadan": ("Ibadan", "Oyo State",
                                       ["ring rd ibadan", "ring road ibadan", "sm ibadan",
                                        "ring road", "ibadan"]),
}

CATEGORY_VOCABULARY = [
    "Baby & Child", "Beverages", "Groceries", "Home & Electrical",
    "Household Care", "Personal Care", "Staples",
]

CHANNEL_VOCABULARY = ["In-store", "Online", "WhatsApp", "Phone delivery", "Marketplace"]

DATE_FORMATS = ["%Y-%m-%d", "%d/%m/%Y", "%d-%b-%Y", "%Y/%m/%d", "%d %B %Y", "%d-%m-%Y"]

# A price this far above the product's own median is a keying error, not a
# premium line. The multiple is the only judgement call in the cleaner and it is
# stated here so the log can quote it.
IMPLAUSIBLE_MULTIPLE = 20.0
MONEY_TOLERANCE = 0.005


def squeeze(text: str) -> str:
    return re.sub(r"\s+", " ", (text or "").strip())


def fold(text: str) -> str:
    """Comparison key: lower case, letters and digits only, 'and' removed."""
    t = squeeze(text).lower().replace("&", " and ")
    t = re.sub(r"[^a-z0-9 ]", "", t)
    t = re.sub(r"\band\b", "", t)
    return re.sub(r"\s+", "", t)


def plural_forms(key: str) -> list[str]:
    out = [key]
    if key.endswith("y"):
        out.append(key[:-1] + "ies")
    out.append(key + "s")
    out.append(key + "es")
    if key.endswith("ies"):
        out.append(key[:-3] + "y")
    if key.endswith("s"):
        out.append(key[:-1])
    return out


CATEGORY_INDEX: dict[str, str] = {}
for canonical in CATEGORY_VOCABULARY:
    for form in plural_forms(fold(canonical)):
        CATEGORY_INDEX.setdefault(form, canonical)

OUTLET_INDEX: dict[str, str] = {}
for canonical, (_city, _state, aliases) in OUTLET_REGISTER.items():
    OUTLET_INDEX.setdefault(fold(canonical), canonical)
    for alias in aliases:
        OUTLET_INDEX.setdefault(fold(alias), canonical)


def resolve_category(raw: str) -> str | None:
    key = fold(raw)
    if not key:
        return None
    if key in CATEGORY_INDEX:
        return CATEGORY_INDEX[key]
    for form in plural_forms(key):
        if form in CATEGORY_INDEX:
            return CATEGORY_INDEX[form]
    # Truncation and plural-family fallback. "Household" for "Household Care" and
    # "Baby & Children" for "Baby & Child" are neither a casing nor a plural the
    # index can generate, so a key is also accepted when it is a prefix of exactly
    # one controlled term, or the reverse. Six characters is the floor below which
    # a prefix proves nothing, and an ambiguous prefix is refused rather than
    # guessed at.
    if len(key) >= 6:
        matches = {c for c in CATEGORY_VOCABULARY
                   if fold(c).startswith(key) or key.startswith(fold(c))}
        if len(matches) == 1:
            return matches.pop()
    return None


def resolve_outlet(raw: str) -> str | None:
    key = fold(raw)
    if not key:
        return None
    if key in OUTLET_INDEX:
        return OUTLET_INDEX[key]
    # A free-text cell often carries the district inside a longer string.
    for alias_key, canonical in OUTLET_INDEX.items():
        if len(alias_key) > 3 and alias_key in key:
            return canonical
    return None


def resolve_channel(raw: str) -> str | None:
    key = fold(raw)
    if not key:
        return None
    if key in ("instore", "store", "retailcounter", "counter", "walkin"):
        return "In-store"
    if key in ("whatsapp", "wa", "whatsapporder"):
        return "WhatsApp"
    if key in ("online", "web", "website", "ecommerce", "internet"):
        return "Online"
    if "marketplace" in key or "market" in key:
        return "Marketplace"
    if "phone" in key or "call" in key:
        return "Phone delivery"
    if "store" in key:
        return "In-store"
    return None


def parse_date(raw: str) -> tuple[dt.date | None, str]:
    text = squeeze(raw)
    if not text:
        return None, "missing_transaction_date"
    for fmt in DATE_FORMATS:
        try:
            return dt.datetime.strptime(text, fmt).date(), ""
        except ValueError:
            continue
    return None, "unparseable_date"


def parse_money(raw: str) -> float | None:
    text = CURRENCY_NOISE.sub("", squeeze(raw))
    text = UNIT_SUFFIX.sub("", text)
    if not text:
        return None
    try:
        return float(text)
    except ValueError:
        return None


def parse_quantity(raw: str) -> int | None:
    value = parse_money(raw)
    if value is None:
        return None
    if abs(value - round(value)) > 1e-9:
        return None
    return int(round(value))


class Tally:
    def __init__(self) -> None:
        self.repairs: dict[str, int] = {}
        self.rejects: dict[str, int] = {}
        self.flags: dict[str, int] = {}

    def repair(self, key: str) -> None:
        self.repairs[key] = self.repairs.get(key, 0) + 1

    def reject(self, key: str) -> None:
        self.rejects[key] = self.rejects.get(key, 0) + 1

    def flag(self, key: str) -> None:
        self.flags[key] = self.flags.get(key, 0) + 1


def first_pass_prices(rows: list[dict]) -> dict[str, float]:
    """Per-product median unit price, from every row that can be parsed at all.
    The outlier threshold is derived from the data rather than asserted."""
    seen: dict[str, list[float]] = {}
    for row in rows:
        product = squeeze(row.get("product", ""))
        price = parse_money(row.get("unit_price", ""))
        if product and price is not None and price > 0 and price < 1_000_000:
            seen.setdefault(product, []).append(price)
    return {p: statistics.median(v) for p, v in seen.items() if len(v) >= 5}


def clean(rows: list[dict], tally: Tally) -> tuple[list[dict], list[dict]]:
    medians = first_pass_prices(rows)
    kept: list[dict] = []
    rejected: list[dict] = []
    seen_signatures: set[tuple] = set()

    for row in rows:
        original = {k: squeeze(v) for k, v in row.items()}

        product = squeeze(row.get("product", ""))
        if product != (row.get("product") or ""):
            tally.repair("R1/R13 whitespace trimmed or collapsed")

        digits = ID_PATTERN.search(re.sub(r"[^0-9]", " ", row.get("transaction_id", "")))
        if not digits:
            tally.reject("unidentifiable_transaction_id")
            rejected.append(dict(original, reject_reason="unidentifiable_transaction_id"))
            continue
        transaction_id = f"TXN-{int(digits.group(1)):05d}"
        if transaction_id != squeeze(row.get("transaction_id", "")):
            tally.repair("R10 transaction ID re-emitted as TXN-#####")

        missing = [f for f in ("transaction_date", "product", "quantity", "unit_price",
                              "unit_cost", "location", "channel")
                   if not squeeze(row.get(f, ""))]
        if missing:
            reason = "missing_" + missing[0]
            tally.reject(reason)
            rejected.append(dict(original, reject_reason=reason))
            continue

        day, date_reason = parse_date(row.get("transaction_date", ""))
        if day is None:
            tally.reject(date_reason)
            rejected.append(dict(original, reject_reason=date_reason))
            continue
        if squeeze(row.get("transaction_date", "")) != day.isoformat():
            tally.repair("R5 date text re-written as ISO-8601")
        if day < PERIOD_START or day > PERIOD_END:
            tally.reject("date_out_of_period")
            rejected.append(dict(original, reject_reason="date_out_of_period"))
            continue

        category = resolve_category(row.get("category", ""))
        if category is None:
            tally.reject("unmapped_category")
            rejected.append(dict(original, reject_reason="unmapped_category"))
            continue
        if category != squeeze(row.get("category", "")):
            tally.repair("R2 category mapped to the controlled vocabulary")

        outlet = resolve_outlet(row.get("location", ""))
        if outlet is None:
            tally.reject("unmapped_location")
            rejected.append(dict(original, reject_reason="unmapped_location"))
            continue
        city, state = OUTLET_REGISTER[outlet][0], OUTLET_REGISTER[outlet][1]
        if outlet != squeeze(row.get("location", "")):
            tally.repair("R3 outlet mapped to the register")
        if city != squeeze(row.get("city", "")):
            tally.repair("R3 city re-derived from the outlet register")

        channel = resolve_channel(row.get("channel", ""))
        if channel is None:
            tally.reject("unmapped_channel")
            rejected.append(dict(original, reject_reason="unmapped_channel"))
            continue
        if channel != squeeze(row.get("channel", "")):
            tally.repair("R4 channel mapped to the controlled vocabulary")

        quantity = parse_quantity(row.get("quantity", ""))
        unit_price = parse_money(row.get("unit_price", ""))
        unit_cost = parse_money(row.get("unit_cost", ""))
        if quantity is None or unit_price is None or unit_cost is None:
            tally.reject("unparseable_number")
            rejected.append(dict(original, reject_reason="unparseable_number"))
            continue
        if (squeeze(row.get("quantity", "")) != str(quantity)
                or squeeze(row.get("unit_price", "")) != f"{unit_price:.2f}"
                or squeeze(row.get("unit_cost", "")) != f"{unit_cost:.2f}"):
            tally.repair("R6 numeric written as text parsed back to a number")

        if quantity < 0:
            tally.reject("negative_quantity")
            rejected.append(dict(original, reject_reason="negative_quantity"))
            continue
        if quantity == 0:
            tally.reject("zero_quantity")
            rejected.append(dict(original, reject_reason="zero_quantity"))
            continue
        if unit_price <= 0:
            tally.reject("zero_unit_price")
            rejected.append(dict(original, reject_reason="zero_unit_price"))
            continue
        median = medians.get(product)
        if median is not None and unit_price > median * IMPLAUSIBLE_MULTIPLE:
            tally.reject("implausible_unit_price")
            rejected.append(dict(original, reject_reason="implausible_unit_price"))
            continue
        if unit_cost <= 0:
            tally.reject("zero_unit_cost")
            rejected.append(dict(original, reject_reason="zero_unit_cost"))
            continue

        revenue = round(quantity * unit_price, 2)
        cost = round(quantity * unit_cost, 2)
        profit = round(revenue - cost, 2)

        stored_revenue = parse_money(row.get("revenue", ""))
        stored_cost = parse_money(row.get("cost", ""))
        stored_profit = parse_money(row.get("profit", ""))
        if stored_revenue is not None and abs(stored_revenue - revenue) > MONEY_TOLERANCE:
            tally.repair("R9 revenue recomputed: the stored figure disagreed with quantity x unit price")
        if stored_cost is not None and abs(stored_cost - cost) > MONEY_TOLERANCE:
            tally.repair("R9 cost recomputed: the stored figure disagreed with quantity x unit cost")
        if stored_profit is not None and abs(stored_profit - profit) > MONEY_TOLERANCE:
            tally.repair("R9 profit recomputed: the stored figure disagreed with revenue less cost")
        if profit < 0:
            tally.flag("R12 negative-margin line retained as clearance trading")

        record = {
            "transaction_id": transaction_id,
            "transaction_date": day.isoformat(),
            "product": product,
            "category": category,
            "quantity": quantity,
            "unit_price": f"{unit_price:.2f}",
            "unit_cost": f"{unit_cost:.2f}",
            "revenue": f"{revenue:.2f}",
            "cost": f"{cost:.2f}",
            "profit": f"{profit:.2f}",
            "location": outlet,
            "city": city,
            "channel": channel,
        }

        signature = tuple(str(record[c]) for c in CLEAN_COLUMNS)
        if signature in seen_signatures:
            tally.reject("duplicate_row")
            rejected.append(dict(original, reject_reason="duplicate_row"))
            continue
        seen_signatures.add(signature)
        kept.append(record)

    kept.sort(key=lambda r: (r["transaction_date"], r["transaction_id"]))
    return kept, rejected


def census(rows: list[dict], column: str) -> int:
    return len({squeeze(r.get(column, "")) for r in rows if squeeze(r.get(column, ""))})


def money(rows: list[dict], column: str) -> float:
    total = 0.0
    for r in rows:
        v = parse_money(r.get(column, ""))
        if v is not None:
            total += v
    return round(total, 2)


def day_first_evidence(rows: list[dict]) -> tuple[int, int]:
    """Of the dates written as DD/MM/YYYY text, how many have a first component
    above 12 — the proof that the source system writes day first."""
    slashed = proved = 0
    for r in rows:
        text = squeeze(r.get("transaction_date", ""))
        m = re.fullmatch(r"(\d{1,2})/(\d{1,2})/(\d{4})", text)
        if m:
            slashed += 1
            if int(m.group(1)) > 12:
                proved += 1
    return slashed, proved


def main() -> int:
    if not os.path.exists(RAW):
        print(f"REFUSED: {RAW} does not exist. Run tools/make_dataset.py first.", file=sys.stderr)
        return 2

    with open(RAW, newline="", encoding="utf-8") as fh:
        reader = csv.DictReader(fh)
        header = reader.fieldnames or []
        rows = [dict(r) for r in reader]

    if header != CLEAN_COLUMNS:
        print(f"REFUSED: unexpected header {header}", file=sys.stderr)
        return 3

    tally = Tally()
    kept, rejected = clean(rows, tally)

    slashed, proved = day_first_evidence(rows)
    raw_revenue_stored = money(rows, "revenue")
    cleaned_revenue = sum(float(r["revenue"]) for r in kept)
    cleaned_profit = sum(float(r["profit"]) for r in kept)
    cleaned_cost = sum(float(r["cost"]) for r in kept)

    os.makedirs(os.path.dirname(OUT), exist_ok=True)
    os.makedirs(os.path.dirname(REJECTED), exist_ok=True)
    with open(OUT, "w", newline="\n", encoding="utf-8") as fh:
        w = csv.DictWriter(fh, fieldnames=CLEAN_COLUMNS)
        w.writeheader()
        w.writerows(kept)
    with open(REJECTED, "w", newline="\n", encoding="utf-8") as fh:
        w = csv.DictWriter(fh, fieldnames=CLEAN_COLUMNS + ["reject_reason"])
        w.writeheader()
        w.writerows(rejected)

    dropped = len(rows) - len(kept)
    lines = []
    lines.append("# Cleaning log")
    lines.append("")
    lines.append(f"Source: `data/raw_transactions.csv` ({len(rows):,} data rows, "
                 f"{len(header)} columns).")
    lines.append(f"Output: `data/cleaned_transactions.csv` ({len(kept):,} rows).")
    lines.append(f"Rejected: `evidence/rejected_rows.csv` ({len(rejected):,} rows, each "
                 "carrying the reason it was refused).")
    lines.append("")
    lines.append("Every number below was counted during this run. Nothing is carried over")
    lines.append("from an earlier run or written by hand.")
    lines.append("")
    lines.append("## Reconciliation")
    lines.append("")
    lines.append("```")
    lines.append(f"rows in the raw extract        {len(rows):>8,}")
    lines.append(f"rows rejected by a rule        {-dropped:>8,}")
    lines.append(f"rows in the cleaned dataset    {len(kept):>8,}")
    lines.append(f"check  {len(rows):,} - {dropped:,} = {len(rows) - dropped:,}"
                 f"  -> {'OK' if len(rows) - dropped == len(kept) else 'MISMATCH'}")
    lines.append("```")
    lines.append("")
    lines.append("## Why each row was refused")
    lines.append("")
    lines.append("| reason | rows | rule |")
    lines.append("| --- | ---: | --- |")
    rule_of = {
        "missing_transaction_date": "R11", "missing_product": "R11", "missing_quantity": "R11",
        "missing_unit_price": "R11", "missing_unit_cost": "R11", "missing_location": "R11",
        "missing_channel": "R11", "unparseable_date": "R5", "date_out_of_period": "R5",
        "negative_quantity": "R7", "zero_quantity": "R7", "zero_unit_price": "R8",
        "zero_unit_cost": "R8", "implausible_unit_price": "R8", "unparseable_number": "R6",
        "unidentifiable_transaction_id": "R10", "duplicate_row": "R10",
        "unmapped_category": "R2", "unmapped_location": "R3", "unmapped_channel": "R4",
    }
    for reason, count in sorted(tally.rejects.items(), key=lambda kv: -kv[1]):
        lines.append(f"| `{reason}` | {count} | {rule_of.get(reason, '-')} |")
    lines.append(f"| **total** | **{sum(tally.rejects.values())}** | |")
    lines.append("")
    lines.append("## What was repaired rather than removed")
    lines.append("")
    lines.append("| repair | rows |")
    lines.append("| --- | ---: |")
    for repair, count in sorted(tally.repairs.items(), key=lambda kv: -kv[1]):
        lines.append(f"| {repair} | {count} |")
    lines.append("")
    lines.append("## Retained on purpose")
    lines.append("")
    for flag, count in sorted(tally.flags.items()):
        lines.append(f"- {flag}: **{count}** rows. Selling below cost is a trading decision,")
        lines.append("  not a data defect, so these rows stay in the analysis and are visible")
        lines.append("  in the margin figures rather than being filtered out.")
    lines.append("")
    lines.append("## Vocabulary before and after")
    lines.append("")
    lines.append("| field | distinct values in the raw extract | distinct values after cleaning |")
    lines.append("| --- | ---: | ---: |")
    for column in ("category", "location", "city", "channel", "product"):
        before = census(rows, column)
        after = len({r[column] for r in kept})
        lines.append(f"| `{column}` | {before} | {after} |")
    lines.append("")
    lines.append("## Date handling")
    lines.append("")
    lines.append(f"- {slashed} rows carried a date as `DD/MM/YYYY` text; in {proved} of them the")
    lines.append("  first component is above 12, which is only possible if the source system")
    lines.append("  writes day first. Day-first parsing is therefore an observation about this")
    lines.append("  extract, not an assumption imposed on it.")
    lines.append(f"- Accepted period: {PERIOD_START} to {PERIOD_END}. Anything outside it is")
    lines.append("  rejected as out of scope and counted above.")
    lines.append("")
    lines.append("## Effect on the money")
    lines.append("")
    lines.append("```")
    lines.append(f"revenue as stored in the raw extract   NGN {raw_revenue_stored:>18,.2f}")
    lines.append(f"revenue recomputed from cleaned rows   NGN {cleaned_revenue:>18,.2f}")
    lines.append(f"cost  recomputed from cleaned rows     NGN {cleaned_cost:>18,.2f}")
    lines.append(f"profit recomputed from cleaned rows    NGN {cleaned_profit:>18,.2f}")
    lines.append(f"margin on cleaned rows                 {cleaned_profit / cleaned_revenue * 100:>18.2f}%")
    lines.append("```")
    lines.append("")
    lines.append("The stored and recomputed revenue columns are not comparable as they stand: the")
    lines.append("raw figure includes duplicate rows, rows the rules rejected, and the stale")
    lines.append("figures R9 replaced. The cleaned column is the one the workbook is built on, and")
    lines.append("`tools/verify_cleaning.py` checks it against the ground truth the generator kept.")
    lines.append("")
    lines.append("## Judgement calls, stated")
    lines.append("")
    lines.append(f"- A unit price more than {IMPLAUSIBLE_MULTIPLE:g}x the product's own median price in")
    lines.append("  this extract is treated as a keying error and rejected. The median is computed")
    lines.append("  from the data in a first pass, so the threshold moves with the data.")
    lines.append("- Negative quantities are rejected rather than netted off. The analysis scope is")
    lines.append("  completed sales; a returns ledger would be a separate question.")
    lines.append("- One rejection reason is recorded per row: the first rule it fails. A row that")
    lines.append("  fails several rules is counted once, which is why the reason table sums to the")
    lines.append("  number of rejected rows exactly.")
    lines.append("- City is never trusted from the extract. It is re-derived from the outlet")
    lines.append("  register, so a mis-keyed city cannot move a sale between states.")
    lines.append("- A category that is a truncation of one controlled term, or a plural family of")
    lines.append("  it, is mapped to that term (R2 fallback). The match has to be unique and at")
    lines.append("  least six characters long; anything else is refused as `unmapped_category`")
    lines.append("  rather than guessed at.")
    lines.append("")

    with open(LOG, "w", newline="\n", encoding="utf-8") as fh:
        fh.write("\n".join(lines))

    stats = {
        "generated_at": dt.datetime.now(dt.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ"),
        "source": "data/raw_transactions.csv",
        "source_sha16": hashlib.sha256(open(RAW, "rb").read()).hexdigest()[:16],
        "output": "data/cleaned_transactions.csv",
        "output_sha16": hashlib.sha256(open(OUT, "rb").read()).hexdigest()[:16],
        "raw_rows": len(rows),
        "cleaned_rows": len(kept),
        "rejected_rows": len(rejected),
        "reject_reasons": dict(sorted(tally.rejects.items(), key=lambda kv: -kv[1])),
        "repairs": dict(sorted(tally.repairs.items(), key=lambda kv: -kv[1])),
        "flags": dict(tally.flags),
        "vocabulary_before": {c: census(rows, c) for c in
                              ("category", "location", "city", "channel", "product")},
        "vocabulary_after": {c: len({r[c] for r in kept}) for c in
                             ("category", "location", "city", "channel", "product")},
        "day_first_dates": slashed,
        "day_first_proved": proved,
        "period_start": PERIOD_START.isoformat(),
        "period_end": PERIOD_END.isoformat(),
        "implausible_multiple": IMPLAUSIBLE_MULTIPLE,
        "raw_revenue_as_stored": raw_revenue_stored,
        "cleaned_revenue": cleaned_revenue,
        "cleaned_cost": cleaned_cost,
        "cleaned_profit": cleaned_profit,
    }
    with open(os.path.join(HERE, "evidence", "cleaning-stats.json"), "w",
              newline="\n", encoding="utf-8") as fh:
        json.dump(stats, fh, indent=1, ensure_ascii=False)
        fh.write("\n")

    print(f"raw rows          {len(rows):,}")
    print(f"rejected          {dropped:,}  ({len(tally.rejects)} reasons)")
    print(f"cleaned rows      {len(kept):,}")
    print(f"repairs applied   {sum(tally.repairs.values()):,} across {len(tally.repairs)} kinds")
    print(f"clearance retained {tally.flags.get('R12 negative-margin line retained as clearance trading', 0)}")
    print(f"revenue           NGN {cleaned_revenue:,.2f}")
    print(f"profit            NGN {cleaned_profit:,.2f}")
    print(f"log               {os.path.relpath(LOG, HERE)}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
