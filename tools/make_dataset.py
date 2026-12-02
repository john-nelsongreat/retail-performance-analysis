#!/usr/bin/env python3
"""Generate the raw and cleaned sales datasets for the Savannah Mart analysis.

Savannah Mart is a fictional seven-outlet Nigerian retailer. The data is synthetic
and says so in the case study; it is not a real client's trading history.

The generator works in two passes, and the order is the point:

1. build a *clean* ground truth — one row per completed sale, every computed
   column derived from its own inputs, every categorical field drawn from one
   controlled vocabulary;
2. corrupt a copy of it into the raw extract an analyst would actually receive,
   recording each injected defect in a ledger.

Keeping the truth on disk means the cleaning pipeline is checkable instead of
merely plausible: `tools/verify_cleaning.py` compares what the cleaner produced
against `evidence/oracle_clean.csv` and can name every row it should have
dropped and every row it should have kept.

    python tools/make_dataset.py

Writes data/raw_transactions.csv, evidence/oracle_clean.csv and
evidence/defect-ledger.json. Deterministic: the same seed gives the same bytes.
"""

from __future__ import annotations

import csv
import datetime as dt
import json
import os
import random

HERE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SEED = 20261201
PERIOD_START = dt.date(2025, 12, 1)
PERIOD_END = dt.date(2026, 11, 30)
ID_PREFIX = "TXN"
ID_FIRST = 10001

CLEAN_COLUMNS = [
    "transaction_id", "transaction_date", "product", "category", "quantity",
    "unit_price", "unit_cost", "revenue", "cost", "profit", "location", "city",
    "channel",
]

# ---------------------------------------------------------------------------
# The business, as a set of tables an analyst would be handed by the company
# ---------------------------------------------------------------------------

# Five outlets of a neighbourhood grocery format. The weights are relative
# footfall, not size: Ikeja and Lekki trade hardest, Ibadan least.
OUTLETS = [
    ("Savannah Mart Ikeja Galleria", "Lagos", "Lagos State", 1.30),
    ("Savannah Mart Lekki Phase 1", "Lagos", "Lagos State", 1.15),
    ("Savannah Mart Wuse 2", "Abuja", "FCT", 1.05),
    ("Savannah Mart GRA Port Harcourt", "Port Harcourt", "Rivers State", 0.90),
    ("Savannah Mart Ring Road Ibadan", "Ibadan", "Oyo State", 0.80),
]

# Sales per outlet per day at an average trading day. Anything near single
# figures would make this a kiosk, not a retailer with a till system.
BASE_DAILY_SALES = 24.5

# product, category, opening unit price (NGN), opening unit cost, monthly price
# drift, monthly cost drift, typical basket weight
PRODUCTS = [
    ("Long-grain rice 5 kg", "Staples", 7800, 7050, 0.022, 0.019, 9),
    ("Garri (cassava flour) 5 kg", "Staples", 3200, 2880, 0.021, 0.018, 7),
    ("Semovita 2 kg", "Staples", 4600, 4050, 0.020, 0.017, 4),
    ("Spaghetti 500 g", "Staples", 850, 740, 0.016, 0.014, 8),
    ("Cooking salt 500 g", "Staples", 350, 290, 0.012, 0.010, 5),
    ("Powdered milk 400 g", "Staples", 3900, 3420, 0.018, 0.016, 5),
    ("Tomato paste 400 g", "Staples", 1650, 1420, 0.017, 0.015, 6),
    ("Groundnut oil 5 L", "Staples", 12400, 10950, 0.023, 0.021, 3),
    ("Honey beans 2 kg", "Staples", 3600, 3180, 0.019, 0.017, 4),
    ("Tin tomatoes 210 g", "Groceries", 900, 760, 0.015, 0.013, 6),
    ("Sardines 125 g", "Groceries", 1450, 1220, 0.014, 0.012, 5),
    ("Biscuit pack 200 g", "Groceries", 1200, 980, 0.013, 0.011, 6),
    ("Instant noodles 5-pack", "Groceries", 2750, 2380, 0.015, 0.013, 7),
    ("Bottled water 75 cl", "Beverages", 350, 280, 0.010, 0.009, 12),
    ("Soft drink PET 50 cl", "Beverages", 650, 540, 0.011, 0.010, 10),
    ("Malt drink 50 cl", "Beverages", 850, 700, 0.011, 0.010, 8),
    ("Fruit juice 1 L", "Beverages", 2400, 2010, 0.012, 0.011, 4),
    ("Energy drink 25 cl", "Beverages", 1100, 900, 0.013, 0.012, 5),
    ("Detergent powder 1 kg", "Household Care", 2300, 1930, 0.016, 0.014, 6),
    ("Bleach 1 L", "Household Care", 1150, 940, 0.015, 0.013, 5),
    ("Dishwashing liquid 500 ml", "Household Care", 1400, 1150, 0.014, 0.012, 5),
    ("Toilet roll 4-pack", "Household Care", 1900, 1560, 0.017, 0.015, 7),
    ("Insecticide spray 300 ml", "Household Care", 2600, 2150, 0.016, 0.014, 4),
    ("Air freshener 300 ml", "Household Care", 2100, 1720, 0.014, 0.012, 3),
    ("Kerosene 5 L", "Household Care", 6800, 6250, 0.024, 0.023, 3),
    ("Matchbox 20s", "Household Care", 500, 400, 0.010, 0.009, 4),
    ("Bath soap 90 g", "Personal Care", 850, 690, 0.012, 0.010, 8),
    ("Toothpaste 140 g", "Personal Care", 1600, 1300, 0.012, 0.010, 6),
    ("Sanitary pad pack", "Personal Care", 2200, 1820, 0.013, 0.011, 5),
    ("Shampoo 200 ml", "Personal Care", 2900, 2380, 0.011, 0.009, 3),
    ("Body lotion 200 ml", "Personal Care", 2700, 2180, 0.011, 0.009, 4),
    ("Razor blade 5s", "Personal Care", 400, 310, 0.010, 0.008, 5),
    ("Baby diaper pack", "Baby & Child", 8900, 7450, 0.018, 0.016, 3),
    ("Baby formula 900 g", "Baby & Child", 18500, 16200, 0.019, 0.017, 2),
    ("Baby wipes 72s", "Baby & Child", 1750, 1420, 0.015, 0.013, 4),
    ("School bag", "Baby & Child", 12500, 9800, 0.008, 0.007, 2),
    ("Notebook A5 96-leaf", "Baby & Child", 700, 560, 0.009, 0.008, 9),
    ("Ballpoint pen", "Baby & Child", 250, 190, 0.008, 0.007, 10),
    ("LED bulb 9 W", "Home & Electrical", 1900, 1420, 0.010, 0.009, 5),
    ("Extension socket 6-way", "Home & Electrical", 4500, 3500, 0.009, 0.008, 3),
    ("Rechargeable fan", "Home & Electrical", 18500, 15200, 0.010, 0.009, 1),
    ("Gas cylinder refill 12.5 kg", "Home & Electrical", 14800, 13900, 0.026, 0.025, 2),
    ("Cookware pot 24 cm", "Home & Electrical", 9500, 7300, 0.008, 0.007, 1),
    ("Plastic bucket 20 L", "Home & Electrical", 2400, 1850, 0.009, 0.008, 3),
]

CATEGORIES = sorted({p[1] for p in PRODUCTS})

# Channel weights at the start and the end of the year; the mix drifts linearly,
# which is the story the channel sheet is supposed to tell.
CHANNELS = [
    ("In-store", 0.720, 0.600),
    ("Online", 0.080, 0.150),
    ("WhatsApp", 0.100, 0.160),
    ("Phone delivery", 0.060, 0.045),
    ("Marketplace", 0.040, 0.045),
]

# Festive trading, the post-festive dip and the September back-to-school lift.
MONTH_FACTOR = {
    1: 0.92, 2: 0.96, 3: 1.00, 4: 1.02, 5: 0.98, 6: 0.97,
    7: 0.99, 8: 0.95, 9: 1.12, 10: 1.04, 11: 1.10, 12: 1.35,
}
DOW_FACTOR = [0.90, 0.95, 0.98, 1.00, 1.10, 1.18, 1.25]  # Mon .. Sun

BACK_TO_SCHOOL = {"School bag", "Notebook A5 96-leaf", "Ballpoint pen"}


def round_price(value: float) -> float:
    """Nigerian shelf prices are round numbers, not four decimal places."""
    step = 50 if value >= 5000 else 10
    return float(int(round(value / step) * step))


def poisson(lam: float, rng: random.Random) -> int:
    if lam <= 0:
        return 0
    limit = 2.718281828 ** (-lam)
    n, p = 0, 1.0
    while True:
        p *= rng.random()
        if p <= limit:
            return n
        n += 1
        if n > 400:
            return n


def price_on(base: float, drift: float, month_index: int) -> float:
    return round_price(base * (1.0 + drift) ** month_index)


def month_index(day: dt.date) -> int:
    return (day.year - PERIOD_START.year) * 12 + (day.month - PERIOD_START.month)


def products_for(month: int) -> tuple[list, list[float]]:
    """Term-time stationery sells several times harder in September than in a
    normal month, and correspondingly less in the rest of the year."""
    weights = []
    for p in PRODUCTS:
        w = 1.0
        if p[0] in BACK_TO_SCHOOL:
            w = 5.0 if month == 9 else (0.35 if month in (12, 1, 4, 8) else 0.7)
        weights.append(w)
    return PRODUCTS, weights


def build_truth(rng: random.Random) -> list[dict]:
    rows: list[dict] = []
    counter = ID_FIRST
    day = PERIOD_START
    while day <= PERIOD_END:
        mi = month_index(day)
        progress = mi / 11.0
        weights = [(name, a + (b - a) * progress) for name, a, b in CHANNELS]
        wsum = sum(w for _, w in weights)
        weights = [(name, w / wsum) for name, w in weights]
        catalogue, product_weights = products_for(day.month)

        for outlet, city, _state, ow in OUTLETS:
            lam = BASE_DAILY_SALES * ow * MONTH_FACTOR[day.month] * DOW_FACTOR[day.weekday()]
            for _ in range(poisson(lam, rng)):
                product, category, base_p, base_c, dp, dc, basket = rng.choices(
                    catalogue, weights=product_weights)[0]
                unit_price = price_on(base_p, dp, mi)
                unit_cost = round(base_c * (1.0 + dc) ** mi, 2)
                quantity = 1 + int(rng.paretovariate(1.35) - 1)
                quantity = max(1, min(quantity, basket))

                channel = rng.choices(
                    [n for n, _ in weights], weights=[w for _, w in weights]
                )[0]
                if channel in ("Online", "WhatsApp", "Marketplace") and category == "Home & Electrical":
                    quantity = min(quantity, 2)

                revenue = round(quantity * unit_price, 2)
                cost = round(quantity * unit_cost, 2)
                rows.append({
                    "transaction_id": f"{ID_PREFIX}-{counter}",
                    "transaction_date": day.isoformat(),
                    "product": product,
                    "category": category,
                    "quantity": quantity,
                    "unit_price": f"{unit_price:.2f}",
                    "unit_cost": f"{unit_cost:.2f}",
                    "revenue": f"{revenue:.2f}",
                    "cost": f"{cost:.2f}",
                    "profit": f"{round(revenue - cost, 2):.2f}",
                    "location": outlet,
                    "city": city,
                    "channel": channel,
                })
                counter += 1
        day += dt.timedelta(days=1)
    return rows


# ---------------------------------------------------------------------------
# The corruption pass. Every class is sampled from a disjoint pool of rows so a
# single row never carries two defects, and the ledger can therefore name the
# exact rows behind every count.
# ---------------------------------------------------------------------------

CATEGORY_VARIANTS = {
    "Staples": ["staples", "STAPLES", " Staples", "Staple"],
    "Groceries": ["groceries", "GROCERIES", "Grocery"],
    "Beverages": ["beverages", "Beverage", "BEVERAGES"],
    "Household Care": ["household care", "Household-care", "HOUSEHOLD CARE", "Household"],
    "Personal Care": ["personal care", "Personal-care", "PERSONAL CARE"],
    "Baby & Child": ["baby & child", "Baby and Child", "BABY & CHILD", "Baby & Children"],
    "Home & Electrical": ["home & electrical", "Home and Electrical", "HOME & ELECTRICAL"],
}

LOCATION_VARIANTS = {
    "Savannah Mart Ikeja Galleria": ["ikeja galleria", "SM Ikeja", "Ikeja, Lagos"],
    "Savannah Mart Lekki Phase 1": ["Lekki Phase1", "SM Lekki", "lekki phase 1"],
    "Savannah Mart Wuse 2": ["Wuse II", "SM Wuse", "wuse 2, Abuja"],
    "Savannah Mart GRA Port Harcourt": ["GRA PH", "PH", "Port-Harcourt GRA"],
    "Savannah Mart Ring Road Ibadan": ["Ring Rd Ibadan", "SM Ibadan", "ring road"],
}

CHANNEL_VARIANTS = {
    "In-store": ["in-store", "IN-STORE", "In Store", "Retail counter"],
    "Online": ["online", "Web", "Website", "E-commerce"],
    "WhatsApp": ["whatsapp", "WhatsApp Order", "WA"],
    "Phone delivery": ["phone", "Phone Delivery", "Call-in"],
    "Marketplace": ["marketplace", "Market Place", "Jumia-style marketplace"],
}

DATE_TEXT_VARIANTS = ["%d/%m/%Y", "%d-%b-%Y", "%Y/%m/%d", "%d %B %Y"]


def sample(pool: list[int], n: int, rng: random.Random) -> list[int]:
    """Take n distinct indices out of pool, removing them so pools stay disjoint."""
    if n > len(pool):
        n = len(pool)
    picked = rng.sample(pool, n)
    for i in picked:
        pool.remove(i)
    return sorted(picked)


def apply_clearance(rows: list[dict], rng: random.Random, count: int) -> list[str]:
    """Discount lines that sell below cost.

    These are part of the truth, not a corruption: a retailer clears stock at a
    loss on purpose. They are written into the oracle so the cleaner is graded
    against the price the shop actually charged, and they are held out of the
    defect pool so a fatal defect is never injected into a row the analysis has
    to keep.
    """
    picked = rng.sample(range(len(rows)), count)
    ids = []
    for i in sorted(picked):
        row = rows[i]
        unit_cost = float(row["unit_cost"])
        quantity = int(row["quantity"])
        clearance = round(unit_cost * 0.88, 2)
        row["unit_price"] = f"{clearance:.2f}"
        row["revenue"] = f"{clearance * quantity:.2f}"
        row["cost"] = f"{unit_cost * quantity:.2f}"
        row["profit"] = f"{round((clearance - unit_cost) * quantity, 2):.2f}"
        ids.append(row["transaction_id"])
    return ids


def corrupt(rows: list[dict], rng: random.Random,
            held_out: list[str]) -> tuple[list[dict], dict]:
    raw = [dict(r) for r in rows]
    n = len(raw)
    pool = [i for i in range(n) if raw[i]["transaction_id"] not in set(held_out)]
    ledger: dict[str, dict] = {}

    def note(key: str, description: str, indices: list[int], rule: str, fatal: bool,
             defect: bool = True) -> None:
        ledger[key] = {
            "description": description,
            "rows": len(indices),
            "transaction_ids": [rows[i]["transaction_id"] for i in indices],
            "cleaning_rule": rule,
            "fatal": fatal,
            "defect": defect,
        }

    # 1 — exact duplicate records (the extract ran twice for one batch)
    idx = sample(pool, 40, rng)
    dupes = [dict(raw[i]) for i in idx]
    note("duplicate_rows", "Whole records repeated verbatim, transaction ID included",
         idx, "R10 exact-duplicate collapse: keep the first occurrence", False)

    # 2 — category vocabulary drift
    idx = sample(pool, 180, rng)
    for i in idx:
        cat = raw[i]["category"]
        raw[i]["category"] = rng.choice(CATEGORY_VARIANTS[cat])
    note("category_variants", "Category spelled in lower case, upper case, hyphenated or "
         "singular, and one with a leading space", idx,
         "R2 alias map to the controlled vocabulary", False)

    # 3 — outlet naming drift
    idx = sample(pool, 140, rng)
    for i in idx:
        raw[i]["location"] = rng.choice(LOCATION_VARIANTS[raw[i]["location"]])
    note("location_variants", "Outlet recorded as an abbreviation, a bare district or with "
         "the city folded into the name", idx,
         "R3 alias map to the outlet register; city re-derived from it", False)

    # 4 — channel naming drift
    idx = sample(pool, 170, rng)
    for i in idx:
        raw[i]["channel"] = rng.choice(CHANNEL_VARIANTS[raw[i]["channel"]])
    note("channel_variants", "Channel recorded as 'Web', 'WA', 'IN-STORE' and similar", idx,
         "R4 alias map to the controlled vocabulary", False)

    # 5 — transaction ID format drift
    idx = sample(pool, 110, rng)
    for i in idx:
        tid = raw[i]["transaction_id"]
        digits = tid.split("-")[1]
        raw[i]["transaction_id"] = rng.choice(
            [tid.lower(), digits, f"TXN {digits}", f"txn-{digits}"])
    note("id_format", "Transaction ID lower-cased, spaced, or stripped of its prefix", idx,
         "R13 re-emit as TXN-##### from the digit run", False)

    # 6 — dates written as text in four shapes
    idx = sample(pool, 240, rng)
    for i in idx:
        d = dt.date.fromisoformat(raw[i]["transaction_date"])
        fmt = DATE_TEXT_VARIANTS[i % len(DATE_TEXT_VARIANTS)]
        raw[i]["transaction_date"] = d.strftime(fmt)
    note("date_text", "Date stored as text in DD/MM/YYYY, DD-Mon-YYYY, YYYY/MM/DD or "
         "'5 March 2026'", idx, "R5 parse all four shapes to ISO-8601", False)

    # 7 — impossible dates
    idx = sample(pool, 6, rng)
    impossible = ["31/02/2026", "2026-13-01", "2026-04-31"]
    for k, i in enumerate(idx):
        raw[i]["transaction_date"] = impossible[k % 3]
    note("date_impossible", "Calendar-impossible date (31 February, month 13)", idx,
         "R5 reject: no valid transaction date can be recovered", True)

    # 8 — dates outside the stated period
    idx = sample(pool, 4, rng)
    outside = ["2019-06-01", "2027-01-05"]
    for k, i in enumerate(idx):
        raw[i]["transaction_date"] = outside[k % 2]
    note("date_out_of_period", "Date falls outside the twelve-month window under analysis",
         idx, "R5 reject as out of scope", True)

    # 9 — numerics stored as text
    idx = sample(pool, 60, rng)
    for i in idx:
        raw[i]["quantity"] = f"{raw[i]['quantity']} pcs"
    note("quantity_as_text", "Quantity written as '3 pcs'", idx,
         "R6 strip the unit suffix and parse as integer", False)

    idx = sample(pool, 75, rng)
    for i in idx:
        raw[i]["unit_price"] = f"{float(raw[i]['unit_price']):,.2f}"
    note("price_thousands_separator", "Unit price written with a thousands separator, so "
         "the column no longer parses as a number", idx, "R6 strip separators", False)

    idx = sample(pool, 30, rng)
    for i in idx:
        raw[i]["unit_cost"] = f"\u20a6{float(raw[i]['unit_cost']):,.2f}"
    note("cost_currency_symbol", "Unit cost written with the naira symbol inside the value",
         idx, "R6 strip the currency symbol", False)

    # 10 — sign and range errors
    idx = sample(pool, 25, rng)
    for i in idx:
        raw[i]["quantity"] = -int(raw[i]["quantity"])
        raw[i]["revenue"] = f"{-abs(float(raw[i]['revenue'])):.2f}"
        raw[i]["cost"] = f"{-abs(float(raw[i]['cost'])):.2f}"
        raw[i]["profit"] = f"{-abs(float(raw[i]['profit'])):.2f}"
    note("negative_quantity", "Negative quantity and negative money: a return fed into a "
         "sales extract", idx, "R7 reject: the analysis scope is completed sales", True)

    idx = sample(pool, 8, rng)
    for i in idx:
        raw[i]["quantity"] = 0
        raw[i]["revenue"] = "0.00"
        raw[i]["cost"] = "0.00"
        raw[i]["profit"] = "0.00"
    note("zero_quantity", "Quantity zero with zero money attached", idx,
         "R7 reject: no sale took place", True)

    idx = sample(pool, 10, rng)
    for i in idx:
        raw[i]["unit_price"] = "0.00"
        raw[i]["revenue"] = "0.00"
    note("zero_price", "Unit price of zero on a row that is otherwise complete", idx,
         "R8 reject: a free-of-charge line is not a sale", True)

    idx = sample(pool, 3, rng)
    for i in idx:
        raw[i]["unit_price"] = "9999999.00"
        raw[i]["revenue"] = f"{9999999.0 * int(raw[i]['quantity']):.2f}"
    note("implausible_price", "Unit price three orders of magnitude above the product's "
         "range (a keystroke that added digits)", idx,
         "R8 reject as an unrecoverable keying error", True)

    # 11 — missing mandatory values
    for field, count, rule in [
        ("location", 55, "R11 reject: the row cannot be attributed to an outlet"),
        ("channel", 40, "R11 reject: the row cannot be attributed to a channel"),
        ("quantity", 18, "R11 reject: revenue cannot be derived without a quantity"),
        ("unit_price", 12, "R11 reject: revenue cannot be derived without a price"),
        ("product", 8, "R11 reject: the row cannot be attributed to a product"),
        ("unit_cost", 10, "R11 reject: profit cannot be derived without a unit cost"),
        ("transaction_date", 3, "R11 reject: the row cannot be placed in a period"),
    ]:
        idx = sample(pool, count, rng)
        for i in idx:
            raw[i][field] = ""
        note(f"missing_{field}", f"{field} left blank", idx, rule, True)

    # 12 — computed columns that disagree with their own inputs
    idx = sample(pool, 95, rng)
    for i in idx:
        raw[i]["revenue"] = f"{float(raw[i]['revenue']) * 1.08:.2f}"
    note("revenue_inconsistent", "Revenue is not quantity x unit price (a stale figure "
         "carried over after an edit)", idx,
         "R9 recompute revenue from quantity and unit price", False)

    idx = sample(pool, 70, rng)
    for i in idx:
        raw[i]["profit"] = f"{float(raw[i]['profit']) - 250:.2f}"
    note("profit_inconsistent", "Profit is not revenue less cost", idx,
         "R9 recompute profit from revenue and cost", False)

    # 13 — stray whitespace in product names
    idx = sample(pool, 85, rng)
    for i in idx:
        raw[i]["product"] = rng.choice(
            [f" {raw[i]['product']}", f"{raw[i]['product']} ",
             raw[i]["product"].replace(" ", "  ", 1)])
    note("product_whitespace", "Leading, trailing or doubled space inside the product name",
         idx, "R1 collapse internal whitespace and trim", False)

    # 14 — the loss-making clearance lines are recorded here so the ledger names
    # them, but they were written into the ground truth rather than injected: a
    # shop that sells below cost is trading, not producing bad data.
    ledger["clearance_loss"] = {
        "description": "Cost above revenue on a deliberate clearance line. This is a "
                       "real trading outcome, not a defect, and cleaning must not remove it",
        "rows": len(held_out),
        "transaction_ids": list(held_out),
        "cleaning_rule": "R12 retain and flag: negative margin is a valid state",
        "fatal": False,
        "defect": False,
    }

    raw.extend(dupes)
    rng.shuffle(raw)

    defects = {k: v for k, v in ledger.items() if v["defect"]}
    fatal_ids = {k: v["transaction_ids"] for k, v in defects.items() if v["fatal"]}
    ledger["_summary"] = {
        "oracle_rows": n,
        "raw_rows": len(raw),
        "classes": len(defects),
        "instances": sum(v["rows"] for v in defects.values()),
        "non_defect_classes": sorted(k for k, v in ledger.items()
                                     if k != "_summary" and not v["defect"]),
        "rows_held_out_of_the_defect_pool": len(held_out),
        "fatal_classes": sorted(fatal_ids),
        "rows_expected_dropped": sum(len(v) for v in fatal_ids.values()),
    }
    return raw, ledger


def main() -> None:
    rng = random.Random(SEED)
    truth = build_truth(rng)
    clearance_ids = apply_clearance(truth, rng, 18)
    raw, ledger = corrupt(truth, rng, clearance_ids)

    data_dir = os.path.join(HERE, "data")
    ev_dir = os.path.join(HERE, "evidence")
    os.makedirs(data_dir, exist_ok=True)
    os.makedirs(ev_dir, exist_ok=True)

    with open(os.path.join(ev_dir, "oracle_clean.csv"), "w", newline="\n", encoding="utf-8") as fh:
        w = csv.DictWriter(fh, fieldnames=CLEAN_COLUMNS)
        w.writeheader()
        w.writerows(truth)

    # The raw extract is what the till system actually exported: every field is
    # text, because that is why the columns no longer parse.
    with open(os.path.join(data_dir, "raw_transactions.csv"), "w", newline="\n", encoding="utf-8") as fh:
        w = csv.DictWriter(fh, fieldnames=CLEAN_COLUMNS, quoting=csv.QUOTE_MINIMAL)
        w.writeheader()
        for row in raw:
            w.writerow({k: ("" if row.get(k) is None else str(row.get(k))) for k in CLEAN_COLUMNS})

    with open(os.path.join(ev_dir, "defect-ledger.json"), "w", newline="\n", encoding="utf-8") as fh:
        json.dump(ledger, fh, indent=2, ensure_ascii=False)
        fh.write("\n")

    revenue = sum(float(r["revenue"]) for r in truth)
    profit = sum(float(r["profit"]) for r in truth)
    print(f"oracle rows        {len(truth)}")
    print(f"raw rows           {len(raw)}  (+{len(raw) - len(truth)} duplicates)")
    print(f"defect classes     {ledger['_summary']['classes']}")
    print(f"defect instances   {ledger['_summary']['instances']}")
    print(f"period             {PERIOD_START} .. {PERIOD_END}")
    print(f"oracle revenue     NGN {revenue:,.2f}")
    print(f"oracle profit      NGN {profit:,.2f}")
    print(f"outlets            {len(OUTLETS)}   products {len(PRODUCTS)}   categories {len(CATEGORIES)}")


if __name__ == "__main__":
    main()
