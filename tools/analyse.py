#!/usr/bin/env python3
"""Compute every figure the workbook claims, straight from the cleaned dataset.

This is the independent oracle. The workbook is built with live Excel formulas;
`tools/reconcile_workbook.py` recalculates it in LibreOffice and requires its
answers to equal the ones computed here by a different code path. A figure that
only exists in one of the two is not a checked figure.

    python tools/analyse.py

Writes evidence/analysis.json and analysis/summary.md.
"""

from __future__ import annotations

import csv
import datetime as dt
import hashlib
import json
import os
import statistics
import sys
from collections import defaultdict

HERE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
CLEAN = os.path.join(HERE, "data", "cleaned_transactions.csv")
OUT_JSON = os.path.join(HERE, "evidence", "analysis.json")
OUT_MD = os.path.join(HERE, "analysis", "summary.md")

PERIOD_START = dt.date(2025, 12, 1)
PERIOD_END = dt.date(2026, 11, 30)


def money(value: float) -> float:
    return round(value + 0.0, 2)


def sha16(path: str) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as fh:
        for chunk in iter(lambda: fh.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()[:16]


def blank_group() -> dict:
    return {"transactions": 0, "units": 0, "revenue": 0.0, "cost": 0.0, "profit": 0.0}


def add(bucket: dict, row: dict) -> None:
    bucket["transactions"] += 1
    bucket["units"] += row["quantity"]
    bucket["revenue"] += row["revenue"]
    bucket["cost"] += row["cost"]
    bucket["profit"] += row["profit"]


def finish(bucket: dict, total_revenue: float | None = None) -> dict:
    out = {
        "transactions": bucket["transactions"],
        "units": bucket["units"],
        "revenue": money(bucket["revenue"]),
        "cost": money(bucket["cost"]),
        "profit": money(bucket["profit"]),
        "margin_pct": round(bucket["profit"] / bucket["revenue"] * 100, 2) if bucket["revenue"] else 0.0,
        "avg_basket": money(bucket["revenue"] / bucket["transactions"]) if bucket["transactions"] else 0.0,
        "avg_items": round(bucket["units"] / bucket["transactions"], 2) if bucket["transactions"] else 0.0,
    }
    if total_revenue:
        out["revenue_share_pct"] = round(bucket["revenue"] / total_revenue * 100, 2)
    return out


def months_in_period() -> list[str]:
    out, cursor = [], PERIOD_START
    while cursor <= PERIOD_END:
        out.append(cursor.strftime("%Y-%m"))
        cursor = (cursor.replace(day=1) + dt.timedelta(days=32)).replace(day=1)
    return out


def load() -> list[dict]:
    rows = []
    with open(CLEAN, newline="", encoding="utf-8") as fh:
        for raw in csv.DictReader(fh):
            rows.append({
                "transaction_id": raw["transaction_id"],
                "transaction_date": dt.date.fromisoformat(raw["transaction_date"]),
                "month": raw["transaction_date"][:7],
                "product": raw["product"],
                "category": raw["category"],
                "quantity": int(raw["quantity"]),
                "unit_price": float(raw["unit_price"]),
                "unit_cost": float(raw["unit_cost"]),
                "revenue": float(raw["revenue"]),
                "cost": float(raw["cost"]),
                "profit": float(raw["profit"]),
                "location": raw["location"],
                "city": raw["city"],
                "channel": raw["channel"],
                "dow": dt.date.fromisoformat(raw["transaction_date"]).weekday(),
            })
    return rows


def analyse(rows: list[dict]) -> dict:
    total = blank_group()
    by_month: dict[str, dict] = defaultdict(blank_group)
    by_category: dict[str, dict] = defaultdict(blank_group)
    by_outlet: dict[str, dict] = defaultdict(blank_group)
    by_city: dict[str, dict] = defaultdict(blank_group)
    by_channel: dict[str, dict] = defaultdict(blank_group)
    by_product: dict[str, dict] = defaultdict(blank_group)
    by_dow: dict[int, dict] = defaultdict(blank_group)
    by_month_channel: dict[tuple[str, str], dict] = defaultdict(blank_group)
    by_category_month: dict[tuple[str, str], dict] = defaultdict(blank_group)

    product_of: dict[str, str] = {}
    prices_by_month_product: dict[tuple[str, str], list[float]] = defaultdict(list)
    units_by_month_product: dict[tuple[str, str], int] = defaultdict(int)
    revenue_by_month_product: dict[tuple[str, str], float] = defaultdict(float)
    clearance: list[dict] = []

    for row in rows:
        add(total, row)
        add(by_month[row["month"]], row)
        add(by_category[row["category"]], row)
        add(by_outlet[row["location"]], row)
        add(by_city[row["city"]], row)
        add(by_channel[row["channel"]], row)
        add(by_product[row["product"]], row)
        add(by_dow[row["dow"]], row)
        add(by_month_channel[(row["month"], row["channel"])], row)
        add(by_category_month[(row["category"], row["month"])], row)
        product_of[row["product"]] = row["category"]
        prices_by_month_product[(row["month"], row["product"])].append(row["unit_price"])
        units_by_month_product[(row["month"], row["product"])] += row["quantity"]
        revenue_by_month_product[(row["month"], row["product"])] += row["revenue"]
        if row["profit"] < 0:
            clearance.append(row)

    revenue_total = total["revenue"]
    months = months_in_period()

    # --- price versus volume -------------------------------------------------
    # Re-price every month's units at that product's own opening price for the
    # period. Whatever is left over between that and the actual revenue is price
    # movement; the rest is volume and mix.
    opening_price: dict[str, float] = {}
    for month in months:
        for product in sorted(product_of):
            if product in opening_price:
                continue
            prices = prices_by_month_product.get((month, product))
            if prices:
                opening_price[product] = statistics.median(prices)
    baseline_by_month = {}
    for month in months:
        baseline_by_month[month] = money(sum(
            units * opening_price.get(product, 0.0)
            for (m, product), units in units_by_month_product.items() if m == month))

    first, last = months[0], months[-1]
    decomposition = {
        "first_month": first,
        "last_month": last,
        "actual_revenue_first": money(by_month[first]["revenue"]),
        "actual_revenue_last": money(by_month[last]["revenue"]),
        "at_opening_prices_first": baseline_by_month[first],
        "at_opening_prices_last": baseline_by_month[last],
        "total_growth": money(by_month[last]["revenue"] - by_month[first]["revenue"]),
        "price_effect": money(by_month[last]["revenue"] - baseline_by_month[last]),
        "volume_and_mix_effect": money(baseline_by_month[last] - baseline_by_month[first]),
        # Each effect against the opening month's revenue. Dividing the price
        # effect by the net change instead printed -233% for a component that
        # added money, because the two effects are opposite in sign and the net
        # is smaller than either of them.
        "price_effect_pct_of_opening": round(
            (by_month[last]["revenue"] - baseline_by_month[last])
            / by_month[first]["revenue"] * 100, 1),
        "volume_and_mix_pct_of_opening": round(
            (baseline_by_month[last] - baseline_by_month[first])
            / by_month[first]["revenue"] * 100, 1),
        "net_change_pct_of_opening": round(
            (by_month[last]["revenue"] - by_month[first]["revenue"])
            / by_month[first]["revenue"] * 100, 1),
    }

    # --- price movement on the biggest lines ---------------------------------
    price_movement = []
    early_months, late_months = set(months[:3]), set(months[-3:])
    early_by_product: dict[str, list[float]] = defaultdict(list)
    late_by_product: dict[str, list[float]] = defaultdict(list)
    for (month, product), prices in prices_by_month_product.items():
        if month in early_months:
            early_by_product[product].extend(prices)
        elif month in late_months:
            late_by_product[product].extend(prices)
    for product in sorted(product_of):
        early = early_by_product.get(product, [])
        late = late_by_product.get(product, [])
        if len(early) >= 20 and len(late) >= 20:
            e, l = statistics.median(early), statistics.median(late)
            price_movement.append({
                "product": product,
                "category": product_of[product],
                "opening_median_price": money(e),
                "closing_median_price": money(l),
                "change_pct": round((l - e) / e * 100, 1) if e else 0.0,
                "units": by_product[product]["units"],
            })
    price_movement.sort(key=lambda p: -p["change_pct"])

    # --- channel shift across the year ---------------------------------------
    halves = {"first_half": months[:6], "second_half": months[6:]}
    channel_shift = {}
    for label, window in halves.items():
        window_revenue = sum(by_month[m]["revenue"] for m in window)
        channel_shift[label] = {
            "revenue": money(window_revenue),
            "by_channel": {
                channel: {
                    "revenue": money(sum(by_month_channel[(m, channel)]["revenue"] for m in window)),
                    "share_pct": round(sum(by_month_channel[(m, channel)]["revenue"] for m in window)
                                       / window_revenue * 100, 2) if window_revenue else 0.0,
                } for channel in sorted({c for _, c in by_month_channel})
            },
        }
    for label, window in halves.items():
        digital = sum(by_month_channel[(m, c)]["revenue"] for m in window
                      for c in ("Online", "WhatsApp", "Marketplace"))
        window_revenue = sum(by_month[m]["revenue"] for m in window)
        channel_shift[label]["digital_share_pct"] = round(
            digital / window_revenue * 100, 2) if window_revenue else 0.0

    # --- weekday shape --------------------------------------------------------
    dow_names = ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday"]
    weekday = [finish(by_dow[i], revenue_total) | {"day": dow_names[i]} for i in range(7)]
    weekend = blank_group()
    weekday_bucket = blank_group()
    for i in range(7):
        for k, v in by_dow[i].items():
            (weekend if i >= 5 else weekday_bucket)[k] += v

    # --- product concentration -------------------------------------------------
    products = [finish(v, revenue_total) | {"product": p, "category": product_of[p]}
                for p, v in by_product.items()]
    products.sort(key=lambda p: -p["revenue"])
    top10_revenue = sum(p["revenue"] for p in products[:10])
    concentration = {
        "products_sold": len(products),
        "top_10_revenue_share_pct": round(top10_revenue / revenue_total * 100, 2),
        "top_10": [{k: p[k] for k in ("product", "category", "revenue", "profit",
                                      "margin_pct", "units", "revenue_share_pct")}
                   for p in products[:10]],
        "bottom_5_by_profit": [{k: p[k] for k in ("product", "category", "revenue", "profit",
                                                   "margin_pct", "units")}
                               for p in sorted(products, key=lambda p: p["profit"])[:5]],
        "loss_making_products": sum(1 for p in products if p["profit"] < 0),
    }

    # --- clearance trading ------------------------------------------------------
    clearance_summary = {
        "lines": len(clearance),
        "units": sum(r["quantity"] for r in clearance),
        "revenue": money(sum(r["revenue"] for r in clearance)),
        "loss": money(sum(r["profit"] for r in clearance)),
        "categories": sorted({r["category"] for r in clearance}),
        "note": "Sold below cost on purpose. Retained by the cleaning rules and "
                "reported here so the margin figures are not quietly inflated.",
    }

    # --- category by month, for the trend chart ---------------------------------
    category_month = {}
    for category in sorted(by_category):
        category_month[category] = {
            m: money(by_category_month[(category, m)]["revenue"]) for m in months}

    best_month = max(months, key=lambda m: by_month[m]["revenue"])
    worst_month = min(months, key=lambda m: by_month[m]["revenue"])
    categories = [finish(v, revenue_total) | {"category": c}
                  for c, v in sorted(by_category.items(), key=lambda kv: -kv[1]["revenue"])]
    outlets = [finish(v, revenue_total) | {"location": l} for l, v in
               sorted(by_outlet.items(), key=lambda kv: -kv[1]["revenue"])]
    cities = [finish(v, revenue_total) | {"city": c} for c, v in
              sorted(by_city.items(), key=lambda kv: -kv[1]["revenue"])]
    channels = [finish(v, revenue_total) | {"channel": c} for c, v in
                sorted(by_channel.items(), key=lambda kv: -kv[1]["revenue"])]

    monthly = []
    for m in months:
        entry = finish(by_month[m], revenue_total)
        entry["month"] = m
        entry["label"] = dt.date.fromisoformat(m + "-01").strftime("%b %Y")
        entry["at_opening_prices"] = baseline_by_month[m]
        monthly.append(entry)

    result = {
        "meta": {
            "generated_at": dt.datetime.now(dt.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ"),
            "source": "data/cleaned_transactions.csv",
            "source_sha16": sha16(CLEAN),
            "period_start": PERIOD_START.isoformat(),
            "period_end": PERIOD_END.isoformat(),
            "business": "Savannah Mart",
            "synthetic": True,
            "rows": len(rows),
        },
        "totals": finish(total) | {
            "revenue_total": money(revenue_total),
            "distinct_products": len(by_product),
            "distinct_outlets": len(by_outlet),
            "distinct_cities": len(by_city),
            "sales_days": len({r["transaction_date"] for r in rows}),
            "transactions_per_trading_day": round(len(rows) / len({r["transaction_date"] for r in rows}), 1),
        },
        "monthly": monthly,
        "categories": categories,
        "outlets": outlets,
        "cities": cities,
        "channels": channels,
        "products": products,
        "weekday": weekday,
        "weekend_vs_weekday": {
            "weekend": finish(weekend, revenue_total),
            "weekday": finish(weekday_bucket, revenue_total),
        },
        "decomposition": decomposition,
        "price_movement": price_movement,
        "channel_shift": channel_shift,
        "concentration": concentration,
        "clearance": clearance_summary,
        "category_month_revenue": category_month,
        "best_month": {"month": best_month, "revenue": money(by_month[best_month]["revenue"])},
        "worst_month": {"month": worst_month, "revenue": money(by_month[worst_month]["revenue"])},
    }
    return result


def markdown(a: dict) -> list[str]:
    t = a["totals"]
    lines = ["# Analysis summary — Savannah Mart", ""]
    lines.append(f"Period {a['meta']['period_start']} to {a['meta']['period_end']}. "
                 f"{t['transactions']:,} transactions from `data/cleaned_transactions.csv` "
                 f"(sha256 first 16 hex `{a['meta']['source_sha16']}`).")
    lines.append("")
    lines.append("The business is fictional and the data is synthetic. Every figure below is")
    lines.append("recomputed by `tools/analyse.py` from the cleaned rows and is the oracle the")
    lines.append("workbook is graded against.")
    lines.append("")
    lines.append("## Headline")
    lines.append("")
    lines.append("| measure | value |")
    lines.append("| --- | ---: |")
    lines.append(f"| Revenue | NGN {t['revenue']:,.2f} |")
    lines.append(f"| Cost of sales | NGN {t['cost']:,.2f} |")
    lines.append(f"| Gross profit | NGN {t['profit']:,.2f} |")
    lines.append(f"| Gross margin | {t['margin_pct']:.2f}% |")
    lines.append(f"| Transactions | {t['transactions']:,} |")
    lines.append(f"| Units sold | {t['units']:,} |")
    lines.append(f"| Average basket | NGN {t['avg_basket']:,.2f} |")
    lines.append(f"| Average items per transaction | {t['avg_items']:.2f} |")
    lines.append(f"| Trading days | {t['sales_days']} |")
    lines.append(f"| Transactions per trading day | {t['transactions_per_trading_day']} |")
    lines.append("")
    lines.append("## By month")
    lines.append("")
    lines.append("| month | transactions | units | revenue | profit | margin % | at opening prices |")
    lines.append("| --- | ---: | ---: | ---: | ---: | ---: | ---: |")
    for m in a["monthly"]:
        lines.append(f"| {m['label']} | {m['transactions']:,} | {m['units']:,} | "
                     f"{m['revenue']:,.2f} | {m['profit']:,.2f} | {m['margin_pct']:.2f} | "
                     f"{m['at_opening_prices']:,.2f} |")
    lines.append("")
    lines.append("## By category")
    lines.append("")
    lines.append("| category | revenue | share % | profit | margin % | transactions |")
    lines.append("| --- | ---: | ---: | ---: | ---: | ---: |")
    for c in a["categories"]:
        lines.append(f"| {c['category']} | {c['revenue']:,.2f} | {c['revenue_share_pct']:.2f} | "
                     f"{c['profit']:,.2f} | {c['margin_pct']:.2f} | {c['transactions']:,} |")
    lines.append("")
    lines.append("## By outlet")
    lines.append("")
    lines.append("| outlet | revenue | share % | profit | margin % | avg basket |")
    lines.append("| --- | ---: | ---: | ---: | ---: | ---: |")
    for o in a["outlets"]:
        lines.append(f"| {o['location']} | {o['revenue']:,.2f} | {o['revenue_share_pct']:.2f} | "
                     f"{o['profit']:,.2f} | {o['margin_pct']:.2f} | {o['avg_basket']:,.2f} |")
    lines.append("")
    lines.append("## By channel")
    lines.append("")
    lines.append("| channel | revenue | share % | profit | margin % | avg basket | avg items |")
    lines.append("| --- | ---: | ---: | ---: | ---: | ---: | ---: |")
    for c in a["channels"]:
        lines.append(f"| {c['channel']} | {c['revenue']:,.2f} | {c['revenue_share_pct']:.2f} | "
                     f"{c['profit']:,.2f} | {c['margin_pct']:.2f} | {c['avg_basket']:,.2f} | "
                     f"{c['avg_items']:.2f} |")
    lines.append("")
    d = a["decomposition"]
    lines.append("## Movement: price or volume?")
    lines.append("")
    lines.append("Every month's units re-priced at the opening median price for that product.")
    lines.append("Each effect is shown against the opening month's revenue, since the two")
    lines.append("effects run in opposite directions and the net is smaller than either.")
    lines.append("")
    lines.append("```")
    lines.append(f"revenue {d['first_month']}                NGN {d['actual_revenue_first']:>16,.2f}")
    lines.append(f"revenue {d['last_month']}                NGN {d['actual_revenue_last']:>16,.2f}")
    lines.append(f"net change                         NGN {d['total_growth']:>16,.2f}"
                 f"  ({d['net_change_pct_of_opening']:+.1f}% of opening)")
    lines.append(f"  of which price movement          NGN {d['price_effect']:>16,.2f}"
                 f"  ({d['price_effect_pct_of_opening']:+.1f}% of opening)")
    lines.append(f"  of which volume and mix          NGN {d['volume_and_mix_effect']:>16,.2f}"
                 f"  ({d['volume_and_mix_pct_of_opening']:+.1f}% of opening)")
    lines.append("```")
    lines.append("")
    lines.append("## Channel shift")
    lines.append("")
    for label in ("first_half", "second_half"):
        h = a["channel_shift"][label]
        lines.append(f"- {label.replace('_', ' ')}: revenue NGN {h['revenue']:,.2f}, "
                     f"digital channels {h['digital_share_pct']:.2f}% of it")
        for channel, v in sorted(h["by_channel"].items(), key=lambda kv: -kv[1]["revenue"]):
            lines.append(f"    - {channel}: {v['share_pct']:.2f}%")
    lines.append("")
    c = a["concentration"]
    lines.append("## Product concentration")
    lines.append("")
    lines.append(f"- {c['products_sold']} products sold; the top 10 account for "
                 f"{c['top_10_revenue_share_pct']:.2f}% of revenue.")
    lines.append(f"- {c['loss_making_products']} products ended the period with negative gross profit.")
    lines.append("")
    lines.append("| product | category | revenue | share % | margin % |")
    lines.append("| --- | --- | ---: | ---: | ---: |")
    for p in c["top_10"]:
        lines.append(f"| {p['product']} | {p['category']} | {p['revenue']:,.2f} | "
                     f"{p['revenue_share_pct']:.2f} | {p['margin_pct']:.2f} |")
    lines.append("")
    cl = a["clearance"]
    lines.append("## Clearance trading retained")
    lines.append("")
    lines.append(f"- {cl['lines']} lines sold below cost, {cl['units']} units, "
                 f"revenue NGN {cl['revenue']:,.2f}, loss NGN {abs(cl['loss']):,.2f}.")
    lines.append(f"- Categories: {', '.join(cl['categories'])}.")
    lines.append("")
    w = a["weekend_vs_weekday"]
    lines.append("## Weekend against weekday")
    lines.append("")
    lines.append(f"- Weekend (Sat, Sun): {w['weekend']['transactions']:,} transactions, "
                 f"NGN {w['weekend']['revenue']:,.2f}, average basket NGN "
                 f"{w['weekend']['avg_basket']:,.2f}")
    lines.append(f"- Weekday: {w['weekday']['transactions']:,} transactions, "
                 f"NGN {w['weekday']['revenue']:,.2f}, average basket NGN "
                 f"{w['weekday']['avg_basket']:,.2f}")
    lines.append("")
    return lines


def main() -> int:
    if not os.path.exists(CLEAN):
        print(f"REFUSED: {CLEAN} does not exist. Run tools/clean_transactions.py first.",
              file=sys.stderr)
        return 2
    rows = load()
    result = analyse(rows)

    # internal consistency: the parts have to add up to the whole, in three
    # independent groupings, or the aggregation is wrong.
    checks = []
    for key, table, field in (("month", "monthly", "month"), ("category", "categories", "category"),
                              ("outlet", "outlets", "location"), ("channel", "channels", "channel"),
                              ("city", "cities", "city")):
        part_revenue = money(sum(r["revenue"] for r in result[table]))
        part_profit = money(sum(r["profit"] for r in result[table]))
        part_rows = sum(r["transactions"] for r in result[table])
        ok = (abs(part_revenue - result["totals"]["revenue"]) <= 0.05
              and abs(part_profit - result["totals"]["profit"]) <= 0.05
              and part_rows == result["totals"]["transactions"])
        checks.append((key, ok, part_revenue, part_rows))
        print(f"{'PASS' if ok else 'FAIL'} | grouped by {key}: revenue {part_revenue:,.2f}, "
              f"{part_rows:,} rows")
    product_revenue = money(sum(p["revenue"] for p in result["products"]))
    ok = abs(product_revenue - result["totals"]["revenue"]) <= 0.05
    checks.append(("product", ok, product_revenue, len(rows)))
    print(f"{'PASS' if ok else 'FAIL'} | grouped by product: revenue {product_revenue:,.2f}")

    if not all(c[1] for c in checks):
        print("REFUSED: aggregations do not reconcile to the totals", file=sys.stderr)
        return 1

    os.makedirs(os.path.dirname(OUT_JSON), exist_ok=True)
    os.makedirs(os.path.dirname(OUT_MD), exist_ok=True)
    with open(OUT_JSON, "w", newline="\n", encoding="utf-8") as fh:
        json.dump(result, fh, indent=1, ensure_ascii=False)
        fh.write("\n")
    with open(OUT_MD, "w", newline="\n", encoding="utf-8") as fh:
        fh.write("\n".join(markdown(result)))

    t = result["totals"]
    print(f"rows {len(rows):,}  revenue NGN {t['revenue']:,.2f}  profit NGN {t['profit']:,.2f}  "
          f"margin {t['margin_pct']:.2f}%")
    print(f"wrote {os.path.relpath(OUT_JSON, HERE)} and {os.path.relpath(OUT_MD, HERE)}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
