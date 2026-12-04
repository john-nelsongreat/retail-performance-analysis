# Analysis summary — Savannah Mart

Period 2025-12-01 to 2026-11-30. 50,140 transactions from `data/cleaned_transactions.csv` (sha256 first 16 hex `cc89005f971e5ab5`).

The business is fictional and the data is synthetic. Every figure below is
recomputed by `tools/analyse.py` from the cleaned rows and is the oracle the
workbook is graded against.

## Headline

| measure | value |
| --- | ---: |
| Revenue | NGN 340,633,736.13 |
| Cost of sales | NGN 287,998,081.83 |
| Gross profit | NGN 52,635,654.30 |
| Gross margin | 15.45% |
| Transactions | 50,140 |
| Units sold | 90,795 |
| Average basket | NGN 6,793.65 |
| Average items per transaction | 1.81 |
| Trading days | 365 |
| Transactions per trading day | 137.4 |

## By month

| month | transactions | units | revenue | profit | margin % | at opening prices |
| --- | ---: | ---: | ---: | ---: | ---: | ---: |
| Dec 2025 | 5,522 | 10,085 | 34,520,900.00 | 4,968,080.00 | 14.39 | 34,520,900.00 |
| Jan 2026 | 3,766 | 6,927 | 24,265,844.57 | 3,501,646.89 | 14.43 | 23,862,000.00 |
| Feb 2026 | 3,642 | 6,661 | 23,421,420.00 | 3,513,888.45 | 15.00 | 22,661,650.00 |
| Mar 2026 | 4,129 | 7,519 | 26,807,535.23 | 4,033,363.24 | 15.05 | 25,479,050.00 |
| Apr 2026 | 4,027 | 7,251 | 26,125,718.52 | 3,973,566.92 | 15.21 | 24,428,000.00 |
| May 2026 | 4,119 | 7,329 | 27,800,889.34 | 4,245,733.75 | 15.27 | 25,566,100.00 |
| Jun 2026 | 3,907 | 7,001 | 26,758,251.02 | 4,070,427.43 | 15.21 | 24,185,150.00 |
| Jul 2026 | 4,096 | 7,287 | 28,578,456.27 | 4,444,173.02 | 15.55 | 25,417,100.00 |
| Aug 2026 | 3,878 | 7,050 | 27,746,186.45 | 4,288,124.87 | 15.45 | 24,231,550.00 |
| Sep 2026 | 4,397 | 8,034 | 31,316,806.24 | 5,393,689.17 | 17.22 | 27,426,350.00 |
| Oct 2026 | 4,301 | 7,855 | 31,074,341.24 | 4,987,642.61 | 16.05 | 26,320,550.00 |
| Nov 2026 | 4,356 | 7,796 | 32,217,387.25 | 5,215,317.95 | 16.19 | 26,850,000.00 |

## By category

| category | revenue | share % | profit | margin % | transactions |
| --- | ---: | ---: | ---: | ---: | ---: |
| Staples | 90,589,924.50 | 26.59 | 11,298,185.62 | 12.47 | 10,215 |
| Home & Electrical | 79,737,340.00 | 23.41 | 12,724,954.41 | 15.96 | 6,975 |
| Baby & Child | 75,997,279.34 | 22.31 | 12,969,237.02 | 17.07 | 6,422 |
| Household Care | 42,716,486.39 | 12.54 | 6,369,231.32 | 14.91 | 9,317 |
| Personal Care | 23,463,560.62 | 6.89 | 4,548,779.50 | 19.39 | 6,833 |
| Groceries | 15,925,110.27 | 4.68 | 2,557,285.51 | 16.06 | 4,610 |
| Beverages | 12,204,035.01 | 3.58 | 2,167,980.92 | 17.76 | 5,768 |

## By outlet

| outlet | revenue | share % | profit | margin % | avg basket |
| --- | ---: | ---: | ---: | ---: | ---: |
| Savannah Mart Ikeja Galleria | 86,589,075.06 | 25.42 | 13,369,172.66 | 15.44 | 6,846.07 |
| Savannah Mart Lekki Phase 1 | 74,466,392.88 | 21.86 | 11,490,536.85 | 15.43 | 6,826.77 |
| Savannah Mart Wuse 2 | 69,017,588.22 | 20.26 | 10,652,592.14 | 15.43 | 6,841.55 |
| Savannah Mart GRA Port Harcourt | 58,342,283.75 | 17.13 | 9,017,835.76 | 15.46 | 6,759.62 |
| Savannah Mart Ring Road Ibadan | 52,218,396.22 | 15.33 | 8,105,516.89 | 15.52 | 6,639.34 |

## By channel

| channel | revenue | share % | profit | margin % | avg basket | avg items |
| --- | ---: | ---: | ---: | ---: | ---: | ---: |
| In-store | 226,842,588.97 | 66.59 | 34,970,685.12 | 15.42 | 6,812.70 | 1.82 |
| WhatsApp | 43,481,089.72 | 12.76 | 6,746,216.25 | 15.52 | 6,707.97 | 1.77 |
| Online | 39,851,307.44 | 11.70 | 6,187,109.42 | 15.53 | 6,942.74 | 1.79 |
| Phone delivery | 16,921,800.00 | 4.97 | 2,618,270.23 | 15.47 | 6,563.93 | 1.83 |
| Marketplace | 13,536,950.00 | 3.97 | 2,113,373.28 | 15.61 | 6,626.02 | 1.80 |

## Movement: price or volume?

Every month's units re-priced at the opening median price for that product.
Each effect is shown against the opening month's revenue, since the two
effects run in opposite directions and the net is smaller than either.

```
revenue 2025-12                NGN    34,520,900.00
revenue 2026-11                NGN    32,217,387.25
net change                         NGN    -2,303,512.75  (-6.7% of opening)
  of which price movement          NGN     5,367,387.25  (+15.5% of opening)
  of which volume and mix          NGN    -7,670,900.00  (-22.2% of opening)
```

## Channel shift

- first half: revenue NGN 162,942,307.66, digital channels 24.64% of it
    - In-store: 69.78%
    - WhatsApp: 11.33%
    - Online: 9.39%
    - Phone delivery: 5.58%
    - Marketplace: 3.92%
- second half: revenue NGN 177,691,428.47, digital channels 31.92% of it
    - In-store: 63.67%
    - WhatsApp: 14.08%
    - Online: 13.81%
    - Phone delivery: 4.41%
    - Marketplace: 4.03%

## Product concentration

- 44 products sold; the top 10 account for 60.33% of revenue.
- 0 products ended the period with negative gross profit.

| product | category | revenue | share % | margin % |
| --- | --- | ---: | ---: | ---: |
| Baby formula 900 g | Baby & Child | 32,686,319.34 | 9.60 | 13.40 |
| Gas cylinder refill 12.5 kg | Home & Electrical | 28,905,550.00 | 8.49 | 6.61 |
| Groundnut oil 5 L | Staples | 24,691,350.00 | 7.25 | 12.64 |
| Long-grain rice 5 kg | Staples | 22,741,100.00 | 6.68 | 11.08 |
| Rechargeable fan | Home & Electrical | 22,088,300.00 | 6.48 | 18.31 |
| School bag | Baby & Child | 18,767,500.00 | 5.51 | 22.19 |
| Baby diaper pack | Baby & Child | 18,365,200.00 | 5.39 | 17.23 |
| Kerosene 5 L | Household Care | 15,258,526.50 | 4.48 | 8.60 |
| Cookware pot 24 cm | Home & Electrical | 11,420,050.00 | 3.35 | 23.59 |
| Semovita 2 kg | Staples | 10,582,120.00 | 3.11 | 13.42 |

## Clearance trading retained

- 18 lines sold below cost, 30 units, revenue NGN 60,516.13, loss NGN 8,252.18.
- Categories: Baby & Child, Beverages, Groceries, Household Care, Personal Care, Staples.

## Weekend against weekday

- Weekend (Sat, Sun): 16,479 transactions, NGN 111,417,062.15, average basket NGN 6,761.15
- Weekday: 33,661 transactions, NGN 229,216,673.98, average basket NGN 6,809.56
