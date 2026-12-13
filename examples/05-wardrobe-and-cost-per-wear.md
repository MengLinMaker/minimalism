# 05 — Wardrobe and cost per wear

Clothing is a stock of durables with a wear rate. The wardrobe sheet already
handles replacement cost and lifespan; cost per wear (CPW) adds the actual-use
check.

## Public examples

- **Style Apotheca wardrobe tracking spreadsheet** — free, tracks wears and CPW:
  <https://www.styleapotheca.com/blog/2020/9/3/tracking-my-closet-with-a-wardrobe-inventory-spreadsheet>
- **Airtable wardrobe inventory and outfit log** — items, outfits, wear counts:
  <https://www.airtable.com/universe/expTICh5Zt2uymkG1/wardrobe-inventory-and-outfit-log>
- **Autum Love wardrobe inventory** — category, brand, cost, condition:
  <https://www.autumlove.com/wardrobe-inventory-spreadsheet>
- **Loggd cost-per-wear calculator** — quick CPW without a spreadsheet:
  <https://loggd.life/tools/cost-per-wear-calculator>

## Fields

| Field | Why | Example |
|---|---|---|
| Item | Name | Jeans |
| Category | Type | Bottoms |
| Price | What you paid | $150 |
| Purchase date | Age | 2025-06 |
| Wears | Actual use | 150 |
| CPW | `price / wears` | $1.00 |
| Condition | Keep / replace | Good |
| Resale value | Exit value | $30 |
| Lifespan | Replacement planning | 7 years |

## Formulas

```text
CPW = (price + alterations + care) / wears
annual reserve = price / lifespan
target wears = price / acceptable CPW
```

CPW and annual reserve answer different questions:

- **CPW** measures how well you used the thing you bought.
- **Annual reserve** measures what it costs to keep the slot filled.

A coat can be $3/wear and still a good annual reserve; a $10 shirt worn twice is
a bad CPW and a bad reserve.

## Worked example

| Item | Price | Wears | CPW | Lifespan | Annual reserve |
|---|---:|---:|---:|---:|---:|
| Jeans | $150 | 150 | $1.00 | 7 | $21.43 |
| Shirt | $30 | 5 | $6.00 | 7 | $4.29 |
| Coat | $300 | 100 | $3.00 | 10 | $30.00 |
| Shoes | $180 | 200 | $0.90 | 5 | $36.00 |

The shirt has a worse CPW than the coat despite costing less. That is the point:
price is not value.

## How it maps to the workbook

- `Price` (G) → purchase price
- `Lifespan` (N) → expected years
- `Yearly cost` (J) → annual reserve
- `Status` (O) → Keep / Replace
- `Quantity to buy` (P) → one-off replacement

CPW is optional. If you add it, put `Wears` and `CPW` in spare columns; do not
change the reserve formulas.

## Pitfalls

- **Tracking every wear is a chore.** Estimate from a two-week sample, or track
  only the expensive items.
- **CPW ignores joy, fit and suitability.** A cheap item worn often can still be
  a bad purchase if you dislike it.
- **Using CPW to justify a purchase.** “It will be $1/wear” assumes wears you have
  not done yet.
- **Ignoring resale.** A $300 coat sold for $150 has a $150 net cost.
- **Replacing on style, not wear.** The reserve is for worn-out, not bored.
