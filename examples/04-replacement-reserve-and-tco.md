# 04 — Replacement reserve and total cost of ownership

A durable good is **prepaid consumption**. You pay for ten years of fridge in one
afternoon, then use it down. The replacement reserve turns that lump into a yearly
number.

## Core formulas

| Measure | Formula | Example |
|---|---|---|
| Annual reserve | `replacement cost / lifespan` | $1,699 / 10 = $169.90 |
| Monthly reserve | `annual reserve / 12` | $169.90 / 12 = $14.16 |
| Wear incurred | `replacement cost × age / lifespan` | $1,699 × 3 / 10 = $509.70 |
| Funded ratio | `reserve balance / wear incurred` | $1,000 / $509.70 = 196% |
| True monthly wear | `sum(annual reserves) / 12` | $992 / 12 = $82.67 |

The **funded ratio** is the useful check: a reserve balance means nothing without
the age of the thing it is meant to replace. A $1,000 reserve is strong for a new
fridge and weak for a fifteen-year-old one.

## Public examples

### The Replacement Reserve Rule

A household version of a condominium reserve study: list the big items, divide
replacement cost by expected life, and compare the reserve to wear already
incurred.

- Explanation and calculator:
  <https://investorshandbook-newsletter-c72f94.beehiiv.com/p/weekly-framework-12-your-budget-is-missing-its-biggest-expense>

Borrow:

- replacement cost, not purchase price
- expected years of use
- age of the item
- funded ratio, not just a balance

### HOA reserve studies

Condominium reserve studies are the professional version: a component list, a
replacement year, a current cost and an annual allowance.

- CMHC replacement reserve guide:
  <https://assets.cmhc-schl.gc.ca/sf/project/archive/publications_3/replacement_reserve_guide_for_social_housing_sponsors_en.pdf>
- Fannie Mae replacement reserve:
  <https://mfguide.fanniemae.com/node/3416>
- Example reserve study in Excel:
  <https://johnrose-glass.com/blogs/composing-a-reserves-study>

This is overkill for a household, but the structure is right: **component,
quantity, current cost, useful life, annual contribution**.

### Total cost of ownership

TCO adds running costs to the purchase price:

```text
TCO = acquisition + operating + maintenance + disposal − residual value
```

- Spendflo template:
  <https://www.spendflo.com/template/total-cost-of-ownership-template>
- Fleet TCO worksheet:
  <https://fleetopsclub.com/resources/total-cost-of-ownership-worksheet>

For a household, the important part is not the spreadsheet; it is the reminder
that a cheap appliance with high running costs can cost more than an expensive
efficient one.

## Worked example

| Item | Replacement | Lifespan | Annual reserve | Age | Wear incurred |
|---|---:|---:|---:|---:|---:|
| Fridge | $1,699 | 10 | $169.90 | 3 | $509.70 |
| Washing machine | $999 | 10 | $99.90 | 2 | $199.80 |
| Dishwasher | $1,499 | 10 | $149.90 | 4 | $599.60 |
| Vacuum | $699 | 15 | $46.60 | 3 | $139.80 |
| Laptop | $2,000 | 7 | $285.71 | 2 | $571.43 |
| Phone | $1,200 | 5 | $240.00 | 1 | $240.00 |
| **Total** |  |  | **$992.01** |  | **$2,260.33** |

With a $1,000 reserve, the funded ratio is `1,000 / 2,260 = 44%` — “catching up”,
not “funded”. The annual reserve is the pace of new wear; the gap is the catch-up.

## How it maps to the workbook

- `Price` (G) → replacement cost
- `Lifespan` (N) → expected years
- `Yearly cost` (J) → annual reserve
- Add `Age` and `Reserve balance` if you want a funded ratio
- `Keep` rows → the reserve is the replacement plan
- `Replace` rows → the reserve is already being spent

The appliance and furniture sheet already uses this logic. The same formula works
for a mattress, a bike, a coat or a pair of boots.

## Pitfalls

- **Purchase price instead of replacement cost.** A 2020 price is not a 2026
  replacement.
- **Ignoring inflation.** A 3% annual allowance is a reasonable first pass for
  long-lived items.
- **Repair vs replace.** A repair costing more than half a replacement is usually
  a replacement decision.
- **Reserving for everything.** A $20 kettle does not need a reserve; the annual
  noise is worse than the cost.
- **A reserve that is not actually saved.** The number is an allowance, not a
  bank balance. If you want the funded ratio, move the money.
- **Lifespan optimism.** Use the realistic life, not the warranty.
