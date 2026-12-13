# 06 — Schema and formulas

A merged schema that covers the inventory, the consumption budget and the
replacement reserve. Not every field is needed for every row; the table says
which are optional.

## Fields

### Identity and state

| Field | Applies to | Values | Example |
|---|---|---|---|
| `item` | all | Product name + size | Burt's Bees Beeswax Lip Balm 4.25 g |
| `category` | all | From `categories.md` | Personal care |
| `subcategory` | all | Type, not role | Consumables |
| `state` | all | `keep` / `replace` / `need` / `idea` | `keep` |
| `qty` | all | How many the list calls for | 1 |
| `use_case` | replace/need | Why the slot exists | Daily lip care |
| `spec_criteria` | replace/need | What “good” means | Occlusive, no petrolatum, pocket size |
| `options` | replace/need | Shortlist while `ready: no` | Burt's Bees; Dermal Therapy |
| `ready` | replace/need | `yes` / `no` | `yes` |
| `budget` | replace/need | Price band, not a precise figure | $5–10 |
| `restock_cadence` | consumables | Duration between purchases | 10 weeks |
| `tags` | all | Roles and contexts | `carry: travel`, `season: winter` |
| `notes` | all | Free text | Best price seen at Chemist Warehouse |

### Budget

| Field | Applies to | Formula / values | Example |
|---|---|---|---|
| `type` | all | `consumable` / `durable` / `service` / `digital` | `consumable` |
| `sharing` | all | `personal` / `shared` / `fixed` | `personal` |
| `pack_size` | consumables | kg, L or units | 0.00425 kg |
| `price` | all | Full or shelf price | $7.45 |
| `best_price` | consumables/durables | Lowest reliable price seen | $4.39 |
| `annual_usage` | consumables | kg, L or units per year | 0.02 kg |
| `lifespan_years` | durables | Expected years of use | 10 |
| `annual_cost` | consumables | `price / pack_size × annual_usage` | $35.06 |
| `annual_reserve` | durables | `price / lifespan_years` | $169.90 |
| `age_years` | durables | Age now | 3 |
| `reserve_balance` | durables | Money actually set aside | $1,000 |

### Optional analysis

| Field | Formula | Use |
|---|---|---|
| `unit_price` | `price / pack_size` | Compare pack sizes |
| `discounted_unit` | `best_price / pack_size` | Compare best prices |
| `discounted_annual` | `discounted_unit × annual_usage` | Best-price budget |
| `wear_incurred` | `price × age_years / lifespan_years` | Funded ratio |
| `funded_ratio` | `reserve_balance / wear_incurred` | Reserve health |
| `cpw` | `(price + alterations + care) / wears` | Wardrobe value |
| `household_cost` | `annual_cost × people` | Conservative upper bound |

## Formula notes

- Keep **pack size** and **annual usage** in the same unit. A 4.25 g balm is
  `0.00425 kg`; 20 g/year is `0.02 kg`.
- Use **unit price** for comparisons, never pack price.
- `best_price` is a record, not a live feed. Put the source and date in `notes`.
- `annual_reserve` is an allowance, not a bank balance. Add `reserve_balance` only
  if you actually set money aside.
- `household_cost` multiplies everything for now; it overstates durables. Label it
  as an upper bound.

## Sample rows

| Item | Type | Sharing | Pack | Price | Best | Annual | Lifespan | Annual cost | Reserve |
|---|---|---|---:|---:|---:|---:|---:|---:|---:|
| Lip balm | consumable | personal | 0.00425 kg | $7.45 | $4.39 | 0.02 kg | — | $35.06 | — |
| Toothpaste | consumable | personal | 0.21 kg | $5.00 | $4.00 | 0.4 kg | — | $9.52 | — |
| CeraVe 1 L | consumable | personal | 1 L | $39.00 | $26.00 | 1 L | — | $39.00 | — |
| Sunscreen 200 ml | consumable | shared | 0.2 L | $15.99 | $10.75 | 2 L | — | $159.90 | — |
| Goat milk soap | consumable | personal | 0.2 kg | $5.00 | $5.00 | 1 kg | — | $25.00 | — |
| Laundry powder | consumable | shared | 10 kg | $69.00 | $55.00 | 3 kg | — | $20.70 | — |
| Fridge | durable | fixed | 1 | $1,699 | — | 1 | 10 | — | $169.90 |
| Jeans | durable | personal | 1 | $150 | — | 1 | 7 | — | $21.43 |

## CSV shape

```csv
item,category,subcategory,state,type,sharing,pack_size,price,best_price,annual_usage,lifespan_years,annual_cost,annual_reserve,notes
Lip balm,Personal care,Consumables,keep,consumable,personal,0.00425,7.45,4.39,0.02,,35.06,,Burt's Bees 4.25g
Toothpaste,Personal care,Consumables,keep,consumable,personal,0.21,5.00,4.00,0.40,,9.52,,Colgate 210g
CeraVe 1L,Personal care,Consumables,keep,consumable,personal,1,39.00,26.00,1,,39.00,,Daily Moisturising Lotion
Sunscreen,Personal care,Consumables,keep,consumable,shared,0.2,15.99,10.75,2,,159.90,,Sensitive Protect 200ml
Goat milk soap,Personal care,Consumables,keep,consumable,personal,0.2,5.00,5.00,1,,25.00,,200g bar
Laundry powder,Household,Consumables,keep,consumable,shared,10,69.00,55.00,3,,20.70,,Euca concentrate
Fridge,Home & household,Appliances,keep,durable,fixed,1,1699,,,,,169.90,Bosch/Mitsubishi
Jeans,Clothing & footwear,Bottoms,keep,durable,personal,1,150,,,7,,21.43,Replacement reserve
```

## Naming rules

- Product name + size, e.g. “Burt's Bees Beeswax Lip Balm 4.25 g”.
- ISO dates: `2026-12-11`.
- AUD, no currency symbols in numeric cells.
- One category vocabulary, from `categories.md`.
- One row per item; secondary uses are tags.
- Keep the link to the exact product, not the homepage.

## Adding a category

1. Add it to `categories.md` only when it has rows.
2. Add the detail rows in the appropriate sheet.
3. Add a `SUMIFS` line to the category summary.
4. Add the line to the total summary.
5. Check the scaling field and the lifespan.
6. Recalculate totals and compare the delta with the previous total.

## Pitfalls

- Mixing units: grams with kilograms, millilitres with litres.
- Using the pack price instead of the unit price.
- Putting a regular price in the `best_price` column.
- Forgetting a lifespan on a durable.
- Multiplying a shared item by the same factor as a personal one.
- Adding fields faster than you fill them. A smaller sheet that is current beats a
  comprehensive sheet that is stale.
