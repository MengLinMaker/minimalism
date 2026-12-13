# 02 — Consumables and cadence

This section answers **what you use each year**. It is the flow half of the
workbook: pack size, unit price, annual usage, reorder cadence.

## Three public approaches

### 1. Pantry and prepper inventories

These are the most developed consumable trackers. They separate quantity on
hand, par level and reorder point, and they track expiry.

- BeaglePrep prepper inventory:
  <https://beagleprep.com/prepper-inventory-spreadsheet>
- Spreadsheet Daddy pantry inventory:
  <https://spreadsheetdaddy.com/templates/pantry-inventory-spreadsheet>
- Sheetrix food inventory:
  <https://sheetrix.com/templates/food-inventory-spreadsheet>

What to borrow:

- quantity on hand
- par level / reorder point
- unit cost
- expiry or best-before
- one row per product, not per purchase

### 2. The annual household budget

Annual budget templates handle frequency: weekly, fortnightly, monthly,
quarterly, annually. That is the same problem as “one 4.25 g lip balm every ten
weeks”.

- Moneysmart budget planner: <https://moneysmart.gov.au/budgeting/budget-planner>
- ATO personal living expenses worksheet:
  <https://www.ato.gov.au/calculators-and-tools/audits-personal-living-expenses>
- FinancialAha annual planner:
  <https://www.financialaha.com/free-spreadsheet-templates/personal-budgeting/annual-budget-planner>

### 3. The detail sheet itself

The workbook already has the right columns. The job is to fill them honestly.

| Column | Meaning | Formula | Example |
|---|---|---|---|
| F | Pack size | — | 0.00425 kg (4.25 g) |
| G | Price | — | $7.45 |
| H | Unit price | `G / F` | $1,752.94/kg |
| I | Annual usage | — | 0.02 kg/year |
| J | Yearly cost | `H * I` | $35.06 |
| K | Best price | — | $4.39 |
| L | Discounted unit | `K / F` | $1,032.94/kg |
| M | Discounted yearly | `L * I` | $20.66 |

## Worked examples

### Lip balm

- Pack: 4.25 g, $7.45; best price $4.39.
- Annual usage: 20 g (about five tubes).
- Full cost: `7.45 / 0.00425 × 0.02 = $35.06`.
- Best-price cost: `4.39 / 0.00425 × 0.02 = $20.66`.

### Toothpaste

- Pack: 210 g, $5.00; best price $4.00.
- Annual usage: 400 g (about two tubes).
- Full cost: `5 / 0.21 × 0.4 = $9.52`.
- Best-price cost: `4 / 0.21 × 0.4 = $7.62`.

### Toilet paper

- Pack: 24 rolls, $10.00.
- Annual usage: 72 rolls (three packs).
- Unit price is per roll, not per kg: `10 / 24 = $0.4167/roll`.
- Yearly cost: `0.4167 × 72 = $30.00`.

### Laundry powder

- Pack: 10 kg, $69.00; best price $55.00.
- Annual usage: 3 kg.
- Full cost: `69 / 10 × 3 = $20.70`.
- Best-price cost: `55 / 10 × 3 = $16.50`.

## Cadence vs annual usage

They are different tools:

- **Cadence** is a trigger: “buy toothpaste every four months”.
- **Annual usage** is a budget: “400 g per year”.

Use cadence for the shopping reminder and annual usage for the cost. If you use
both, make sure they agree: `annual usage = pack size × (12 / cadence months)`.

## Best-price tracker

Column K is a **record**, not a live price. It should hold the lowest reliable
price you have seen, with the source and date in the notes. Do not update it every
time the shelf price moves; update it when you find a genuinely better low.

## Shared items

Some consumables scale with people, some do not:

- personal: toothpaste, soap, sunscreen, lip balm
- shared: toilet paper, laundry powder, cleaning products, food
- fixed: HEPA filter, appliance parts

For now, the workbook uses one people multiplier on the total. If you later add a
`Sharing` field, use the model in
[03-household-budget-and-scaling.md](03-household-budget-and-scaling.md).

## Pitfalls

- **Pack price instead of unit price.** A $7.45 balm can be cheaper per gram than
  a $6.50 balm if the pack sizes differ.
- **Annual usage guessed from receipts.** Receipts show purchases, not use. Use a
  week or a month of real consumption and multiply.
- **Overcounting shared items.** Two people do not use exactly twice the toilet
  paper or cleaning spray.
- **Treating the best price as current.** It is a historical low; the current
  shelf price may be higher.
- **Tracking expiry for everything.** Useful for food and sunscreen; pointless
  for laundry powder.
