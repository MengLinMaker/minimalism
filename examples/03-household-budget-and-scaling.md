# 03 — Household budget and scaling

This section answers **what the year costs** and **how it changes with people**.
It is the bridge between the detail sheets and the summary.

## Two lenses

| Lens | Question | Examples |
|---|---|---|
| Cash-flow budget | When does money leave? | rent, bills, annual insurance |
| Consumption budget | What do I use per year? | toothpaste, laundry powder, food |
| Replacement reserve | What will wear out? | fridge, laptop, shoes |

The workbook is a **consumption budget plus replacement reserve**. It is not a
cash-flow budget: it does not know when rent or insurance is due. That is fine as
long as you do not read the annual total as “money available this month”.

## Public examples

- **Moneysmart budget planner** — Australian, frequency conversion, annual view:
  <https://moneysmart.gov.au/budgeting/budget-planner>
- **ATO personal living expenses worksheet** — annual household categories and a
  worked sample:
  <https://www.ato.gov.au/calculators-and-tools/audits-personal-living-expenses>
- **FinancialAha annual budget planner** — planned vs actual, annual bills:
  <https://www.financialaha.com/free-spreadsheet-templates/personal-budgeting/annual-budget-planner>
- **FinancialAha household budget** — shared costs and separate personal spending:
  <https://www.financialaha.com/ultimate-spreadsheet-templates/personal-budgeting/household-budget>
- **Despezzas yearly budget** — annual bills divided into a monthly set-aside:
  <https://despezzas.com/en/blog/yearly-budget-template>
- **Child Support Calculator AU template** — Australian household categories:
  <https://childsupportcalculator.au/excel-budget-template>

## Sharing and scaling

Three types are enough:

| Type | Multiplier | Examples |
|---|---|---|
| Personal | × people | toothpaste, soap, sunscreen, wardrobe, haircut |
| Shared | × household factor | toilet paper, laundry powder, cleaning products, food |
| Fixed | × 1 | fridge, washing machine, furniture, HEPA filter |

Formulas:

```text
personal   = base × people
shared     = base × (1 + s × (people − 1))
fixed      = base
```

`s` is the sharing factor: `1.0` is fully linear, `0.7` is a typical household
economy, `0` behaves like fixed. Shared items do not become free when a second
person arrives; they just do not double.

### The current decision

For now, assume **everything multiplies**:

```text
household total = one-person total × people
```

This overstates appliances and furniture, which do not double. Treat it as a
**conservative upper bound**, not an exact household budget.

| People | Annual | Monthly |
|---:|---:|---:|
| 1 | $4,716 | $393 |
| 2 | $9,432 | $786 |
| 3 | $14,148 | $1,179 |

The error is largest in appliances/furniture and smallest in personal
consumables. Food and personal care are the bulk of the annual spend, so the
approximation is acceptable for planning.

## Australian benchmarks

Use benchmarks to spot omissions, not to inflate a lifestyle.

The ATO’s comprehensive personal living expenses worksheet includes a sample
household with, among other lines:

| Category | Sample annual |
|---|---:|
| Food and groceries | $9,600 |
| Personal care | $960 |
| Clothing and footwear | $600 |
| Furniture and equipment | $1,800 |
| Utilities | $2,475 |
| Transport | $4,800 |

Those are household figures, not a single adult’s, and they include housing and
transport that the workbook deliberately excludes. Compare only like-for-like.

The workbook’s current lines:

| Line | Annual | Comment |
|---|---:|---|
| Food | $2,000 | ~$38/week; low for an Australian adult |
| Consumables | $767 | personal + household |
| Wardrobe | $736 | replacement reserve |
| Appliances & furniture | $1,213 | replacement reserve |
| **Total** | **$4,716** | lean, not typical |

Food is the obvious outlier. A single adult cooking most meals is usually closer
to **$4,000–$6,000/year**; a couple **$8,000–$12,000**. Use that as a prompt to
check the food line, not as a rule.

## Adding a people input

If you want it in the sheet without a row-level `Scale` field:

1. Add a `People` cell on `Total summary`, e.g. `B27`.
2. Add `Household annual` = `B9 * B27`.
3. Add `Household monthly` = `B9 * B27 / 12`.
4. Label it **“upper bound — durables not adjusted”**.

That keeps the detail sheets one-person and makes the household assumption
explicit. A row-level `Scale` field is the more precise model; it is not worth it
until the household size is stable.

## Pitfalls

- **Monthly budget, annual bills.** Insurance, registration and holidays are not
  monthly habits. Put them on an annual line or a monthly set-aside.
- **Cash-flow vs consumption.** A $2,000 food line is a consumption estimate, not
  a weekly cash envelope.
- **Shared vs personal.** Do not multiply toothpaste and toilet paper by the same
  factor.
- **Durables.** A second person does not need a second fridge.
- **Double counting.** If a partner has their own wardrobe sheet, do not also
  multiply the household wardrobe line.
- **Benchmarks as targets.** A benchmark tells you what is normal, not what is
  right for you.
