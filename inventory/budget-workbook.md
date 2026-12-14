# Budget workbook

The working file is **`inventory/yearly-budget.xlsx`**. A pre-edit backup is at
**`~/Downloads/Australia yearly budget.backup-2026-12-06.xlsx`**.

The workbook is now seven pages: a detail sheet and a summary sheet for each
category, plus a total.

| Tab | What it holds |
|---|---|
| `Consumables` | Repeat purchases: toiletries, cleaning, paper, filters, upkeep. Food is excluded. |
| `Consumables summary` | Totals by major category and subcategory. |
| `Wardrobe` | Clothing, footwear and accessories: owned rows plus needs. |
| `Wardrobe summary` | Status, subcategory totals and one-off purchases. |
| `Appliances & furniture` | Old appliance/furniture notes plus current tech items. |
| `Appliances summary` | Totals by major category and subcategory. |
| `Total summary` | Adds the category summaries, plus a single Food line. |

## How the numbers work

The `Consumables` and `Wardrobe` detail sheets use the same A–M layout: header row 1, data from row 2, currency, annual quantity and yearly cost. `Wardrobe` adds lifespan, status and notes; its qty-to-buy and one-off columns are hidden reference columns. Its summary lives on the separate `Wardrobe summary` sheet.

| Column | Meaning |
|---|---|
| `F` | Target quantity |
| `G` | Price for that quantity |
| `N` | Lifespan in years |
| `H` | Unit price = `G / F` |
| `I` | Annual units = `F / N` |
| `J` | Yearly cost = `H * I` |
| `O` | `Keep`, `Need`, `Replace` or `Idea` |
| `P` | Quantity still to buy |
| `Q` | One-off cost = unit price × quantity to buy |

`Keep` rows are owned and staying; their `J` is the replacement reserve. `Need`
rows are to buy. `Replace` rows are owned but leaving. `Idea` rows are candidates
and are not budgeted. The Summary counts `Keep + Need` as the planned annual
replacement cost and `Need` only for one-off purchases.

## Status view

The `Wardrobe summary` translates the detail statuses into the three practical
groups:

| Summary label | Detail status | Meaning |
|---|---|---|
| `Owned` | `Keep` | owned and staying; includes all appliances |
| `Resell` | `Replace` | owned, but leaving the wardrobe |
| `Buy` | `Need` | not owned; to buy |
| `Idea (not committed)` | `Idea` | candidate only; not budgeted |

Current status count: 30 owned, 2 resell, 8 buy, 1 idea. The buy group carries the
A$1,290 one-off wardrobe cost.

## Current estimate

| Source | Annual |
|---|---:|
| Consumables (non-food) | ~A$767 |
| Wardrobe (Keep + Need) | ~A$750 (raw) |
| Appliances & furniture | ~A$1,213 |
| Food (single variable line) | ~A$2,400 |
| **Total** | **~A$5,130 raw / ~A$5,127 paid** |
| Monthly | ~A$428 raw / ~A$427 paid |
| One-off reference (not the projection) | ~A$2,290 |

Food is deliberately a single line, not an itemised category: it is too variable
to inventory. The category summaries cover the stable products and durables.

## Projection model

Zero values are hidden in every sheet; blank cells are zero. The annual figures are a theoretical projection, not a cash-flow forecast. Every
item is annualised as `price ÷ lifespan`; a one-off purchase is expected and is
spread over the years it will last. The separate one-off columns are kept only
as reference. The headline totals therefore use annual cost, not one-off cost.

One-off needs include the wardrobe need list (~A$1,290) and the all-in phone budget
(A$1,000: phone, case, screen protectors, minor accessories and repair reserve). The old Oppo Find X2 Pro is marked
`Replace`; repair is not recommended.

The lifespans were stretched from generic intervals to more realistic ownership:
laptop 7 years, phone 5, clothing 7–10, coats/shoes 10, belts/bags 10–20,
whitegoods 12. That is why wardrobe and appliances are lower than the earlier
figures.

The lifespans were stretched from generic intervals to more realistic ownership:
laptop 7 years, phone 5, clothing 7–10, coats/shoes 10, belts/bags 10–20,
whitegoods 12. That is why wardrobe and appliances are lower than the earlier
figures.

## Corrections captured

- The Anvil Hide Oak Bark belt is the benchmark; the Minimum Co belt is
  secondary and is replaced only when it fails.
- Kmart dark blue and black jeans replace the planned A$150 dress jean; one
  chino is enough.
- Kmart briefs and Kmart large tees are consumables, not heirloom purchases.
- Runners are a must; the Asics GT-2000 is the known good.
- The Jim Green Numzaan is too heavy; a lighter African Ranger-style boot is an
  `Idea`, not yet budgeted.
- The Merlin Edale II is `Replace` unless it has a motorcycle role; the
  Fjällräven Raven is the everyday candidate.
- The Torrentshell is the rain shell benchmark.
- The old appliance note's bag (Fjällräven Raven 28L) is not the actual bag; the
  real bag lives in `Wardrobe` / `Carry & identity`.
- The BOOX Note Air4 C is the old "Notes" line: A$699, five years.
- The phone line is an all-in A$1,000 budget: Galaxy A57 or similar, case, screen
  protectors, minor accessories and a repair reserve. The broken Oppo Find X2 Pro
  is `Replace` / recycle.
- The Skilhunt EC200 torch is owned (`Keep`): raw A$140, paid A$107 including
  battery, 10 years. Both figures are kept so the replacement price is visible.
- Futon mattress and clothes-store prices are still TBD in the appliance sheet.

`scripts/build_category_workbook.py` rebuilds the category summary sheets and
the total, and applies the revised lifespans. `scripts/add_food_line.py` adds the
single Food line to the total; run it after the category builder. The older
`scripts/build_budget_workbook.py` is retained as the appliance/summary builder.

The workbook is edited through the XLSX XML rather than openpyxl, because
openpyxl drops cached formula values, drawings and other parts when re-saving
this Google-Sheets export.

Formula cells include cached values so previewers that do not calculate formulas
— VS Code Office Viewer, Quick Look — still show the numbers. If you rebuild any
sheet, open the workbook once in Excel or Numbers and save it to regenerate those
cached values.
