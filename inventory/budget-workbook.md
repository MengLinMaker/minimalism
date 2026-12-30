# Budget workbook

The working file is **`inventory/yearly-budget.xlsx`**. A pre-edit backup is at
**`~/Downloads/Australia yearly budget.backup-2026-12-06.xlsx`**.

The workbook is now eight pages: a detail sheet and a summary sheet for each
category, a Sport budget sheet, plus a total.

| Tab | What it holds |
|---|---|
| `Consumables` | Repeat purchases: toiletries, cleaning, paper, filters, upkeep. Food is excluded. |
| `Consumables summary` | Totals by major category and subcategory. |
| `Wardrobe` | Clothing, footwear and accessories: owned rows plus needs. |
| `Wardrobe summary` | Buy/resell/owned movement and subcategory totals. |
| `Appliances & furniture` | Old appliance/furniture notes plus current tech items. |
| `Appliances summary` | Totals by major category and subcategory. |
| `Sport` | A$1,500/yr sport envelope: NPAC/Oasis membership, occasional Boulder Lab 10-pass, equipment/bike reserve. |
| `Total summary` | Adds the category summaries, plus a single Food line and the Sport envelope. |

## How the numbers work

`Consumables` is a flow model: quantity is package size or usage, and annual
quantity is how much is consumed per year.

`Wardrobe` is a stock model. The three quantity columns sit together:

| Column | Meaning |
|---|---|
| `F` | Target qty |
| `G` | Owned qty |
| `H` | Diff qty = `F - G` |
| `I` | Price (unit) |
| `J` | Annual units = `F / N` |
| `K` | Yearly cost = `I * J` |
| `L` | Discounted (unit) |
| `M` | Yearly discounted |
| `N` | Lifespan in years |
| `O` | Notes (hidden reference) |

`Diff +2` means buy 2. `Diff -1` means get rid of 1. `Diff 0` means correct.
Annual cost uses **target qty**, so resell rows naturally drop to zero.

## Movement view

The `Wardrobe summary` derives the movement buckets from `Diff`:

| Summary label | Meaning |
|---|---|
| `Buy` | `Diff > 0`; units to buy |
| `Resell` | `Diff < 0`; units to get rid of |
| `Owned` | `Diff = 0`; units in the plan |

Current movement: 30 buy units, 2 resell units, 26 owned units; planned annual
A$767.42 across 30 rows.

## Current estimate

| Source | Annual |
|---|---:|
| Consumables (non-food) | ~A$787 |
| Wardrobe | ~A$767 |
| Appliances & furniture | ~A$1,213 |
| Food (single variable line) | ~A$2,400 |
| **Total** | **~A$5,167 raw** |
| Monthly | ~A$431 raw |

Food is deliberately a single line, not an itemised category: it is too variable
to inventory. The category summaries cover the stable products and durables.

## Sport budget (A$1,500/yr cap)

The `Sport` sheet tracks the fitness activity envelope — **hard cap A$1,500/yr**:

| Item | Annual | Notes |
|---|---:|---|
| NPAC/Oasis Gym & Aquatic membership | $1,089 | $20.95/wk × 52; group fitness + gym + pool at NPAC and Oasis; joining fee confirm |
| Boulder Lab Clayton South 10-visit pass (occasional) | $190 | 1 pass/yr, 10 visits, valid 12 months; ~$19/visit; upper-body pulling/grip bonus; gear hire extra |
| Equipment / bike reserve (unallocated margin) | $221 | Bike cover/bag, lights, puncture-resistant tyres, lock, swim kit, optional resistance bands — spend only as needed |
| **Total allocated** | **$1,500** | Planned spend $1,279; margin $221 |

Rules: membership is recurring; the 10-pass is once a year (a second pass would
exceed the cap); use the reserve for the joining fee if charged and for
equipment/bike upgrades; don't stack another membership (e.g. second bouldering
membership) on top.

## Projection model

Zero values are hidden in every sheet; blank cells are zero. The annual figures
are a theoretical projection, not a cash-flow forecast. Every item is annualised
as `price ÷ lifespan`; a one-off purchase is expected and is spread over the
years it will last. The headline totals therefore use annual cost, not one-off
cost.

The phone budget is all-in at A$1,000: phone, case, screen protectors, minor
accessories and repair reserve. The old Oppo Find X2 Pro is replaced; repair is
not recommended.

The lifespans were stretched from generic intervals to more realistic ownership:
laptop 7 years, phone 5, clothing 7–10, coats/shoes 10, belts/bags 10–20,
whitegoods 12. That is why wardrobe and appliances are lower than the earlier
figures.

## Corrections captured

- The polo slot is **Uniqlo AIRism Cotton Pique** (standard or Full Open):
  target 2 (off-white/ecru + olive/dark green/natural), owned 1, buy 1; no
  merino, linen, DRY-EX or blue-led polos.
- The **Fjällräven Ulvö Rolltop 30** is owned (~A$200); the **Surblue** sun cap
  is selected to buy; the **Braun 32S** head is a tracked consumable. Sunglasses
  and Balios umbrella remain shortlisted, not budgeted.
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
  real bag is the owned Cordura bag plus the **Fjällräven Ulvö Rolltop 30**
  daypack (bought ~A$200), both in `Wardrobe`.
- Added the **Surblue Neck Face Flap cap** (A$27, buy) and **Ulvö Rolltop 30**
  (owned, A$200) to `Wardrobe`; added a genuine **Braun 32S shaver head**
  (A$28.83 × 2/3 per year = A$19.22/yr) to `Consumables`.
- The BOOX Note Air4 C is the old "Notes" line: A$699, five years.
- The phone line is an all-in A$1,000 budget: Galaxy A57 or similar, case, screen
  protectors, minor accessories and a repair reserve. The broken Oppo Find X2 Pro
  is `Replace` / recycle.
- The Skilhunt EC200 torch is owned (`Keep`): raw A$140, paid A$107 including
  battery, 10 years. Both figures are kept so the replacement price is visible.
- Futon mattress and clothes-store prices are still TBD in the appliance sheet.

`scripts/build_category_workbook.py` rebuilds the category summary sheets and
the total, and applies the revised lifespans. `scripts/add_food_line.py` adds the
single Food line to the total; run it after the category builder.
`scripts/add_sport_line.py` adds the Sport sheet and Sport line to the total;
run it after the food line (it is idempotent). The older
`scripts/build_budget_workbook.py` is retained as the appliance/summary builder.

The workbook is edited through the XLSX XML rather than openpyxl, because
openpyxl drops cached formula values, drawings and other parts when re-saving
this Google-Sheets export.

Formula cells include cached values so previewers that do not calculate formulas
— VS Code Office Viewer, Quick Look — still show the numbers. If you rebuild any
sheet, open the workbook once in Excel or Numbers and save it to regenerate those
cached values.
