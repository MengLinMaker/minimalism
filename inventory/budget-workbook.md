# Budget workbook

The working file is **`inventory/yearly-budget.xlsx`**. A pre-edit backup is at
**`~/Downloads/Australia yearly budget.backup-2026-12-06.xlsx`**.

The workbook is now five pages:

| Tab | What it holds |
|---|---|
| `Detailed budget` | Consumables and small repeat purchases. Existing sheet. |
| `Consumables summary` | The original Google-Sheets `QUERY` summary. Kept for reference. |
| `Wardrobe` | Clothing, footwear and accessories: owned rows plus needs. |
| `Appliances & furniture` | Old appliance/furniture notes, cleaned up, plus the current tech items. |
| `Summary` | Combined annual replacement budget, major categories, subcategory budgets, wardrobe status and one-off purchases. |

## How the numbers work

Both detail sheets use the same columns:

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

The Summary translates the detail statuses into the three practical groups:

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
| Consumables | ~A$745 |
| Wardrobe (Keep + Need) | ~A$1,026 |
| Appliances & furniture | ~A$1,621 |
| **Total** | **~A$3,392** |
| Monthly | ~A$283 |
| Wardrobe one-off needs | ~A$1,290 |

The old `Consumables summary` starts at row 5 and omits the first
`Detailed budget` row; the new `Summary` sums from row 3, so consumables are
about A$13 higher than the old tab.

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
- Futon mattress and clothes-store prices are still TBD in the appliance sheet.

`scripts/build_budget_workbook.py` rebuilds the `Appliances & furniture` and
`Summary` tabs from the current workbook. The workbook is edited through the
XLSX XML rather than openpyxl, because openpyxl drops cached formula values,
drawings and other parts when re-saving this Google-Sheets export.

Formula cells include cached values so previewers that do not calculate formulas
— VS Code Office Viewer, Quick Look — still show the numbers. If you rebuild the
appliance or summary tabs with the script, open the workbook once in Excel or
Numbers and save it to regenerate those cached values.
