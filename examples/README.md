# Examples

Reference models for the inventory and budget workbook. These are structures to
borrow from, not templates to copy wholesale. Links and prices were checked in
December 2026; both change.

The workbook mixes three genres that are usually kept separate:

| Genre | Question | What it looks like |
|---|---|---|
| Personal inventory | What do I own? | One row per item, state, price, location |
| Consumption budget | What do I use each year? | Annual usage × unit price, restock cadence |
| Replacement reserve | What will wear out? | Replacement cost ÷ lifespan |

Most public templates do one of these. The workbook does all three, which is why
it needs a schema of its own rather than a downloaded template.

## Index

| File | Covers | Best for |
|---|---|---|
| [01-inventory-and-possessions.md](01-inventory-and-possessions.md) | Stock of possessions; one row per item; insurance vs minimalism | Designing the master inventory |
| [02-consumables-and-cadence.md](02-consumables-and-cadence.md) | Repeat purchases, pack sizes, annual usage, reorder points | The Consumables sheet |
| [03-household-budget-and-scaling.md](03-household-budget-and-scaling.md) | Annual budgets, shared vs personal, people multipliers, Australian benchmarks | The summary and household view |
| [04-replacement-reserve-and-tco.md](04-replacement-reserve-and-tco.md) | Lifespan, annual reserve, funded ratio, total cost of ownership | Appliances, furniture, wardrobe durables |
| [05-wardrobe-and-cost-per-wear.md](05-wardrobe-and-cost-per-wear.md) | Wardrobe inventory, cost per wear, replacement planning | The Wardrobe sheet |
| [06-schema-and-formulas.md](06-schema-and-formulas.md) | A merged schema and the formulas behind each column | Extending the workbook |
| [07-category-playbook.md](07-category-playbook.md) | A pattern for every category, including the optional domains | Applying the model to any item |
| [sample-rows.csv](sample-rows.csv) | A small worked dataset in the merged schema | Starting a new sheet |
| [sources.md](sources.md) | Curated links grouped by section | Further reading |

## What to borrow

- **One row per item.** Group duplicates only when they behave the same.
- **Stock and flow are different.** Inventory is what you own; consumables are
  what you use per year.
- **Annual usage beats receipt history.** Estimate grams or litres per year, then
  multiply by unit price.
- **Lifespan turns a purchase into a yearly reserve.** Price ÷ years.
- **Best price is a record, not a live feed.** Store the low and the date/source.
- **Sharing is a field, not a category.** Personal, shared, fixed.
- **A people multiplier is a blunt but useful first pass.** Multiply everything
  for now; treat it as a conservative upper bound.

## Ground rules

1. Do not inventory every low-value object. Group spoons, socks and cables.
2. Update the inventory quarterly, not daily. A stale list is worse than a rough one.
3. Delete rows; do not archive history. The list describes the present.
4. A benchmark is a prompt to check an omission, not a target to spend up to.
5. If a section needs more than roughly fifteen rows, split it into its own file.

## PDF

Build one readable PDF from every markdown file in this folder:

```sh
python3 scripts/build_examples_pdf.py
```

Rebuild automatically while editing:

```sh
python3 scripts/build_examples_pdf.py --watch
```

Output: [`minimalism-examples.pdf`](minimalism-examples.pdf). New `.md` files are
picked up automatically; `README.md` comes first and `sources.md` last.
