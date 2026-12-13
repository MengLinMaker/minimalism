# 01 — Inventory and possessions

This section answers **what you own**, not what you spend. It is the stock half
of the workbook.

## Three public approaches

### 1. The minimalism spreadsheet

The r/minimalism “keep a spreadsheet of everything you own” template is the
closest to a personal inventory. One row per item, with fields for category,
purchase date, price and resale value.

- Thread and template:
  <https://www.reddit.com/r/minimalism/comments/z4plng/lpt_keep_a_spreadsheet_of_everything_you_own_and/>
- Google Sheets copy:
  <https://docs.google.com/spreadsheets/d/1j2hpBm5N_S-QbQ4LZr0-Y-m2yc_EHLFy-GlS4yYkcyo/edit?usp=sharing>

What to borrow:

- one row per item
- category, purchase date, price
- resale value, so “keep” has a number attached
- a notes field for location or lending

### 2. The Notion database

The r/minimalism moving/purging thread has a Notion schema that is more detailed:

- item name
- description
- brand
- tags
- group/setup (things that belong to one activity)
- quantity
- price
- purchase date
- serial
- model
- receipt

Source: <https://www.reddit.com/r/minimalism/comments/191b6up/im_moving_and_purging_a_lot_of_my_crap_whats_the/>

This is closer to an insurance inventory than a minimalism list. The extra
fields are useful for expensive items, not for toothpaste.

### 3. The home inventory

Insurance-oriented templates add room, serial number, replacement cost, photos
and receipts:

- Vertex42 home inventory: <https://www.vertex42.com/ExcelTemplates/inventory-spreadsheet.html>
- Nest Egg room-by-room template: <https://nestegg.cloud/blog/home-inventory-checklist/>
- Hoardo inventory template: <https://www.hoardo.com/articles/inventory-spreadsheet-template>

What to borrow: **replacement cost**, not purchase price, and a location field.
Skip the serial numbers unless the item is worth insuring separately.

## Minimum viable schema

| Field | Why | Example |
|---|---|---|
| Item | The name you actually use | CeraVe Daily Moisturising Lotion 1 L |
| Category | Type, not role | Personal care |
| State | Keep / replace / need | Keep |
| Qty | How many the list calls for | 1 |
| Use case | Why it exists | Face, hands, body |
| Replacement cost | What it costs to buy again today | $28 |
| Purchase date | Age and warranty | 2026-12 |
| Location | Where it lives | Bathroom cupboard |
| Notes | Link, model, condition | Chemist Warehouse |

## Worked example

| Item | Category | State | Qty | Replacement | Purchased | Location |
|---|---|---:|---:|---:|---|---|
| CeraVe 1 L | Personal care | Keep | 1 | $28 | 2026-12 | Bathroom |
| RAP Tottle 50 ml | Travel | Keep | 8 | $8 | 2026-12 | Toiletry bag |
| Goat milk soap | Personal care | Keep | 1 | $5 | 2026-12 | Bathroom |
| Laptop | Tech | Keep | 1 | $2,000 | 2024-03 | Desk |
| Jeans | Clothing | Keep | 1 | $100 | 2025-06 | Wardrobe |

The replacement cost is the number that feeds the replacement reserve in
[04-replacement-reserve-and-tco.md](04-replacement-reserve-and-tco.md).

## How it maps to the workbook

- `Product name` → Item
- `Major category` / `Minor category` → Category
- `Quantity kg or L` → Qty (for consumables, this is pack size)
- `Price` / `Discounted` → Replacement cost / best price
- `Link` → Product URL
- `Notes` → Condition, model, location

The Consumables sheet is a **flow** sheet, not a full inventory. Do not add room
and serial fields there. If you want an insurance list, make a separate sheet or
a separate file.

## Pitfalls

- **Over-granularity.** Listing every fork, sock and cable makes the list a chore.
  Group them: “cutlery set”, “socks (7 pairs)”.
- **Duplicate rows.** One item, one row. Secondary uses are tags, not rows.
- **No update habit.** A quarterly review is enough. A daily list is a diary.
- **Inventory as a museum.** Delete sold, donated and thrown-away rows. The list
  describes the present, not history.
- **Purchase price instead of replacement cost.** A 2019 laptop price is useless
  for a 2026 replacement.
