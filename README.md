# Minimalism inventory

A list of what I own and what I intend to acquire. Every row is one item (or
one slot, when quantity matters). The list describes the present and the intent —
not history. Removed items are deleted, not archived.

Physical goods are the exception, not the default. Where a digital form does the
same job, the list tracks the licence or subscription instead of an object.

## The three states

Every row has exactly one state: `keep`, `replace`, or `need`.

| State | The test | Meaning | Action |
|---|---|---|---|
| `keep` | "I own it, and if it broke I'd pay to fix it" | Owned and maintained | None |
| `replace` | "I own it, but I'm already planning its successor" | Condemned, swap pending | Research successor, then retire the old one |
| `need` | "I don't own it, and I want one" | Empty slot | Research, then buy |

### keep

`keep` is a maintenance commitment, not a passive fact. The commitment is what
separates it from `replace`.

If the item breaks and I would shrug rather than repair, it is not `keep`. It
becomes `replace`, or it is deleted.

Repair economics: a repair costing more than roughly half the price of a
replacement, or one I would keep deferring, reclassifies the item as `replace`.
This is a judgement call, not a tracked threshold.

### replace

The item is owned and still in use, but its successor decision is live. The
incumbent constrains the purchase: do not buy a second one "just in case", time
the swap so I am never without the item, and dispose of the old one when the new
one lands.

`replace` only holds while the old item is still in service. Meet the need early
and the row simply becomes `need` — ownership is what the state describes.

### need

Nothing fills the slot. There is no incumbent, so there are no constraints and
no exit logistics.

`need` covers both "I have decided to buy this" and "I am still working out
whether I should". The `ready` flag separates the two — see below.

## Research is not a state

Research is an activity, not an ownership relationship. Every `replace` and
`need` row is being researched. Progress is tracked with a flag, not a state:

| `ready` | Meaning |
|---|---|
| `no` | Still comparing options. May end in "don't buy". |
| `yes` | Choice made. Only purchasing remains. |

Keeping research out of the state set prevents a decided purchase and a passing
whim from landing in the same bucket.

`replace` and `need` rows always carry `ready`. `keep` rows do not.

## Deletion

A row is deleted — not reclassified — when:

- the item is surplus (I own three towels, I need two → the third row goes)
- the item is sold, donated, or thrown away
- research concludes "don't buy"

There is no `discard`, `sell`, or `archive` state. Those are removal tasks, not
inventory facts. Disposal logistics live in the task, not in the list.

## Consumables

Consumables stay in `keep` permanently and carry a `restock cadence`. When the
cadence comes due it generates a purchase; the row never changes state.

A consumable I have run out of is still `keep` — the slot is filled by intent,
and the cadence tells me when to act.

## Row schema

```
item | category | subcategory | state | qty | use case | spec criteria |
options | ready | budget | restock cadence | tags | notes
```

| Field | Applies to | Notes |
|---|---|---|
| `state` | all | `keep` \| `replace` \| `need` |
| `qty` | all | How many the list calls for, not how many I own |
| `use case` | `replace`, `need` | Blank use case means the row should not exist |
| `spec criteria` | `replace`, `need` | What "good" means for this slot |
| `options` | `replace`, `need` | Shortlist while `ready: no`; chosen item once `ready: yes` |
| `ready` | `replace`, `need` | `no` while comparing, `yes` once the choice is made |
| `budget` | `replace`, `need` | Price band, not a precise figure |
| `restock cadence` | `keep` (consumables) | Duration between purchases |
| `tags` | all | Roles and contexts: `carry: daily`, `carry: travel`, `carry: work`, `carry: gym`, `season: winter` |
| `notes` | all | Free text |

## Transitions

```
                 (breaks, but repairable)
      keep ────────────────────────────────► keep
        │
        │ (would not repair / successor planned)
        ▼
     replace ──► buy ──► delete old row
        │
        │ (old item retired early)
        ▼
       need ────► buy ──► keep
        ▲
        │ (gap identified)
        └── new row
```

Only `replace` and `need` can be purchased. Only a purchase creates a new `keep`.

## Examples

`examples/` holds reference models and a category playbook — structures to borrow
from, not templates to copy. Start with
[`examples/README.md`](examples/README.md).

- `01` personal inventory and possessions
- `02` consumables, pack sizes and cadence
- `03` household budgets, sharing and scaling
- `04` replacement reserve and total cost of ownership
- `05` wardrobe and cost per wear
- `06` merged schema and formulas
- `07` category playbook (all categories)
- `sample-rows.csv` — a small worked dataset
- `sources.md` — curated links

Build the combined PDF with `python3 scripts/build_examples_pdf.py`, or keep it
updating with `python3 scripts/build_examples_pdf.py --watch`.

## Profile

Goals, constraints and derived requirements live in [`profile/`](profile/README.md),
along with the clothing weather and colour profiles. The profile is the brief an
item is tested against; inventory holds the current answer and research holds the
reasoning.

## Research

Purchase research and reasoning history lives in [`research/`](research/README.md),
one dated note per topic with a thin index. Research is not inventory: current
facts live in `inventory/` and the workbook; research notes record what was
compared and why something was accepted, deferred or declined.
