# Categories

Categories are **types**: what a thing is. Roles — everyday carry, travel, work,
gym — are **tags**, not categories. A wallet is a document-and-money item that
you happen to carry; a packing cube is a bag that you happen to travel with.
Tagging the role keeps every item in exactly one place while still letting you
build a daily-kit or travel view.

Each top-level category becomes one file. Every file uses the row schema in
`README.md`, so any category can be worked independently and merged without
reconciliation.

## Refinement rule

A category must have **one buying logic** and **one physical home**.

- Furniture is bought once a decade; cleaning spray is bought monthly. They are
  not the same category.
- Bags are a type and are bought on durability. "Everyday carry" is a role and is
  assembled from other categories. A role cannot be a category.

If a category mixes buy logics, split it. If it is a role, demote it to a tag.

## Placement rules

**One question decides every ambiguous item: is it useful without the system?**

- **No** → it belongs to the system it serves. A bike light, helmet, panniers and
  bike multi-tool are useless without the bike, so they live with the bike. A
  floor pump kept at home still belongs to the bike.
- **Yes** → it is not kit. It goes to the domain that owns its standalone
  purpose, and the role becomes a tag. A torch that rides in a pocket is
  `Lighting` tagged `carry: daily`, even if it has a bike mount.

For a genuinely dual-use item that passes the first test, use the tiebreak:
**where is it stored when not in use?** That is its home.

Then the fixed rules:

1. Assign by type and storage, not by where it was bought or what you use it for.
2. Consumables live inside their type with a `restock cadence`. No separate
   consumables category.
3. Powered items belong to `Tech & electronics` unless they are tools of another
   type (hair dryer, blender, drill, vacuum) — then the type wins.
4. Clothing worn on the body belongs to `Clothing & footwear`, including
   sportswear. Protective gear that exists only for one activity is kit, not
   clothing (helmet, harness, cleats).
5. One item, one row. Multi-purpose items get one home; other uses go in `notes`
   or `tags`.
6. `Keepsakes` is keep-only. Nothing there is ever `need`.

## Roles (tags)

| Tag | Contains |
|---|---|
| `carry: daily` | wallet, keys, phone, bottle, umbrella, torch |
| `carry: travel` | passport, adapter, packing cubes, travel toiletries |
| `carry: work` | laptop, badge, notebook |
| `carry: gym` | shoes, bottle, towel, headphones |
| `season: summer` / `winter` | coats, fans, heaters |

A role list is a saved filter over the inventory, never a separate file.

## Verdicts on ambiguous items

| Item | Category | Reason |
|---|---|---|
| Bike, lock, lights, pump, tubes, rack, panniers, bike tools | Mobility & transport | Useless without the bike |
| Helmet, cleated shoes, cycle computer | Mobility & transport | Function defined by riding |
| Torch carried in a bag | Home & furnishings → Lighting | Useful without the bike; tag `carry: daily` |
| Torch clamped to the bike | Mobility & transport | Useless without the bike |
| Water bottle used at home and work | Kitchen & dining → Drinkware | Useful without the bike; tag `carry: daily` |
| Water bottle that lives in the cage | Mobility & transport | Never leaves the bike |
| Wallet, cards, keys | Documents & money → Identity & access | Type is documents and access |
| Umbrella, sunglasses | Clothing & footwear → Worn accessories | Weather protection carried on the body |
| Camera, lenses, lighting | Art & craft → Photography | One kit, one home |
| Gym bag, backpack, suitcase | Bags & luggage | A container, not a role |
| Packing cubes, pouches | Bags & luggage → Packing | Containers; tag `carry: travel` |
| General sportswear, running shoes | Clothing & footwear | Works off the activity |
| Tent, sleeping bag, stove | Sport & outdoors → Hiking & camping | Kit for an activity |
| Drill, hand tools, tape | Household operations → Repairs & tools | Tool of the home, not tech |
| Hair dryer, trimmer | Personal care & health | Tool of grooming, not tech |
| Vacuum, iron | Household operations | Tool of the home, not tech |
| Laptop, phone, headphones, TV | Tech & electronics | Standalone function |
| Headphones used only on the bike | Mobility & transport | Useless without the bike |
| Console plus its games | Media → Games | Games are useless without the console |
| Instrument, strings, stand, pedals | Music | Music-making gear |
| Recording interface, DAW | Music | Music-making gear, even though powered |
| Books, board games, films | Media | Consumable or collected media |

## 1. Clothing & footwear

- Base layer — underwear, socks, thermals
- Tops — t-shirts, shirts, knitwear, hoodies
- Bottoms — trousers, jeans, shorts, skirts
- Outerwear — coats, jackets, rainwear
- Footwear — everyday, formal, sport, outdoor
- Activewear & swim
- Sleepwear & loungewear
- Worn accessories — belts, hats, scarves, gloves, eyewear, umbrella, watches, jewellery
- Care & storage — hangers, shoe care, garment bags, repair kit

## 2. Personal care & health

- Consumables — oral, hair, skin, body, shaving, sun
- Grooming tools — trimmer, hair dryer, brushes, nail kit
- First aid — kit, bandages, antiseptic
- Medication & supplements
- Health devices — thermometer, scale, monitor

## 3. Kitchen & dining

- Cookware — pots, pans, bakeware
- Knives & prep — knives, boards, peelers, graters
- Utensils & tools — spatulas, tongs, measuring, opening
- Dinnerware & drinkware — plates, bowls, glasses, bottles
- Food storage — containers, bags, wrap, jars
- Small appliances — kettle, blender, toaster, coffee
- Pantry staples — consumable, with cadence

## 4. Home & furnishings

Bought once, kept for years. Nothing here is a consumable.

- Furniture — bed, seating, tables, storage
- Bedding & bath — sheets, pillows, towels, mats
- Lighting — bulbs, lamps, torches
- Textiles — rugs, curtains, throws
- Decor — art, mirrors, objects

## 5. Household operations

The running of the home: cleaning, maintaining, securing, restocking.

- Cleaning — tools and consumables
- Laundry — tools and consumables
- Repairs & tools — toolkit, fasteners, tape, adhesives
- Power & consumables — batteries, bulbs, filters
- Safety — extinguisher, detectors, locks
- Climate & air — fan, heater, humidifier, purifier
- Post & packaging — envelopes, labels, tape

## 6. Tech & electronics

- Computing — laptop, desktop, monitor
- Input & peripherals — keyboard, mouse, webcam, dock
- Mobile — phone, tablet, case
- Audio — headphones, speakers, microphone
- Display & media — TV, projector, streaming
- Power & connectivity — cables, chargers, adapters, power banks
- Storage & networking — drives, router, mesh

## 7. Mobility & transport

- Bike
- Bike kit — lights, lock, pump, tubes, rack, panniers, tools
- Riding gear — helmet, cleated shoes, cycle computer
- Other transport — scooter, skateboard

## 8. Bags & luggage

Containers only. What goes inside them is tagged, not filed here.

- Backpacks & daypacks
- Totes & slings
- Luggage — suitcase, duffel, travel pack
- Packing — cubes, pouches, organisers

## 9. Documents & money

- Identity & access — passport, certificates, contracts, cards, keys
- Money & secure storage — cash, safe
- Stationery & desk — pens, notebooks, paper

## 10. Sport & outdoors

- Gym & strength
- Running
- Racket & court
- Hiking & camping — pack, tent, sleep system, stove
- Water & snow — swim, ski, board

## 11. Media

- Books
- Games — board, console and its games
- Film & music collections — physical media

## 12. Music

- Instruments
- Accessories — strings, stands, pedals, cases
- Recording & production

## 13. Art & craft

- Materials — consumables
- Tools
- Photography — camera, lenses, lighting
- Surfaces & storage

## 14. Keepsakes

No utility, kept for memory. Keep-only.

- Personal — letters, gifts, mementos
- Photos & albums
- Heirlooms

## What the old categories became

| Old | Fate |
|---|---|
| Home & living | Split: durable furnishings vs household operations |
| Carry & travel | Dissolved: `Bags & luggage` is the type; carry and travel are tags |
| Documents & admin | Renamed `Documents & money`; post moved to Household; keys moved in |
| Hobbies & leisure | Dissolved: Sport & outdoors, Media, Music, Art & craft |
| Sentimental & display | Renamed `Keepsakes`, narrowed to no-utility items |
| Cycling inside Hobbies | Moved out to `Mobility & transport` |

## Optional domains

Add only if they apply; each follows the same schema and placement rules.

- Pets — food, grooming, gear, health
- Children — clothing, gear, toys, care
- Vehicle — car or motorcycle maintenance, tools, accessories
- Work equipment — trade tools, uniforms, licences

## Suggested order of work

1. Clothing & footwear
2. Personal care & health
3. Kitchen & dining
4. Tech & electronics
5. Bags & luggage
6. Home & furnishings
7. Household operations
8. Mobility & transport
9. Documents & money
10. Sport & outdoors
11. Media
12. Music
13. Art & craft
14. Keepsakes

Ordered by daily contact, not by size. Domains touched every day produce the
fastest and most honest audits.
