#!/usr/bin/env python3
"""Build profile/fitness-activities.xlsx from the fitness profile data."""

from pathlib import Path

from openpyxl import Workbook
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.worksheet.table import Table, TableStyleInfo

ROOT = Path(__file__).resolve().parent.parent
OUT = ROOT / "profile" / "fitness-activities.xlsx"

HEADERS = [
    "Toning tier",
    "Activity",
    "Provider / option",
    "Address / location",
    "Weekly slot",
    "Weekend afternoon/evening fit",
    "Time preference fit (Sat all day / Sun late PM / late weekday eve)",
    "Chest",
    "Back / lats",
    "Shoulders",
    "Arms (biceps/triceps)",
    "Core / trunk",
    "Grip / forearms",
    "Low yearly (AUD)",
    "High yearly (AUD)",
    "Expensive? (high > $1.5k)",
    "Budget fit (<= $1.5k/yr)",
    "Cost basis",
    "Road km from Dandenong Stn",
    "Drive min",
    "Bike min (at 15 km/h)",
    "PT min",
    "Artistic / expressive (H/M/L)",
    "Social / community (H/M/L)",
    "Age-27 fit",
    "Notes",
    "Verification",
]

# Shortlist = broader under-cap, acceptable-time/quality list.
SHORTLIST_PROVIDERS = {
    "Genesis Health and Fitness Dandenong",
    "Dandenong Oasis",
    "Shuzoku Martial Arts",
    "Capoeira Senzala Melbourne",
    "Boulder Lab Clayton South",
    "Noble Park Aquatic Centre (NPAC)",
    "Dandenong Stadium / State Volleyball Centre",
    "Energy Badminton Centre",
    "Casey Seals Masters Swimming Club",
}

# Focus = small group-only ideal list; these are the quick-decision rows.
FOCUS_PROVIDERS = {
    "Genesis Health and Fitness Dandenong",
    "Dandenong Oasis",
    "Noble Park Aquatic Centre (NPAC)",
    "Shuzoku Martial Arts",
    "Capoeira Senzala Melbourne",
    "Boulder Lab Clayton South",
    "Energy Badminton Centre",
}

# New tier above High: strongest progressive full-body resistance / high-skill strength-control
TOP_PROVIDERS = {
    "Genesis Health and Fitness Dandenong",
    "Genesis Health and Fitness Berwick",
    "Dandenong Oasis",
    "Noble Park Aquatic Centre (NPAC)",
    "Pure MVMT - The Playground",
    "South East BJJ",
    "Raptor Taekwondo & BJJ",
    "The Pole Room",
    "Fine Line Studio",
}

FOCUS_INFO = {
    "Genesis Health and Fitness Dandenong": (
        "Standard toning pattern: BodyPump Tue 6:00pm; BodyCombat Mon & Thu 6:00pm; LL Core Tue 5:30pm; Abs Wed 5:30pm; Mat Pilates Thu 5:15pm (no Standard toning Sat/Sun)",
        "Walkable 0.6 km; Standard $14.95-19.95/wk includes Les Mills/group fitness + pool. CZ Strength/HYROX/Reformer need Premium $34.95+/wk (~$1,817+/yr) = over $1.5k cap",
    ),
    "Dandenong Oasis": (
        "Work-feasible targets (Mon-Fri 8:00-4:30 / 8:30-5:00): SELcius 45m Mon 6:15pm, Wed 6:00pm, Sat 9:00am; SELcius-Box Fri 6:00pm; Core Sat 9:50am (optional). Weekday 6am/10:30am classes exist but clash with work",
        "Local 2.6 km; same $20.95/wk 12-mo membership ($1,089/yr) covers Oasis AND NPAC; Oasis is smaller/small-group functional HIIT + Core/Pilates/Aqua; no BodyPump/Boxing currently; work-feasible targets are Mon/Wed/Fri evening + Sat morning; no Sunday toning",
    ),
    "Noble Park Aquatic Centre (NPAC)": (
        "Work-feasible targets: BodyPump Heavy Mon 5:35pm, BodyPump Wed 6:00pm, BodyPump Heavy Thu 6:20pm; LES MILLS CEREMONY Mon 5:30pm, Tue 6:00pm, Wed 6:00pm, Thu 6:00pm; BodyPump Sat 9:15am, Ceremony Sat 9:30am; SHAPES Sat 8:25am optional; BODYCOMBAT Mon 6:30pm (Fri 5:00pm only if finish 4:30). Weekday morning classes clash with work; Sunday excluded (church)",
        "Best strength hub: 4.7 km ~18 min bike; same $20.95/wk membership covers NPAC AND Oasis; live coached BodyPump/Heavy + LES MILLS CEREMONY (barbells/sleds/rowers/KBs) + BODYCOMBAT + Reformer (confirm access); work-feasible targets are weekday 5:30-6:20pm + Saturday morning; no Sunday late class",
    ),
    "Shuzoku Martial Arts": (
        "Tue & Thu 6:00-7:00pm Fitness; Mon/Wed/Fri 7:00-8:00pm Teens & Adults karate (no Saturday)",
        "Cheapest full-body group class; 6pm weekday start may be tight; no weekend classes per timetable",
    ),
    "Capoeira Senzala Melbourne": (
        "Tue & Thu 7:30-9pm (90 min)",
        "Best artistic + social + full-body toning; PT 45 min edge / 15 min drive",
    ),
    "Energy Badminton Centre": (
        "Sat 8-11pm; Sun 8-10pm; Sun 10am-12pm; Fri 6-8pm",
        "Saturday-night social; cheap; shoulders/grip/core; moderate toning",
    ),
    "Boulder Lab Clayton South": (
        "Open Sat/Sun 8am-8pm, weekdays 9am-10pm; group via CLIMB Melbourne Meetup/partner (not a coached class)",
        "Upper-body pulling/grip/back/shoulders/core; fun/skill-based; legs covered by cycling; 10.8km bike 40min; 10-pass $190 = $988/yr under cap (casual+shoes $29 = $1,508 over); light on chest/pushing; finger/shoulder injury caution",
    ),
}

FOCUS_LINKS = {
    "Genesis Health and Fitness Dandenong": "https://member.clubware.com.au/GenesisDandenong/timetable",
    "Dandenong Oasis": "https://southeastleisure.perfectgym.com.au/ClientPortal2/#/Classes/1/List",
    "Noble Park Aquatic Centre (NPAC)": "https://southeastleisure.perfectgym.com.au/ClientPortal2/#/Classes/2/List",
    "Shuzoku Martial Arts": "https://karatenarrewarren.com.au/",
    "Capoeira Senzala Melbourne": "https://capoeirasenzalamelbourne.com/contact",
    "Energy Badminton Centre": "https://lovemybadminton.com/badminton-socials",
    "Boulder Lab Clayton South": "https://boulderlab.com.au/pricing",
}

# Each row follows HEADERS order.
ROWS = [
    ["High", "Group fitness + pool (24/7 gym)", "Genesis Health and Fitness Dandenong", "Dandenong",
     "63 Scott St, Dandenong VIC 3175", "Yes",
     "Standard membership group fitness: BodyPump, BodyAttack, BodyCombat, BodyStep, CXWorx/Core, Boxing, Yoga, Pilates, Mat Pilates, Aqua, Zumba + 24/7 gym + pool; Coaching Zone (CZ Strength/CZ Fitness/CZ Condition), HYROX Engine and Reformer Pilates are Premium-only. Normal-week Standard toning pattern: BodyPump Tue 6pm; BodyCombat Mon & Thu 6pm; LL Core Tue 5:30pm; Abs Wed 5:30pm; Mat Pilates Thu 5:15pm; no weekend Standard toning class",
     "Partial - weekday evening toning; Sat CZ/Reformer classes are Premium-only", "Full-body range via Les Mills/circuit/boxing; pool/swim; Reformer core/legs",
     777, 1037, "No", "18-mo $14.95/wk = $777/yr; 12-mo $16.95/wk = $881/yr; month-to-month no lock-in $19.95/wk = $1,037/yr; + $55 start-up fee; Standard includes 24/7 gym, group fitness, pool/sauna. Premium $34.95-49.95/wk = $1,817-$2,597/yr adds Coaching Zone (CZ Strength/Fitness/Condition), HYROX and Reformer Pilates - over $1.5k cap",
     0.6, 2, 2, 7, "Low", "Medium", "Good/mixed", "Yes",
     "Best local all-round on Standard: walkable from station, group toning Mon-Thu evenings + pool. Toning-relevant Standard classes: BodyPump/BodyCombat/Core/Abs/Mat Pilates/Boxing; CZ Strength/HYROX/Reformer require Premium (over budget). Live Clubware timetable is in reduced holiday mode; normal pattern from archived normal week",
     "Official Genesis Dandenong join/classes pages Dec 2026 (Standard vs Premium inclusions/prices); archived normal-week Clubware timetable; confirm current timetable/start-up fee"],
    ["High", "Group fitness + swimming", "Dandenong Oasis", "Dandenong",
     "Cnr Heatherton Rd & Cleeland St, Dandenong", "Yes",
     "Oasis live portal Jan 2027 (Oasis-only): SELcius 45m functional HIIT/strength (cap 12) Mon 6:15pm, Wed 6:00am & 6:00pm, Sat 9:00am; SELcius - Box Mon 6:00am, Fri 6:00pm; Core 30m Sat 9:50am; Mat Pilates Tue 10:30am; Aqua/Yoga/Zumba/Lite Pace. Shared membership also covers NPAC (separate row)",
     "Partial - Saturday morning only (Oasis SELcius 9am + Core 9:50am); no Sunday or afternoon/evening toning", "SELcius functional strength/power/cardio (45m coached circuit, cap 12); SELcius-Box upper/core/legs; Core; Mat Pilates core; Aqua low full-body",
     983, 1404, "No", "Group fitness access: casual $21/class = $1,092/yr; 10-visit $189 ($18.90/class) = $983/yr; Gym & Aquatic 12-mo min $20.95/wk = $1,089/yr (includes group fitness + pool); Full Access 6-mo $24.60/wk = $1,279/yr + $40 join; no-min $27/wk = $1,404/yr + join fee; $17/wk gym-only from Jan 2027 excludes group fitness; concession casual $17.90",
     2.6, 4, 10, 20, "Low", "Medium", "Mixed/community", "Yes",
     "Oasis-only: closest cheap local option; SELcius is 45m coached functional/HIIT circuit (not pure barbell strength); Sat 9am SELcius + 9:50am Core; weekday 6:15pm; no BodyPump/Boxing on current live timetable; $20.95/wk membership also unlocks NPAC (separate row); confirm joining fee",
     "Official Oasis memberships/casual/SELcius pages + live PerfectGym portal (club 1, week 18-24 Jan 2027) + class details Dec 2026; confirm joining fee"],
    ["High", "Group fitness + swimming", "Noble Park Aquatic Centre (NPAC)", "Noble Park",
     "9 Memorial Dr, Noble Park", "Yes",
     "Live portal Jan 2027 (in-person): BODYPUMP Mon 9:25am & 5:35pm Heavy, Wed 9:25am & 6:00pm, Thu 6:00am & 6:20pm Heavy, Fri 9:25am, Sat 9:15am, Sun 8:45am; BODYCOMBAT Mon 6:30pm, Fri 5:00pm; LES MILLS CEREMONY full-body strength+cardio circuit (coaches; barbells/sleds/rowers/KBs; cap 16) Mon 5:30pm, Tue 6am & 6pm, Wed 6pm, Thu 6am & 6pm, Fri 6am, Sat 9:30am, Sun 9:45am; Les Mills SHAPES Tue 6am, Wed 8:50 & 9am, Sat 8:25am; live Reformer; Virtual entries are screened not live",
     "Partial - weekend morning only (BodyPump/Ceremony); no afternoon/evening toning", "BODYPUMP barbell high-rep full-body strength/toning; LES MILLS CEREMONY full-body strength+cardio circuit (barbells, sleds, rowers, KBs, battle ropes); BODYCOMBAT upper/arms/core; Core; Reformer core if access confirmed",
     981, 1404, "No", "Group fitness casual $21/class = $1,092/yr; 10-visit $188.70 ($18.87/class) = $981/yr; Gym & Aquatic 12-mo min $20.95/wk = $1,089/yr includes gym + group fitness at NPAC AND Oasis + aquatic; no-min $27/wk = $1,404/yr; concession 10-visit $161 = $837/yr; Reformer/specialty may have extra fee; joining fee not listed - confirm",
     4.7, 7, 18, 18, "Low", "Medium", "Mixed/community", "Yes",
     "Best live coached strength menu under $1.5k: BodyPump + LES MILLS CEREMONY + BodyCombat incl weekend mornings; 4.7km from Dandenong Stn (bike ~18 min); same membership includes Oasis SELcius/Core/pool; Virtual entries are screened not live; confirm Reformer access/joining fee",
     "Live PerfectGym portal (club 2, week 18-24 Jan 2027) + class details + official NPAC/Oasis membership/casual pages Dec 2026; confirm joining fee/Reformer fee"],
    ["High", "Group fitness + courts", "Springers Leisure Centre", "Keysborough",
     "400 Cheltenham Rd, Keysborough", "Yes",
     "Group fitness; stadium courts; Tue 5:30 pm dancercise / 5:45 pm line dancing (school terms)",
     "Partial", "Group fitness varied/full-body; dancercise/line dancing light legs/core/posture; court sport mixed legs/cardio",
     520, 1279, "No", "Dancercise/line dancing $10 prepaid vs $15 casual ($520-780/yr); full membership $24.60/wk 6-mo = $1,279/yr",
     5.2, 6, 21, 27, "Low", "Medium", "Mixed/community", "No",
     "Local council leisure centre; mixed ages"],
    ["Medium", "Dragon boat paddling", "Peninsula Dragonflys", "Carrum / Patterson Lakes",
     "Patterson Lakes Canoe Club, 10 Launching Way, Carrum", "Yes",
     "Tue 6:30 pm; Sat 9 am Come & Try / 9:45 on water", "Partial",
     "Upper-body dominant: back, shoulders, arms, core; some leg drive; strength-endurance not heavy resistance",
     316, 372, "No", "Ongoing annual membership $316; first year $372 incl. shirt; first session + 4-week trial free",
     16.9, 17, 61, 58, "Low", "High", "Good/mixed", "No",
     "Too far for weekly bike/PT: 16.9 km, bike ~61 min each way = ~122 min round trip; PT 58 min; car 17 min only. Removed from Shortlist/Focus"],
    ["Medium", "Rowing", "Carrum Rowing Club", "Bangholme",
     "National Water Sports Centre, 5 Riverend Rd, Bangholme", "Yes",
     "Learn to Row Sun 6:30 am (5-6 wks); rec squad Sat mornings + Wed evenings",
     "Partial", "Good full-body strength-endurance: legs drive, back, core, shoulders/arms; posterior-chain heavy, low impact",
     600, 600, "No", "Listed approx $600 (confirm whether Learn to Row/course or annual membership)",
     11.6, 15, 47, None, "Low", "High", "Good/mixed", "No",
     "Coached team/crew; strong community; early mornings; ~$600 confirm; bike 47 min >45 travel cap and early-Sunday PT not viable - car-only, removed from Shortlist"],
    ["Medium", "Rowing", "Aikman Club Inc", "Bangholme",
     "National Water Sports Centre, 5 Riverend Rd, Bangholme", "Yes",
     "Learn 2 Row Sun 8-10am (6 wks); Come & Try 1st Sun monthly; rec rowing Sun from 7am; Wed 6-8am; Thu 4-6pm",
     "Partial", "Good full-body strength-endurance: legs, back, core, shoulders",
     60, 150, "No", "Senior recreational $60/yr; senior competitive $150/yr (2023 form - confirm current); + $25 joining fee first year; Learn 2 Row $205 one-off; free Come & Try first Sunday",
     12.2, 15, None, None, "Low", "High", "Good/mixed", "No",
     "Very cheap club option; Sunday morning early (not late afternoon); confirm current fees on new-member form",
     "Official Aikman Learn 2 Row page + 2023 membership form; confirm fees"],
    ["Low", "5 km run/walk", "Dandenong parkrun", "Dandenong",
     "Dandenong Park, 42 Pultney St, Dandenong", "Yes", "Every Sat 8 am",
     "Partial", "Legs/cardio only - low resistance; minimal upper-body toning",
     0, 0, "No", "Free", 1.1, 2, None, 13, "Low", "High", "Good/mixed", "No",
     "Free social community; cardio already covered by cycling"],
    ["Medium", "Adult hip hop / jazz", "Cathy-Lea Studios", "Narre Warren",
     "5/15-19 Vesper Dr, Narre Warren", "Yes", "Adult Jazz Mon 6:30 pm; Adult Hip Hop Mon 7:15 pm",
     "No", "Core/legs/balance focus with some upper body - light-medium resistance; choreography endurance",
     936, 936, "No", "Adult 10-class pass $180 = $18/class; first trial free",
     9.6, 11, None, 35, "High", "High", "Good/young adults", "No",
     "Artistic + social; weeknight only"],
    ["Medium", "Adult hip hop", "A2D Dance Studios", "Narre Warren",
     "Narre Warren", "Yes", "Adult Hip Hop (21-65) Wed 8-8:45 pm",
     "No", "Core/legs/balance focus - light-medium resistance; not heavy upper-body load",
     660, 944, "No", "Single class term package $165/term (~4 terms/yr = ~$660, confirm term length) vs $18.15/class x 52 = $944; free trial",
     10.0, None, None, None, "High", "High", "Good/young adults", "No",
     "Artistic + social; Wednesday night"],
    ["Medium", "Adult open dance (18+)", "L&L Movement", "Cranbourne East",
     "The Factory, 65 Berwick-Cranbourne Rd, Cranbourne East", "Yes",
     "Monday nights: contemporary, hip hop, commercial jazz, Broadway, heels; 50 min",
     "No", "Core/legs/balance and some upper body - light-medium, style-dependent",
     1300, 1300, "No", "$25 drop-in x 52; no lock-in",
     17.4, 18, None, None, "High", "High", "Good/18+", "No",
     "Adult-only community; strong artistic expression + social; verify 2027 timetable"],
    ["High", "Breakdance", "JStep Dance", "Cranbourne East",
     "The Factory, 65 Berwick-Cranbourne Rd, Cranbourne East", "Yes",
     "Mon 5-6 pm Break Dance (2027 timetable)", "No",
     "Upper-body/core dominant: shoulders, arms, wrists, core + legs for balance/power; control/skill rather than progressive load",
     962, 1300, "No", "$18.50/class term-paid vs $25 casual if available",
     17.4, 18, None, None, "High", "High", "Good/young adults", "No",
     "Closest verified breakdance; upper/core + artistic; Monday 5-6pm is early weekday evening + 17.4 km - time mismatch for now; confirm other times"],
    ["Low", "Ballroom / Latin social dance", "MarShere Cranbourne", "Cranbourne",
     "Unit 6, 200 Sladen St, Cranbourne", "Yes",
     "Adult beginners Mon 7:30 pm / Wed 6:30 pm / Thu 7:30 pm / Sat 12 pm; social Mon/Thu 8 pm & 1st Sun 7 pm",
     "Partial", "Light legs/core/posture - low toning",
     1664, 1664, "No", "Adult class ~$32 casual estimate x 52; confirm current fees/packs",
     None, None, None, None, "High", "High", "Mixed", "No",
     "Strong social/artistic; partner not required for group classes; Cranbourne ~20 min drive"],
    ["High", "Capoeira class + roda", "Capoeira Senzala Melbourne", "Glen Waverley",
     "6 Mount St (Tue); L1/263 Springvale Rd (Thu), Glen Waverley", "Yes",
     "Tue & Thu 7:30-9 pm", "No",
     "Full-body strength, core and legs plus dance/music; 90-min beginner-friendly class",
     975, 1300, "No", "8-class $150 ($18.75/class) vs $25 casual; 4-class $80 ($20/class)",
     14.9, 15, 58, 45, "High", "High", "Good/mixed adults", "Yes",
     "Best all-in-one for artistic + social + high toning; Tue/Thu evening; bike ~58 min each way at 15 km/h = ~116 min round trip (~2h) - impractical weekly, use car/PT"],
    ["High", "Circuit / strength", "Notting Hill Neighbourhood House - Fun Fitness Circuit", "Notting Hill",
     "37 Westerfield Dr, Notting Hill", "Yes", "Sat 8:30-9:30 am (term-time)",
     "Partial", "Full-body circuit/resistance training; cheap community class",
     260, 520, "No", "$5/session term-paid vs $10 casual",
     13.5, 13, 51, 58, "Low", "Medium", "Mixed/community", "No",
     "Cheapest local circuit; Saturday morning; PT 58 min / bike 51 min is too far for weekly active/PT travel - car-only, removed from Shortlist"],
    ["High", "Circuit / strength", "Caulfield South Community House - Circuit Strength Training", "Caulfield South",
     "450-452 Kooyong Rd, Caulfield South", "Yes", "Wed afternoon (confirm exact time)",
     "No", "Full-body circuit/strength/balance; community class",
     572, 780, "No", "~$11/class term-paid vs $15 casual",
     22.5, 27, 91, 64, "Low", "Medium", "Mixed/community", "No",
     "Over 20 km; cheap community circuit"],
    ["High", "Boxing / kickboxing", "Kickboxing Melbourne (Guests Martial Arts)", "Thornbury",
     "272 Dundas St, Thornbury", "Yes",
     "Mon-Thu 6:30 pm; Tue/Thu 11:15 am; Sat 10:30 am KB HIIT & 11:15 am Boxing Fitness",
     "Partial", "Full-body conditioning, core and strength-endurance",
     1014, 1274, "No", "$19.50/wk concession vs $24.50/wk one class; first class free; 45-min non-contact, 16+",
     38.5, 40, 147, 109, "Low", "High", "Good/mixed 20s-30s", "No",
     "Good value but far from Dandenong"],
    ["High", "Barre", "Barre Fit", "Park Orchards",
     "Domeney Recreation Centre, 50 Knees Rd, Park Orchards", "Yes", "Tue/Thu mornings",
     "No", "Core, glutes, legs, posture/control; lighter upper body",
     1040, 1196, "No", "10-class $200 ($20/class) vs $23 casual; first class free",
     27.6, 26, 116, 114, "Medium", "Medium", "Mixed", "No",
     "Cheap barre but far and weekday mornings"],
    ["High", "Bouldering", "The Crux", "Coburg North",
     "20 Louvain St, Coburg North", "Partial - group via Meetup/Facebook", "Open weekends; group sessions via Melbourne Rock Climbing/Meetup",
     "Partial", "Pulling, grip, shoulders, core; upper-body dominant",
     1040, 1560, "No", "$20 concession vs $23 casual vs $30 with shoes; first-timer 2 weeks $49",
     45.7, 46, 168, 95, "Low", "Medium", "Good/mixed", "No",
     "Very far; solo unless with group"],
    ["High", "Circuit + core", "Northside Boulders - Circuit Sundays", "Northcote",
     "109-113 Helen St, Northcote", "Yes", "Every Sun 1-2 pm",
     "Yes", "Circuit + core; direct full-body conditioning",
     1248, 1612, "Yes", "$24 entry vs + $7 shoe hire; 2-week trial $39 incl. shoes; confirm class surcharge",
     38.5, 37, 143, 85, "Low", "High", "Good/mixed", "No",
     "Best weekend-afternoon time but far from Dandenong"],
    ["High", "Barre", "The Barre Co", "Elsternwick",
     "3 Horne St, Elsternwick", "Yes",
     "Weekday mornings/evenings; Sat 7 am-12 pm; Sun 9-11 am",
     "Partial", "Core, glutes, legs, posture/control; lighter upper body",
     1300, 1820, "Yes", "Membership ~$25/wk (confirm) vs $35 casual; 5-class $129 ($25.80/class); first class $17.50",
     25.7, 27, 100, 71, "Medium", "Medium", "Mixed", "No",
     "Over 20 km; weekend mornings only"],
    ["High", "Calisthenics", "Melbourne Calisthenics", "North Melbourne",
     "12 Lothian St, North Melbourne", "Yes",
     "Foundation Mon/Wed/Fri 5 pm; Sat 10 am Weights, 11 am Cali Strength; Sun 11 am General",
     "Partial", "Full-body bodyweight strength; pull/push/core/legs",
     1326, 1664, "Yes", "10-class pass $255 ($25.50/class) vs single $32; first 2 classes free",
     37.0, 35, 146, 65, "Low", "High", "Good/mixed", "No",
     "Far from Dandenong"],
    ["High", "Barre", "Club Balance", "Hampton",
     "500 Hampton St, Hampton", "Yes",
     "Weekday evenings; Sat/Sun mornings 8 am-12 pm",
     "Partial", "Core, glutes, legs, posture/control; lighter upper body",
     1352, 1664, "Yes", "10-class $260 ($26/class) vs 5-class $140 ($28/class) vs $32 casual",
     22.6, 24, 89, 78, "Medium", "Medium", "Mixed", "No",
     "Over 20 km; weekend mornings only"],
    ["High", "Bouldering social", "CLIMB Melbourne Meetup + Urban Climb Blackburn", "Blackburn",
     "5/15-33 Alfred St, Blackburn", "Yes - Meetup group", "Meetup includes Saturday afternoon climbs",
     "Yes", "Pulling, grip, shoulders, core; upper-body dominant",
     1352, 1716, "Yes", "Entry $26 vs + $7 shoes; first visit $31 + shoes; 2 weeks free after first paid visit; Meetup free",
     23.4, 24, 99, 87, "Low", "High", "Good/mixed", "No",
     "Over 20 km; good for solo motivation"],
    ["High", "Bouldering social", "BlocHaus Port Melbourne", "Port Melbourne",
     "2/359 Plummer St, Port Melbourne", "Partial - social nights", "Open daily; ClimbingQTs first Sat monthly; Sat night socials",
     "Partial", "Pulling, grip, shoulders, core; upper-body dominant",
     1352, 1716, "Yes", "Entry $26 vs + $7 shoes; first-timer 2 weeks with shoes $49; ClimbingQTs $17 incl. shoes monthly",
     37.8, 34, 142, 93, "Low", "Medium", "Good/mixed", "No",
     "Far from Dandenong"],
    ["High", "Capoeira", "Capoeira Melbourne Viralata", "St Kilda / Prahran",
     "Studio 14, 14 Pakington St, St Kilda; 318 Chapel St, Prahran", "Yes",
     "Mon 6:30-8 pm Prahran; Wed 6:30-8 pm & Sat 10 am-12 pm St Kilda",
     "Partial", "Full-body strength/core/legs + dance/music",
     1560, 1560, "Yes", "$30 casual; intro $25 for 3 classes; monthly passes available",
     25.8, 29, 108, 61, "High", "High", "Good/mixed", "No",
     "Over 20 km; St Kilda 25.8 km / Prahran 29.3 km"],
    ["High", "Calisthenics", "Thornbury Calisthenics", "Thornbury",
     "2/1B Matisi St, Thornbury", "Yes", "Beginners Wed 5:30 pm or Sat 9:30 am",
     "Partial", "Full-body bodyweight strength/control",
     1560, 1560, "Yes", "~$30/class; first class free; confirm current rate",
     37.7, 40, 140, 113, "Low", "Medium", "Good/mixed", "No",
     "Far from Dandenong"],
    ["High", "Boxing", "Bam Bam Boxing", "Murrumbeena",
     "17/993 North Rd, Murrumbeena", "Yes",
     "Mon-Fri 6 pm Boxing; Tue 6:45 pm sparring/drills; Thu 5 pm Tyson; Sat 8:15-9:30 am Fight Club",
     "Partial", "Full-body conditioning/core; boxing skills",
     1560, 1560, "Yes", "$30 casual; intro offer $29",
     17.0, 19, 68, 48, "Low", "High", "Good/mixed", "No",
     "No Sunday; 17 km"],
    ["High", "Aerial silks / pole", "Fine Line Studio", "Melbourne CBD",
     "Level 2/8 Rankins Ln, Melbourne CBD", "Yes",
     "Mon-Fri 3-7:30 pm; Sat 10:30 am-2:30 pm; Sun 10:30 am-3:30 pm",
     "Yes", "Upper body, grip, core and control; expressive aerial dance",
     1690, 1690, "Yes", "Membership $32.50/wk for 1 class/wk; intro 4 classes $99 over 20 days",
     34.6, 33, 133, 58, "High", "Medium", "Good/mixed", "No",
     "Far from Dandenong; good weekend afternoon hours"],
    ["High", "Aerial silks / pole / lyra", "The Pole Room", "Narre Warren (nearest)",
     "Unit 11, 5-7 Vesper Dr, Narre Warren; also Rowville, Mitcham, Highett", "Yes",
     "Term classes across week/weekends; next 8-week term starts Mon 11 Jan",
     "Partial", "Upper body, grip, core and control; expressive aerial dance",
     2184, 2184, "Yes", "Single drop-in $42; intro 6 classes $149 over 28 days; one class/wk sufficient",
     9.1, 10, 44, 38, "High", "Medium", "Good/mixed", "No",
     "Very close but expensive; Rowville 10.0 km"],
    ["High", "Capoeira", "Abada-Capoeira Melbourne", "South Melbourne (nearest)",
     "1 Ferrars Pl, South Melbourne; also Carlton North, Footscray", "Yes",
     "South Melbourne Wed 6:30-8 pm; Carlton North Mon/Tue/Thu; Sat 11 am",
     "Partial", "Full-body strength/core/legs + dance/music",
     1140, 1140, "No", "$95/month for one class/week = $1,140/yr (includes unlimited music classes); trial class free; first month $95 unlimited (one-off); 30-day cancellation",
     35.3, 32, 127, 73, "High", "High", "Good/mixed", "No",
     "Under budget but 35 km from Dandenong; Saturday 11am Carlton North is ideal day; confirm timetable",
     "Official Abada membership page Dec 2026"],
    ["High", "Boxing / kickboxing / Muay Thai", "Sting Gym Dandenong", "Dandenong",
     "34 Hutton St, Dandenong", "Yes", "Weeknights 6-8:45 pm (boxing / kickboxing & Muay Thai)",
     "No", "Full-body conditioning/core; striking skills",
     2080, 2600, "Yes", "2 classes/wk $40/wk or unlimited $50/wk, 12-month direct debit; free trial",
     0.4, 1, 2, None, "Low", "High", "Good/mixed", "No",
     "Walkable ~5 min but expensive/contract; no Saturday Dandenong classes listed"],
    ["High", "Boxing / kickboxing / strength circuits", "747 Fitness Dandenong", "Dandenong",
     "34 Hutton St, Dandenong", "Yes",
     "Weeknights 6-8:45 pm; Sat 9 am yoga, 10 am boxing, 10 am strength & conditioning, 11 am kickboxing",
     "Partial", "Full-body range via class choice (strength/circuit/boxing/HIIT)",
     None, None, "Unknown", "Price not published - contact 0401 758 503; classes include Strength & Conditioning, HIIT, Bootcamp, Boxing, Kickboxing, Muay Thai, Learn to Lift, Yoga, Reformer; no lock-in advertised",
     0.4, 1, 2, None, "Low", "High", "Good/mixed", "No",
     "Group classes confirmed on official site/timetable; walkable and Saturday-morning options; only price missing - call/enquire",
     "Official 747 Fitness site/schedule Dec 2026; price on enquiry"],
    ["High", "Boxing / kickboxing / Muay Thai", "Kombat Cardio", "Clayton South",
     "12/14-26 Audsley St, Clayton South", "Yes", "Mon-Sat group classes; no bookings",
     "Partial", "Full-body conditioning/core; pad work",
     1560, 2860, "Yes", "$30 casual vs $55/wk unlimited; glove/shin hire $5",
     11.7, 14, 43, 35, "Low", "High", "Good/mixed", "No",
     "Beginner-friendly; casual rate => $1,560/yr"],
    ["High", "Bouldering", "Boulder Lab Clayton South", "Clayton South",
     "1418a Centre Rd, Clayton South", "No - open gym, solo unless Meetup", "Sat/Sun 8am-8pm; weekdays 9am-10pm (Thu early 6am); group via CLIMB Melbourne Meetup/partner; classes/events extra",
     "Partial", "Pulling, grip, back, shoulders, core; upper-body dominant; light pressing/chest & little loaded legs (fine if cycling covers legs)",
     988, 1508, "No", "10-pass $190 ($19/visit) = $988/yr; student 10-pass $172 = $894/yr; casual $22 + $7 shoes = $29/visit = $1,508/yr (just over cap); membership 12-mo $27.50/wk = $1,430/yr + $39 initiation = $1,469 first year; 6-mo $29.50 = $1,534/yr + $39 (over); week-to-week $34.50 = $1,794/yr + $39",
     10.8, 12, 40, 34, "Low", "Medium", "Good/mixed", "Yes",
     "Budget under cap via 10-pass ($988/yr) or 12-mo membership ($1,469 first year); needs Meetup/partner for group (not coached); casual+shoes $1,508 just over cap; upper-body pulling/grip/back/core",
     "Official Boulder Lab pricing/memberships/portal pages Dec 2026; confirm class/Meetup schedule and current prices"],
    ["High", "Barre / Pilates", "Pilates and Barre with Grace", "Narre Warren",
     "14 Magna Vista Rise, Narre Warren", "Yes",
     "Weekday evenings; Sat 7 am-12 pm; Sun 9-11 am (check barre vs reformer times)",
     "Partial", "Core, glutes, legs, posture/control; light upper body",
     1378, 1508, "No", "10-pack $265 ($26.50/class) vs $29 casual; intro 3 classes $45",
     10.8, 12, 50, 42, "Medium", "Medium", "Good/mixed", "No",
     "Small-group studio; check exact barre schedule"],
    ["Medium", "Boxing / kickboxing / BJJ / gym classes", "XFC Narre Warren", "Narre Warren",
     "12 Deblin Dr, Narre Warren", "Partial - group fitness classes included, confirm", "Gym 24/7; class timetable varies",
     "Partial", "Full-body range via group fitness classes; confirm what is coached",
     829, 829, "No", "Flexible gym membership $15.95/wk; 2026 listing says 35 free group fitness classes included; martial-arts pricing separate",
     10.7, 12, 49, 21, "Low", "Medium", "Good/mixed", "No",
     "Cheap access; confirm which classes are included/coached"],
    ["High", "Reformer Pilates", "NPAC - Reformer Pilates", "Noble Park",
     "9 Memorial Dr, Noble Park", "Yes", "Check timetable",
     "Partial", "Core, glutes, legs, posture/control; light upper body",
     1089, 1300, "No", "Full Access membership ~$20.95/wk = $1,089/yr (includes reformer) vs $25 casual x 52 = $1,300/yr",
     4.7, 7, 18, 18, "Low", "Medium", "Good/mixed", "No",
     "Local core/leg toning; not upper-focused; $25 casual to try"],
    ["High", "Reformer Pilates", "Berwick Pilates", "Berwick",
     "Shop 4/8 Gloucester Ave, Berwick", "Yes", "50+ classes/week, 7 days",
     "Partial", "Core, glutes, legs, posture/control; light upper body",
     1092, 1508, "No", "$21/wk one class = $1,092/yr (or 10-pass $210 = $21/class) vs $29 casual x 52 = $1,508/yr; no lock-in",
     13.6, 15, None, None, "Low", "Medium", "Good/mixed", "No",
     "Good value reformer; 13.6 km"],
    ["High", "Calisthenics / adult gymnastics / handstands", "Pure MVMT - The Playground", "Cranbourne West",
     "5/37 Industrial Circuit, Cranbourne West", "Yes",
     "Mon 6pm Handstand, 7pm Cali; Tue 6pm Rings, 7:15 HIIT; Wed 6pm Mobility, 7pm Cali; Thu 6pm Strength, 7:15 HIIT; Fri 6pm Performance; Sat 9am Performance, 9:45 Cali, 11am Rings (60 min; book, no walk-ins)",
     "Partial", "Good full-body range: push/pull upper body, core, legs, mobility, handstands; high strength-control",
     2080, 3380, "Yes", "Casual $40/class or 5-class $200 ($40/class) = $2,080/yr at 1x/wk; Lite $55/wk (2 classes) = $2,860/yr; Premium $65/wk = $3,380/yr; 7-day trial $30 one-off; no lock-in",
     12.8, 14, None, None, "Medium", "High", "Good/mixed", "No",
     "Group classes and timetable confirmed; over $1.5k budget cap at 1x/week ($40/class); great upper/core fit but expensive",
     "Official Pure MVMT prices/timetable Dec 2026"],
    ["High", "Group fitness classes (BodyPump, circuit, HIIT)", "Genesis Health and Fitness Berwick", "Berwick",
     "18-24 Clyde Rd, Berwick", "Yes", "50+ classes/week across three studios",
     "Partial", "Good full-body range depending class: BodyPump/circuit full body; HIIT mixed",
     1089, 1089, "No", "Standard $20.95/wk incl. group classes = $1,089/yr; Basic $14.95/wk ($777/yr) excludes classes; Premium $39.95/wk ($2,077/yr) adds reformer/HYROX; no lock-in",
     13.6, 14, None, None, "Low", "Medium", "Mixed", "No",
     "Full-service gym with group classes; 13.6 km"],
    ["High", "Group fitness + pool", "Casey ARC", "Narre Warren",
     "10 Patrick Northeast Dr, Narre Warren", "Yes", "Broad timetable check",
     "Partial", "Full-body range across group classes; swimming upper/back/core endurance",
     1339, 1490, "No", "Adult Full Access $57.30/fortnight = $1,490/yr; concession $51.50/fortnight = $1,339/yr; includes gym, group fitness, pools",
     9.8, 12, None, None, "Low", "Medium", "Mixed/family", "No",
     "Council leisure centre; 9.8 km"],
    ["Medium", "Small-group fitness / reformer", "Planet Fitness Fountain Gate", "Narre Warren",
     "64-86 Narre Warren North Rd, Narre Warren", "Yes - small-group training; confirm",
     "Staffed-hours classes; 24/7 gym", "Partial",
     "Full-body in small-group training; reformer core/legs focus",
     365, 424, "No", "From ~$1/day = $365/yr; + $59 join fee first year = $424; Black Card/small-group/reformer terms confirm",
     10.5, 12, None, None, "Low", "Low", "Mixed", "No",
     "Very cheap entry; confirm contract/class quality"],
    ["High", "Karate (adult)", "Australian Shukokai Karate", "Dandenong",
     "38/1-11 Bryants Rd, Dandenong", "Yes", "Contact for class times",
     "Check", "Full-body range with emphasis: legs/hips/core, shoulders/arms, flexibility; endurance over heavy load",
     1680, 1680, "Yes", "$140/month x 12 = $1,680/yr; contact for class times",
     2.2, 3, None, None, "Low", "Medium", "Good/mixed", "No",
     "Closest martial art; dojo community; $1,680/yr over $1.5k cap"],
    ["High", "Brazilian Jiu-Jitsu / wrestling", "South East BJJ", "Dandenong South",
     "31 Abbotts Rd, Dandenong South", "Yes",
     "Adults BJJ Gi Mon/Wed 6:30 pm; No-Gi Mon/Wed 7:30 pm & Fri 5:45 pm; wrestling Tue/Thu 6 pm",
     "No", "Good full-body strength-endurance: back, shoulders, grip, core, hips/legs; very high core/back/forearm load",
     1560, 1560, "Yes", "$30 casual x 52 = $1,560/yr; free trial; membership month-to-month/12-mo rates confirm",
     6.0, 7, None, None, "Low", "High", "Good/mixed", "No",
     "Close; high social/community; full-body grappling strength; casual $1,560/yr over $1.5k cap - ask if membership is cheaper"],
    ["High", "Group fitness + karate", "Shuzoku Martial Arts", "Narre Warren",
     "4/5-7 Vesper Dr, Narre Warren", "Yes",
     "Fitness Class Tue & Thu 6 pm-7 pm (13+, $15 casual/prepaid term); Teens & Adults karate Mon/Wed/Fri 7 pm-8 pm; no Saturday classes",
     "No", "Group fitness full-body circuit; karate legs/core/upper body + flexibility",
     780, 780, "No", "Group fitness $15 casual x 52 = $780/yr (prepaid term discount likely cheaper); karate fees check",
     9.1, 10, 38, 38, "Low", "Medium", "Good/mixed", "Yes",
     "Timetable image confirmed: Fitness Tue/Thu 6-7pm; karate Mon/Wed/Fri 7-8pm; NO Saturday class. 6pm start may be tight after work"],
    ["Medium", "Performance calisthenics (dance/rhythmic)", "Narre Warren Calisthenics Club", "Narre Warren",
     "Factory 2/4-6 Len Thomas Pl, Narre Warren", "Yes",
     "Seniors 17+ Mon 7-10pm; Masters 26+ Tue 7:30-10pm; CaliFit 19+ listed (class time TBC)",
     "No", "Core, legs, posture, flexibility, some upper body - performance/dance-based, medium toning not heavy resistance",
     None, None, "Unknown", "Fees per term + registration; not published online - contact club; 2 free trial classes for new members",
     9.6, 11, None, None, "High", "Medium", "Good/mixed", "No",
     "Adult group classes confirmed; confirm fee and CaliFit adult recreational class",
     "Official club/Calisthenics Victoria pages Dec 2026; fees not published"],
    # Candidates from pasted Google research - cleaned and verification flagged
    ["High", "24/7 gym membership (self-led)", "Revo Fitness - Noble Park / Springvale", "Noble Park / Springvale",
     "Unit 5/450 Princes Hwy, Noble Park; Shop T4 Ouson Plaza, 754-768 Princes Hwy, Springvale", "No - self-led gym",
     "24/7 access; staffed Mon-Thu 9am-8pm, Fri 9am-4pm, Sat/Sun 9am-1pm", "Yes (24/7)",
     "Full-body progressive resistance via machines/free weights; not a class", 504, 660, "No",
     "Level One ~$9.69/wk = ~$504/yr; Level Two ~$12.69/wk = ~$660/yr; confirm current price/access fees/no-lock-in",
     4.6, 6, None, None, "Low", "Low", "Good/mixed", "No",
     "Budget 24/7 gym near Noble Park (4.6 km) and Springvale (7.3 km); solo, not a social group class",
     "Locations/24-7 official Dec 2026; $9.69/$12.69 price from published guide - confirm current price"],
    ["High", "24/7 gym membership (self-led)", "Infinity Gym 24/7 Dandenong", "Dandenong",
     "120 Cheltenham Rd, Dandenong", "No - self-led gym",
     "24/7 access; staffed Mon-Thu 1-9pm, Fri-Sat 1-5pm, Sun unstaffed", "Yes (24/7)",
     "Full-body progressive resistance via machines/free weights; not a class; casual pass $15",
     599, 890, "No",
     "Paid-in-full 12-mo $599/yr; 6-mo $359 (~$718/yr); 3-mo $229 (~$916/yr); Flexi $15.99/wk x 52 = $831/yr + $20 admin + $39 access card = ~$890 first year; official says from $12.99/wk",
     1.4, 2, None, None, "Low", "Low", "Good/mixed", "No",
     "Very close budget 24/7 gym; solo; pasted $14.99/wk is not the official rate - official from $12.99/wk",
     "Official site/FAQ + GymVision Oct 2026"],
    ["High", "Budget council gym (self-led)", "Dandenong Oasis - Oasis Gym only (6-mo)", "Dandenong",
     "Cnr Heatherton Rd & Cleeland St, Dandenong", "No - self-led gym (classes may be included; confirm)",
     "Gym open Mon-Thu 5:30am-9pm, Fri 5:30am-8:30pm, weekends 8am-6pm", "Yes (weekend hours)",
     "Full-body progressive resistance via gym; official page also lists group fitness/pool wording - confirm inclusions",
     863, 903, "No",
     "$16.60/wk x 52 = $863/yr; + $40 join fee (if applicable) = $903 first year; confirm plan inclusions/join fee; alternatives $20.95/wk 12mo ($1,089/yr), $24.60/wk 6mo full access ($1,279/yr), ~$27/wk no lock-in ($1,404/yr), $17/wk gym-only from Jan 2027",
     2.6, 4, 10, 20, "Low", "Low", "Mixed/community", "No",
     "Cheap local gym; solo unless adding Oasis group classes (separate row); confirm whether $16.60 plan includes classes/pool",
     "Official Dandenong Oasis membership page Dec 2026; plan wording ambiguous - confirm at desk"],
    ["High", "24/7 gym + group classes (confirm)", "Snap Fitness 24/7 Dandenong", "Dandenong",
     "Dandenong Plaza, Shop 353, Level 3, Dandenong", "Partial - classes included? verify",
     "24/7 gym; class timetable check", "Yes (24/7)",
     "Full-body gym resistance; classes (if included) add coached full-body/conditioning",
     884, 1040, "No",
     "~$17-20/wk = ~$884-1,040/yr (pasted research estimate; confirm current price and whether group classes are included)",
     1.0, 2, None, None, "Low", "Medium", "Good/mixed", "No",
     "Central Dandenong Plaza location; price/classes unverified",
     "Unverified - from pasted Google research; confirm directly"],
    ["Low", "Adult dance classes (ballroom/social)", "Swish Dance Centre", "Dandenong South",
     "Unit 7/10 Assembly Dr, Dandenong South", "Yes",
     "Mon-Fri 10am-9:30pm; Sat 9am-3:30pm; adult class times confirm", "Partial (Sat daytime)",
     "Core/legs/balance and posture; light upper-body; low-medium toning; good artistic/social",
     832, 832, "No",
     "$16/class adult single x 52; instructional social $16; private $85/hr; official adult price $16 (pasted said $15-16)",
     4.1, 5, None, None, "High", "High", "Good/mixed", "No",
     "Very close and cheap; social/artistic; lower-body/core focus rather than upper resistance",
     "Official Swish site Dec 2026; confirm adult class times"],
    ["Low", "Adult ballroom/Latin dance + social", "Granada Dance Centre", "Hallam",
     "Studio 8, cnr Hallam Rd & Keppel Dr, Hallam", "Yes",
     "Fri beginner 6:30pm, intermediate 7:30pm, advanced+social 8:30pm; Fri social 8-10:30pm; Mon 6-week courses",
     "Partial (Fri evening, not Sat/Sun afternoon)",
     "Legs/core/posture and balance; light upper-body; low toning; strong social/artistic",
     780, 1040, "No",
     "$15/class x 52 = $780/yr; advanced+social $20 x 52 = $1,040/yr; Friday mini social $10 or $5 with class; Monday 6-week course $90",
     7.4, 9, None, None, "High", "High", "Good/mixed", "No",
     "No partner required; Friday-night social; lower-body/core focus rather than upper-body toning",
     "Official Granada site Dec 2026"],
    ["Medium", "Adult street/choreography dance", "Ascendant Dance Studios", "Clayton South",
     "Unit 3/73 Main Rd, Clayton South VIC 3169", "Yes",
     "Mon/Tue/Wed/Thu evening classes; Sat 10am-3pm; Sun 5-9pm (check casual timetable)",
     "Yes (weekend)", "Core/legs/balance, light upper; cardio/legs choreography; medium-low resistance",
     1092, 1196, "No",
     "10-class pass $210 ($21/class) = $1,092/yr; casual $23 x 52 = $1,196/yr; 5-class $105; monthly $300; yearly unlimited $1,500",
     10.5, 13, None, None, "High", "High", "Good/young adults", "No",
     "Weekend hours fit; casual/10-pass; artistic/social; lower-body/core rather than upper resistance",
     "Official Ascendant site/Mindbody/price guide Dec 2026; confirm weekend class timetable"],
    ["Medium", "Social badminton", "Energy Badminton Centre", "Springvale",
     "2/4 Brough St, Springvale VIC 3171", "Yes",
     "Sat night 8-11pm ($18); Sun night 8-10pm ($18); Sun 10am-12pm ($14); Fri 6-8pm ($16); Thu 8-10:30pm ($18-20); check current socials",
     "Yes (Sat night / Sun)", "Shoulders/arms/grip/core + legs; interval sport; moderate toning",
     728, 936, "No",
     "Social sessions $14-20/session: Sun 10am $14 ($728/yr), Fri $16 ($832/yr), Sat night $18 ($936/yr), Sun night $18; court hire $28/hr weekends if booking own; $20 sessions = $1,040/yr",
     7.5, 9, 30, 24, "Low", "High", "Good/mixed", "Yes",
     "Saturday night 8-11pm fits Saturday all day; Sunday night 8-10pm; cheap group/social; upper moderate",
     "Energy Badminton/LoveMyBadminton listings Dec 2026; confirm session times/prices"],
    ["Medium", "Social volleyball (indoor beach)", "Dandenong Stadium / State Volleyball Centre", "Dandenong North",
     "270 Stud Rd, Dandenong North", "Yes",
     "Tue Turn Up & Play indoor beach ~6:30-8:30pm (seasonal); Thu social beach fours; Wed pairs; verify current season",
     "No", "Legs/shoulders/core/arms; interval team sport; moderate upper (spiking/serving)",
     520, 1144, "No",
     "Per-player/night from pasted/older listings: Thu ~$10-15 (~$520-780/yr), Tue ~$16-22 (~$832-1,144/yr); current season/team fees and Volleyball Victoria membership may apply - verify",
     3.9, 6, 17, 22, "Low", "High", "Good/young adults", "Yes",
     "Excellent local social team option under cap; late weeknight (~6:30pm) moderate upper/shoulders toning",
     "Locations/prices partly from 2024-26 pages; verify current season prices"],
    ["Medium", "Social sport competitions", "Springers Leisure Centre - social competitions", "Keysborough",
     "400 Cheltenham Rd, Keysborough", "Yes",
     "Weeknights 6:30-10pm (sport dependent)", "No",
     "Mixed legs/core/arms depending sport; moderate toning; team social",
     676, 988, "No",
     "~$13-19/player/game x 52 from pasted research; verify current season fees",
     5.2, 6, 21, 27, "Low", "High", "Good/mixed", "No",
     "Local social sport; weeknights; verify sports/times",
     "Pasted research; confirm current fees/timetable"],
    ["High", "BJJ / Taekwondo / group fitness", "Raptor Taekwondo & BJJ", "Narre Warren",
     "28 Vesper Dr, Narre Warren", "Yes",
     "BJJ/Taekwondo classes; open Mon-Fri 6:30am-8:30pm, Sat 8:30am-1:30pm (timetable confirm)",
     "Partial", "BJJ: full-body grappling strength/grip/core; Taekwondo: legs/core/upper endurance; group fitness conditioning",
     1560, 1560, "No",
     "$60/fortnight for BJJ or Taekwondo = $1,560/yr; includes up to 4 classes/week; free trial; 2-week cancellation policy; multi-program $100/fortnight",
     9.1, 10, None, None, "Low", "High", "Good/mixed", "No",
     "Free trial; good local martial-arts alternative; over $1.5k cap at $60/fortnight",
     "Official Raptor site/Clubm pricing Dec 2026; confirm current timetable/price"],
    ["High", "Taekwondo (adult)", "Pacific International Taekwondo Narre Warren", "Narre Warren",
     "Don Bosco Primary School, Princes Hwy, Narre Warren", "Yes",
     "Mon & Thu 6:00-7:30pm", "No",
     "Full-body kicking/striking/blocking/conditioning; moderate upper + legs/core",
     None, None, "Unknown",
     "2 free beginner classes; adult start-up $89 includes first month/lifetime membership + uniform (one-off); ongoing monthly fee not published - confirm",
     None, None, None, None, "Low", "Medium", "Good/mixed", "No",
     "Very cheap trial/start-up; confirm ongoing monthly fee; earlyish weeknight 6pm",
     "Official/StartLocal listing Dec 2026; ongoing fee not published"],
    ["Medium", "Paddling (kayak/canoe/outrigger)", "Patterson Lakes Canoe Club", "Carrum",
     "10 Launching Way, Carrum VIC 3197", "Yes",
     "Club paddles/come & try sessions; check timetable (weekends common)",
     "Partial", "Back/shoulders/core/arms strength-endurance + balance; moderate toning",
     160, 295, "No",
     "Adult membership $295/yr; full-time student/concession $160/yr; junior $125; Come & Try $80 for up to 4 x 30-min sessions incl. boat/paddle/PFD; club gym onsite",
     16.9, 17, None, 58, "Low", "High", "Good/mixed", "No",
     "Social outdoor paddling club; similar to dragon boat/rowing; 16.9 km; confirm paddling schedule",
     "Official PLCC FAQ/membership pages; confirm current fees/times"],
    ["Medium", "Archery", "Archery Ascension", "Dandenong North",
     "165 Brady Rd, Dandenong North VIC 3175", "Yes",
     "Range Sat/Sun 7:30am-1pm; beginner courses Saturdays; membership sessions by appointment",
     "Partial", "Back/shoulders/arms/grip + core (draw/haul); low cardio; moderate toning",
     400, 480, "No",
     "Adult membership $40/month = $480/yr or $400/yr yearly; concession $20/month; 4-week beginner courses $80/session members or $110/session non-members ($320-440 course)",
     5.0, 7, None, None, "Low", "Medium", "Good/mixed", "No",
     "Upper back/shoulders/grip but low cardio; weekend mornings not late PM; 5 km from Dandenong",
     "Official Archery Ascension membership/courses Dec 2026"],
    ["High", "Swimming / Aqua Fit", "Dandenong Oasis - pool & Aqua Fit", "Dandenong",
     "Cnr Heatherton Rd & Cleeland St, Dandenong", "Partial - lap swim solo; Aqua Fit coached group class",
     "Lap swim open hours (weekends 8am-6pm); Aqua Fit class timetable (e.g. Sat classes - check live timetable)",
     "Yes (Saturday)", "Low-moderate: back/shoulders/core endurance; Aqua Fit light full-body; little leg hypertrophy",
     445, 520, "No",
     "10-swim pass $85.50 ($8.55/visit = $445/yr) vs $10 casual swim = $520/yr; Aqua Fit uses group fitness pricing (casual $21 / 10-visit $189 = $983-1,092/yr)",
     2.6, 4, 10, 20, "Low", "Medium", "Mixed/community", "No",
     "Swimming is mostly solo low-impact cardio/upper endurance; Aqua Fit is the group format; low toning vs gym/classes",
     "Official Dandenong Oasis casual prices/aquatic pages Dec 2026"],
    ["Medium", "Adult swim squad", "Casey Seals Masters Swimming Club", "Narre Warren",
     "Casey ARC, 10 Patrick Northeast Dr, Narre Warren VIC 3805", "Yes",
     "Mon & Wed 7:00-8:30pm", "No",
     "Back/shoulders/arms/core endurance; low impact; moderate toning",
     889, 1248, "No",
     "$65/10-swim card ($6.50/session = $338/yr at 1x/wk) + Casey ARC casual swim $10.60 peak ($551/yr) = ~$889/yr; or Casey ARC Aquatic membership $35/fortnight ($910/yr) + squad = $1,248/yr; first 4 swims free (one-off)",
     9.8, 12, 38, 36, "Low", "High", "Good/mixed", "Yes",
     "Adult 18+, can swim a few lengths; coached group squad Mon/Wed 7pm (late weekday evening); pool entry extra; social masters club",
     "Official Casey Seals/Casey Leisure Dec 2026; confirm current fees/timetable"],
    ["High", "Functional fitness / HYROX / obstacle / CrossFit-style", "Local boxes/gyms (F45/BFT/CrossFit/HYROX - verify Dandenong/Casey)", "Melbourne",
     "Local gyms/boxes (verify)", "Yes", "Classes often early mornings/evenings/weekends", "Partial",
     "Full-body strength-endurance + grip/core; high toning but intensity/recovery demands",
     2080, 3640, "Yes", "Boutique unlimited memberships ~$40-70/wk; drop-ins/packs often cheaper for 1x/week - verify",
     None, None, None, None, "Low", "High", "Good/mixed", "No",
     "High toning but typically expensive/contract; check drop-in or 1-class options",
     "Generic category - verify local providers/prices"],
    ["High", "Parkour / adult gymnastics (other gyms)", "Other local parkour/gymnastics gyms (verify)", "Melbourne",
     "Other providers verify; Pure MVMT cost/timetable now in its own row", "Yes", "Class times vary", "Check",
     "Full upper (push/pull/handstand) + core/grip + legs/control",
     None, None, "Unknown", "Other gyms verify; Pure MVMT row has confirmed $2,080+/yr",
     None, None, None, None, "Medium", "High", "Good/mixed", "No",
     "Other providers unverified; Pure MVMT specific row is confirmed over budget",
     "Other providers unverified"],
    ["Medium", "Trail running / masters athletics", "Dandenongs Trail Runners / Casey Cardinia Masters", "Dandenong Ranges / Casey",
     "Dandenongs Trail Runners (club runs); Casey Fields/Pakenham (Masters 30+)", "Yes",
     "Casey Masters Mon 6pm Casey Fields, Wed 6:30pm Pakenham (30+ only); DTR run training coming soon",
     "Partial", "Legs/core/glutes/endurance; low direct upper-body toning",
     40, 40, "No", "Dandenongs Trail Runners membership $40/yr (excludes Aths Vic); Casey Cardinia Masters club $115 + AV package from $195 (30+ only)",
     None, None, None, None, "Low", "Medium", "Good/mixed", "No",
     "DTR cheap but training not yet running; Casey Masters starts at 30+; legs/cardio focus",
     "Official DTR/Casey Cardinia pages Dec 2026"],
    ["Medium", "Surf/skate/snowboard/mountain bike", "Local clubs/outdoor Meetups (verify)", "Melbourne",
     "Outdoor venues/clubs (verify)", "Partial - group/Meetups", "Weekends/holidays; weather-dependent", "Yes",
     "Core/legs/balance + some grip/upper; sport-dependent; medium toning",
     None, None, "Unknown", "Equipment/lessons/passes can be costly - verify; Dandenong Skatepark free (solo)",
     None, None, None, None, "Medium", "High", "Good/young adults", "No",
     "Fun outdoor/social; toning is medium and weather/gear dependent; not a cheap structured weekly class",
     "Generic category - local groups not verified"],
    # Squash / other racquet sports
    ["Medium", "Squash (casual court / club social)", "Dandenong Oasis Squash Courts", "Dandenong",
     "Cnr Heatherton Rd & Cleeland St, Dandenong", "Partial - casual pair or club social/pennant (not drop-in class)",
     "Court hire during centre hours (Mon-Thu 5:30am-9pm, Fri to 8:30pm, Sat/Sun 8am-5pm); local players twice weekly - check current club times",
     "Partial", "High-intensity intervals: legs, core, shoulders/arms, grip; upper moderate-high, great cardio",
     410, 819, "No", "Court hire $31.50/hr: ~$819/yr per player for 2 players weekly; ~$410/yr each for 4 players rotating; club/pennant fees confirm; booking 2 weeks ahead",
     2.6, 4, 10, 20, "Low", "Medium", "Mixed", "No",
     "3 courts; local squash/racquetball players twice weekly; caution: Oasis site redevelopment planned - squash courts campaigning for retention, confirm future availability",
     "Official Dandenong Oasis facility/casual prices + Dandenong Star Journal 2026 articles; confirm court availability/club"],
    # Pickleball
    ["Medium", "Social pickleball", "Pickleball 365 / Noble Park Tennis & Pickleball Club", "Noble Park",
     "Parkfield Reserve, Ellendale Rd, Noble Park; indoor sessions at Noble Park Community Centre",
     "Yes", "Mon adult Come & Try 6:30-8:30pm (council series; check next dates); social/beginner sessions via Pickleball 365 OpenSports",
     "Partial", "Shoulders/arms/grip/core + legs; moderate toning; very social beginner-friendly",
     520, 1300, "No", "~$10-25/session; council Come & Try sessions historically free; Pickleball 365 sessions book via OpenSports - confirm current fees/schedule",
     6.4, 10, 26, 30, "Low", "High", "Good/mixed", "No",
     "Closest pickleball; Monday 6:30pm late weekday; group only, no partner needed; verify current sessions",
     "KeepActive/Love Pickle/Greater Dandenong listings Dec 2026; confirm fees/schedule"],
    ["Medium", "Social pickleball", "PickleBoom Springvale", "Springvale",
     "16 Newcomen Rd, Springvale VIC 3171",
     "Yes", "Social play / beginner clinics / court bookings; venue open 8am-11pm daily (check social schedule)",
     "Partial", "Shoulders/arms/grip/core + legs; moderate toning; social",
     780, 1040, "No", "Standard membership $9.99/wk ($519/yr) + member social $5 off-peak/$10 peak (~$260-520/yr) = ~$780-1,040/yr; Newbie Pass $49.99 for 30 days (up to 4 clinics + 8 socials, one-off); verify",
     7.5, 11, 30, 27, "Low", "High", "Good/mixed", "No",
     "New indoor venue; near Energy Badminton; confirm social session times; good cheap social alternative",
     "Official PickleBoom site Dec 2026; confirm session times and current fees"],
    ["Medium", "Social pickleball", "Pickleball Casey", "Narre Warren / Berwick",
     "Fleetwood Primary School, Narre Warren; Beaconhills College, Berwick",
     "Yes", "Tue/Thu nights 5:30-7pm & 7-8:30pm (Fleetwood); Wed 6:30-8pm & Sun 10-11:30am (Beaconhills); Intro Wed/Sun",
     "Partial", "Shoulders/arms/grip/core + legs; moderate toning; social beginner-friendly",
     624, 1300, "No", "$12/session social (~$624/yr) or Intro to Pickleball $25pp; verify current pricing/session frequency",
     11.8, 13, 47, 29, "Low", "High", "Good/mixed", "No",
     "All equipment provided; Tuesday 7pm late weekday; Sunday morning not late; 11.8 km (bike >45 at 15km/h)",
     "Official Pickleball Casey/KeepActive Dec 2026; confirm current schedule/fees"],
    # Generic medium/low categories from earlier tiers (no fixed provider)
    ["Medium", "Street / hip-hop / contemporary / afro dance", "Typical category range", "Melbourne",
     "Various studios", "Yes", "Weekday evenings; some Sat/Sun daytime/afternoon", "Check",
     "Full-body movement, core and legs; high artistic/social; toning depends on conditioning content",
     1248, 1560, "No", "24-30 casual; packs ~$24-26/class x 52", None, None, None, None,
     "High", "High", "Good/young adults", "No", "Generic category row; see specific studios above"],
    ["Medium", "Zumba Toning / dance fitness", "Typical category range", "Melbourne",
     "Various studios", "Yes", "Sat late morning/daytime, weekday evenings", "Partial",
     "Light resistance + cardio; medium-low toning",
     780, 1040, "No", "15-20 casual x 52", None, None, None, None,
     "Medium", "Medium", "Mixed", "No", "Generic category row"],
    ["Medium", "Social team sport", "Typical category range", "Melbourne",
     "Leagues/clubs", "Yes", "Weekday evenings; Sun afternoon/evening for some leagues", "Partial",
     "Interval cardio, agility and legs; varied upper body/core depending sport",
     560, 830, "No", "$10-15/wk team fee + ~$40-50/yr insurance/registration", None, None, None, None,
     "Low", "High", "Good/20s-30s", "No", "Basketball, badminton, netball, volleyball, futsal; generic row"],
    ["Low", "Social/Latin partner dance class", "Typical category range", "Melbourne",
     "Various studios", "Yes", "Weeknights; Sat afternoon; Sun evening class + social", "Partial",
     "Mostly cardio/coordination and light leg/core work",
     936, 1040, "No", "18-20 casual; 5-class cards ~$90; class+social ~$35/night (~$1,820/yr)", None, None, None, None,
     "High", "High", "Good/20s-30s", "No", "Salsa, bachata, tango; generic category row"],
    ["Low", "Partner dance social night", "Typical category range", "Melbourne",
     "Various venues", "Yes - social not class", "Fri/Sat/Sun evenings", "Yes",
     "Little structured training; low toning",
     520, 1820, "Yes", "$10-35/night x 52", None, None, None, None,
     "High", "High", "Good/20s-30s", "No", "Add-on rather than weekly workout"],
    ["Low", "Run club / social cycling club / hiking Meetup", "Typical category range", "Melbourne",
     "Various clubs/Meetups", "Yes", "Mostly mornings or weekday evenings", "Partial",
     "Legs/cardio; low added toning beyond cycling",
     0, 260, "No", "Free-$5/session x 52", None, None, None, None,
     "Low", "High", "Mixed", "No", "Social/cardio first"],
]


def fill_for_yearly(ws, col_letter: str, min_row: int, max_row: int):
    green = PatternFill("solid", fgColor="C6EFCE")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    red = PatternFill("solid", fgColor="FFC7CE")
    ws.conditional_formatting.add(
        f"{col_letter}{min_row}:{col_letter}{max_row}",
        CellIsRule(operator="lessThanOrEqual", formula=["1000"], fill=green),
    )
    ws.conditional_formatting.add(
        f"{col_letter}{min_row}:{col_letter}{max_row}",
        CellIsRule(operator="between", formula=["1000.01", "1500"], fill=yellow),
    )
    ws.conditional_formatting.add(
        f"{col_letter}{min_row}:{col_letter}{max_row}",
        CellIsRule(operator="greaterThan", formula=["1500"], fill=red),
    )


def fill_for_distance(ws, col_letter: str, min_row: int, max_row: int):
    green = PatternFill("solid", fgColor="E2EFDA")
    yellow = PatternFill("solid", fgColor="FFF2CC")
    red = PatternFill("solid", fgColor="FCE4D6")
    ws.conditional_formatting.add(
        f"{col_letter}{min_row}:{col_letter}{max_row}",
        CellIsRule(operator="lessThanOrEqual", formula=["10"], fill=green),
    )
    ws.conditional_formatting.add(
        f"{col_letter}{min_row}:{col_letter}{max_row}",
        CellIsRule(operator="between", formula=["10.01", "20"], fill=yellow),
    )
    ws.conditional_formatting.add(
        f"{col_letter}{min_row}:{col_letter}{max_row}",
        CellIsRule(operator="greaterThan", formula=["20"], fill=red),
    )


def upper_profile(activity, provider):
    """Return (summary, chest, back, shoulders, arms, core, grip) ratings."""
    t = f"{activity} {provider}".lower()
    H, M, L, N = "High", "Medium", "Low", "None"

    if any(k in t for k in ["parkrun", "run club", "social cycling club", "hiking meetup", "track/sprint/jump"]):
        return ("No direct upper - legs/core/cardio only", N, N, N, N, L, N)
    if "volleyball" in t:
        return ("Upper moderate (shoulders/spiking) + core/legs", L, M, H, M, M, L)
    if any(k in t for k in ["racquet sports", "squash", "tennis", "badminton", "padel"]):
        return ("Shoulders/arms/grip/core + legs (racquet sport)", L, M, H, H, M, H)
    if any(k in t for k in ["team court/field", "basketball", "netball", "futsal", "touch footy"]):
        return ("Mixed upper/legs/core (team sport; sport-dependent)", L, M, M, M, M, L)
    if any(k in t for k in ["water polo", "swim squad"]) or (
        any(k in t for k in ["swimming", "aqua fit"]) and "group fitness" not in t
    ):
        return ("Back/shoulders/arms endurance + core; water polo adds legs", M, H, H, M, M, L)
    if any(k in t for k in ["paddling", "stand-up paddle", "kayak", "canoe", "outrigger"]):
        return ("Back/shoulders/core/arms strength-endurance + balance", M, H, H, M, H, M)
    if "archery" in t:
        return ("Back/shoulders/arms/grip + core; low cardio", L, H, H, M, M, H)
    if any(k in t for k in ["hyrox", "obstacle", "crossfit", "functional fitness"]):
        return ("Full-body strength-endurance + grip/core", H, H, H, H, H, H)
    if "parkour" in t or "adult gymnastics" in t:
        return ("Full upper (push/pull/handstand) + core/grip + legs/control", H, H, H, H, H, H)
    if any(k in t for k in ["surf", "skate", "snowboard", "mountain bike"]):
        return ("Core/legs/balance + some grip/upper (sport-dependent)", L, M, M, L, H, M)
    if "social team sport" in t or "social sport competitions" in t:
        return ("Mixed upper/legs/core (sport-dependent)", L, M, M, M, M, L)
    if "performance calisthenics" in t or "narre warren calisthenics" in t:
        return ("Core/legs/posture; light upper (dance/performance calisthenics)", L, L, M, L, H, N)
    if "calisthenics" in t or "adult gymnastics" in t or "handstand" in t:
        return ("Full upper (push/pull/handstand) + core/grip", H, H, H, H, H, H)
    if "reformer pilates" in t or "pilates and barre" in t or "barre / pilates" in t:
        return ("Core/glutes/legs focus; light upper body", L, M, L, L, H, L)
    if "barre" in t:
        return ("Lower-body/core focus; minimal direct upper body", N, L, L, L, H, N)
    if "breakdance" in t:
        return ("Upper-body/core dominant (shoulders, arms, core) + grip/balance", M, M, H, H, H, H)
    if "ballroom" in t or "partner dance" in t or "social/latin partner" in t:
        return ("Light core/posture; no meaningful upper resistance", N, L, L, L, L, N)
    if "dance" in t or "zumba" in t:
        return ("Core/legs/balance; light upper body", N, L, L, L, M, N)
    if "capoeira" in t:
        return ("Good upper/core + full body (dance/martial art)", M, M, M, M, H, M)
    if "bjj" in t or "jiu-jitsu" in t or "wrestling" in t:
        return ("Full upper + grip/back/core (grappling)", M, H, H, H, H, H)
    if "boxing" in t or "kickboxing" in t or "muay thai" in t:
        return ("Upper + core (striking/pushing)", M, M, H, H, H, M)
    if "karate" in t or "taekwondo" in t:
        return ("Full-body range; moderate upper + core/flexibility", M, M, M, M, H, L)
    if "bouldering" in t or "climbing" in t:
        return ("Full upper + grip/core (pulling dominant)", M, H, H, H, H, H)
    if "aerial" in t or "silks" in t or "pole" in t or "lyra" in t:
        return ("Full upper + grip/core (aerial pulling/control)", M, H, H, H, H, H)
    if "dragon boat" in t:
        return ("Upper/back/core dominant + some legs", M, H, H, M, H, M)
    if "rowing" in t:
        return ("Full-body posterior chain; upper/back/core moderate-high", M, H, M, M, H, M)
    if any(k in t for k in ["revo fitness", "infinity gym", "snap fitness", "oasis gym only"]):
        return ("Full upper (self-led gym: chest/back/shoulders/arms/core/grip)", H, H, H, H, H, H)
    if any(k in t for k in ["group fitness", "bodypump", "circuit", "bootcamp", "hiit", "planet fitness", "casey arc", "genesis"]):
        return ("Full upper via class choice (pushing/pulling/core/grip)", H, H, H, H, H, M)
    if "boxing / kickboxing / bjj / gym classes" in t:
        return ("Full upper via gym/classes (confirm coached content)", H, H, H, H, H, M)
    return ("Mixed/varied - check class content", M, M, M, M, M, L)


def time_fit(slot):
    """Classify weekly slot against the preferred-time rule."""
    s = slot.lower()
    # 24/7 or any Saturday slot is ideal (Saturday all day is preferred)
    if "24/7" in s:
        return "Ideal - Saturday (24/7 access)"
    if "sat" in s:
        return "Ideal - Saturday"
    # Sunday late afternoon / evening is ideal; Sunday earlier is possible
    if "sun" in s:
        if any(k in s for k in ["afternoon", "evening", "5-9", "5 pm", "6 pm", "7 pm"]):
            return "Ideal - Sunday late afternoon/evening"
        if any(k in s for k in ["sun 5", "sunday 5", "sun evening"]):
            return "Ideal - Sunday late afternoon/evening"
        return "Possible - Sunday earlier (not late afternoon/evening)"
    if "weekend" in s:
        return "Possible - weekend daytime (check Sat/Sun late)"
    # Weekday evening: later (~6:30pm+) is preferred for prep/travel
    if any(k in s for k in ["7 pm", "7:15", "7:30", "8 pm", "8:15", "8:30", "9 pm", "evening", "night"]):
        if any(k in s for k in ["5 pm", "5:30", "6 pm", "6:15", "6:30"]):
            return "Good - late weekday evening (check start time)"
        return "Good - late weekday evening"
    if any(k in s for k in ["5 pm", "5:15", "5:30", "6 pm", "6:15", "6:30"]):
        return "Possible - early weekday evening (prefer later)"
    if "morn" in s or "am" in s:
        return "Poor - weekday morning/daytime"
    return "Check timetable"


def write_table(ws, headers, rows, table_name, start_row=1):
    header_fill = PatternFill("solid", fgColor="1F4E3D")
    header_font = Font(color="FFFFFF", bold=True)
    thin_fill = PatternFill("solid", fgColor="F2F2F2")
    for c, h in enumerate(headers, 1):
        cell = ws.cell(row=start_row, column=c, value=h)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(vertical="center", wrap_text=True)
    for r_idx, row in enumerate(rows, start_row + 1):
        for c_idx, val in enumerate(row, 1):
            cell = ws.cell(row=r_idx, column=c_idx, value=val)
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            if (r_idx - start_row) % 2 == 0:
                cell.fill = thin_fill
    end_row = start_row + len(rows)
    end_col = len(headers)
    ws.freeze_panes = f"A{start_row + 1}"
    from openpyxl.utils import get_column_letter
    ref = f"A{start_row}:{get_column_letter(end_col)}{end_row}"
    table = Table(displayName=table_name, ref=ref)
    style = TableStyleInfo(name="TableStyleMedium9", showRowStripes=True,
                           showColumnStripes=False, showFirstColumn=False,
                           showLastColumn=False)
    table.tableStyleInfo = style
    ws.add_table(table)
    return end_row


def upper_short(ratings):
    names = ["Chest", "Back", "Shoulders", "Arms", "Core", "Grip"]
    picked = [n for n, v in zip(names, ratings) if v in ("High", "Medium")]
    return ", ".join(picked) if picked else "No direct upper"


def main():
    rows = []
    for raw in ROWS:
        r = list(raw)
        if len(r) == 22:
            r.append("Official/provider page Dec 2026 (confirm current)")
        verification = r[22]
        low, high = r[9], r[10]
        if low is None:
            budget = "Unknown - confirm"
        elif low <= 1500:
            budget = "Yes"
        else:
            budget = "No - over $1.5k"
        if high is None:
            expensive = "Unknown"
        elif high > 1500:
            expensive = "Yes - high >$1.5k"
        else:
            expensive = "No"
        tier = "Top" if (r[2] in TOP_PROVIDERS or "Functional fitness / HYROX" in r[1]) else r[0]
        upper_vals = list(upper_profile(r[1], r[2])[1:])
        final = [
            tier, r[1], r[2], r[4], r[6], r[7], time_fit(r[6]),
            *upper_vals,
            low, high, expensive, budget, r[12], r[13], r[14], r[15], r[16],
            r[17], r[18], r[19], r[21], verification,
        ]
        assert len(final) == len(HEADERS), (len(final), final[2])
        rows.append(final)

    wb = Workbook()
    ws = wb.active
    ws.title = "Candidates"
    end_row = write_table(ws, HEADERS, rows, "CandidatesTable")
    widths = [
        12, 30, 38, 42, 48, 16, 34, 10, 10, 12, 12, 12, 12, 14, 14, 16, 16, 52,
        14, 10, 10, 10, 14, 14, 18, 52, 46,
    ]
    from openpyxl.utils import get_column_letter
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.row_dimensions[1].height = 60
    for col in (14, 15):
        for r in range(2, end_row + 1):
            ws.cell(row=r, column=col).number_format = '"$"#,##0'
    for r in range(2, end_row + 1):
        ws.cell(row=r, column=19).number_format = '0.0'
    for col in (20, 21, 22):
        for r in range(2, end_row + 1):
            ws.cell(row=r, column=col).number_format = '0'
    fill_for_yearly(ws, "N", 2, end_row)
    fill_for_yearly(ws, "O", 2, end_row)
    fill_for_distance(ws, "S", 2, end_row)

    tier_order = {"Top": 0, "High": 1, "Medium": 2, "Low": 3}

    # Shortlist sheet: full candidate columns, sorted by toning tier then cost
    short_rows = [r for r in rows if r[2] in SHORTLIST_PROVIDERS]
    short_rows.sort(key=lambda r: (
        tier_order.get(r[0], 9),
        r[13] if r[13] is not None else 999999,
        r[18] if isinstance(r[18], (int, float)) else 999999,
    ))
    ws_short = wb.create_sheet("Shortlist")
    end_short = write_table(ws_short, HEADERS, short_rows, "ShortlistTable")
    for i, w in enumerate(widths, 1):
        ws_short.column_dimensions[get_column_letter(i)].width = w
    ws_short.row_dimensions[1].height = 60
    for col in (14, 15):
        for r in range(2, end_short + 1):
            ws_short.cell(row=r, column=col).number_format = '"$"#,##0'
    for r in range(2, end_short + 1):
        ws_short.cell(row=r, column=19).number_format = '0.0'
    fill_for_yearly(ws_short, "N", 2, end_short)
    fill_for_yearly(ws_short, "O", 2, end_short)
    fill_for_distance(ws_short, "S", 2, end_short)

    # Focus sheet: small quick-decision view, group-only ideal options
    by_provider = {r[2]: r for r in rows}
    focus_headers = [
        "Toning tier", "Option", "Activity", "Best time / slot",
        "Low yearly (AUD)", "High yearly (AUD)", "Upper-body areas", "Why it fits",
        "Timetable / booking",
    ]
    focus_rows = []
    for provider in FOCUS_PROVIDERS:
        fr = by_provider.get(provider)
        if not fr:
            continue
        best_time, why = FOCUS_INFO.get(provider, (fr[4], fr[25]))
        focus_rows.append([
            fr[0], fr[2], fr[1], best_time, fr[13], fr[14],
            upper_short(fr[7:13]), why, FOCUS_LINKS.get(provider, ""),
        ])
    focus_rows.sort(key=lambda r: (
        tier_order.get(r[0], 9),
        r[4] if r[4] is not None else 999999,
    ))
    ws_focus = wb.create_sheet("Focus")
    end_focus = write_table(ws_focus, focus_headers, focus_rows, "FocusTable")
    focus_widths = [12, 38, 30, 44, 14, 14, 34, 58, 50]
    for i, w in enumerate(focus_widths, 1):
        ws_focus.column_dimensions[get_column_letter(i)].width = w
    ws_focus.row_dimensions[1].height = 42
    for r in range(2, end_focus + 1):
        cell = ws_focus.cell(row=r, column=9)
        if cell.value:
            cell.hyperlink = cell.value
            cell.font = Font(color="0563C1", underline="single")
    for col in (5, 6):
        for r in range(2, end_focus + 1):
            ws_focus.cell(row=r, column=col).number_format = '"$"#,##0'
    fill_for_yearly(ws_focus, "E", 2, end_focus)
    fill_for_yearly(ws_focus, "F", 2, end_focus)

    # Target sheets: split by venue AND consistency, ranked by user's upper-body preference
    target_headers = ["Priority", "Day", "Time", "Class", "Type / benefit", "Pattern / notes"]
    consistent_oasis_rows = [
        ["P4 SELcius", "Mon", "6:15pm", "SELcius", "45m small-group functional strength/HIIT circuit", "4/4 weeks checked; cap 12; after work"],
        ["P4 SELcius", "Sat", "9:00am", "SELcius", "45m small-group functional strength/HIIT circuit", "4/4 weeks checked; cap 12; weekend anchor"],
        ["P5 SUPPORT", "Sat", "9:50am", "Core", "30m abs/back/glutes core", "4/4 weeks checked; cap 9"],
    ]
    seasonal_oasis_rows = [
        ["P4 SELcius", "Wed", "6:00pm", "SELcius", "45m small-group functional strength/HIIT circuit", "3/4 weeks checked (missed 6 Jan holiday week); re-check; cap 12"],
        ["P3 BOXING", "Fri", "6:00pm", "SELcius - Box", "45m coached boxing + HIIT circuit; upper/core/legs", "Normal-term only (present 22 Jan; absent holiday weeks 8/15 Jan); re-check; cap 12"],
    ]
    consistent_npac_rows = [
        ["P1 BODYPUMP", "Wed", "6:00pm", "BODYPUMP", "45-60m barbell full-body resistance; load upper-body tracks heavier", "4/4 weeks checked; after work; top upper-body priority"],
        ["P3 BOXING", "Mon", "6:30pm", "BODYCOMBAT", "60m boxing upper-body/core/cardio", "4/4 weeks checked; upper-body endurance/cardio, less progressive load"],
        ["P2 CEREMONY", "Mon", "5:30pm", "LES MILLS CEREMONY", "45m coached full-body strength+cardio circuit (barbells/sleds/rowers/KBs)", "4/4 weeks checked; cap 16; only if finish 4:30 (tight if 5:00)"],
        ["P2 CEREMONY", "Wed", "6:00pm", "LES MILLS CEREMONY", "45m coached full-body strength+cardio circuit", "4/4 weeks checked; cap 16; after work"],
        ["P2 CEREMONY", "Thu", "6:00pm", "LES MILLS CEREMONY", "45m coached full-body strength+cardio circuit", "4/4 weeks checked; cap 16; after work"],
        ["P2 CEREMONY", "Sat", "9:30am", "LES MILLS CEREMONY", "45m coached full-body strength+cardio circuit", "4/4 weeks checked; cap 16; consistent weekend anchor"],
        ["P5 SUPPORT", "Sat", "8:25am", "Les Mills SHAPES", "NPAC strength-challenge eligible class; low-impact sculpt", "4/4 weeks checked; leg/glute/core biased; light upper-body load"],
    ]
    seasonal_npac_rows = [
        ["P1 BODYPUMP", "Mon", "5:35pm", "BODYPUMP HEAVY", "45-60m heavier barbell full-body strength", "POP-UP special; normal-term only; confirm it is running; only if finish 4:30"],
        ["P1 BODYPUMP", "Thu", "6:20pm", "BODYPUMP HEAVY", "45-60m heavier barbell full-body strength", "POP-UP special; normal-term only; confirm it is running"],
        ["P1 BODYPUMP", "Sat", "9:15am", "BODYPUMP", "45-60m barbell full-body resistance (best pure upper-body strength)", "Normal-term only (present 23 Jan; absent 2/9/16 Jan holiday weeks); confirm each term; weekend top priority"],
        ["P3 BOXING", "Fri", "5:00pm", "BODYCOMBAT", "45m boxing upper-body/core/cardio", "Normal-term only (present 22 Jan; absent 8 & 15 Jan); only if finish 4:30 & ride direct"],
        ["P2 CEREMONY", "Tue", "6:00pm", "LES MILLS CEREMONY", "45m coached full-body strength+cardio circuit", "Normal-term only (present 19 & 26 Jan; absent 5 & 12 Jan holiday weeks); cap 16"],
    ]
    target_widths = [16, 8, 10, 26, 62, 64]
    rank_fill = {
        "P1": ("C6EFCE", "006100"),
        "P2": ("DDEBF7", "1F4E79"),
        "P3": ("FFF2CC", "7F6000"),
        "P4": ("E2EFDA", "375623"),
        "P5": ("F2F2F2", "595959"),
    }
    for sheet_name, table_name, rows_t in (
        ("Consistent Oasis", "ConsistentOasis", consistent_oasis_rows),
        ("Consistent NPAC", "ConsistentNPAC", consistent_npac_rows),
        ("Seasonal Oasis", "SeasonalOasis", seasonal_oasis_rows),
        ("Seasonal NPAC", "SeasonalNPAC", seasonal_npac_rows),
    ):
        ws_target = wb.create_sheet(sheet_name)
        rows_t = sorted(rows_t, key=lambda r: (r[0][:2], ["Mon","Tue","Wed","Thu","Fri","Sat","Sun"].index(r[1]) if r[1] in ["Mon","Tue","Wed","Thu","Fri","Sat","Sun"] else 9, r[2]))
        end_target = write_table(ws_target, target_headers, rows_t, table_name)
        for i, w in enumerate(target_widths, 1):
            ws_target.column_dimensions[get_column_letter(i)].width = w
        ws_target.row_dimensions[1].height = 30
        for r in range(2, end_target + 1):
            cell = ws_target.cell(row=r, column=1)
            key = str(cell.value)[:2]
            fill, color = rank_fill.get(key, ("FFFFFF", "000000"))
            cell.fill = PatternFill("solid", fgColor=fill)
            cell.font = Font(bold=key in ("P1","P2","P3"), color=color)

    ws3 = wb.create_sheet("Notes")
    ws3.column_dimensions["A"].width = 32
    ws3.column_dimensions["B"].width = 120
    ws3["A1"] = "Fitness activities - how to read this workbook"
    ws3["A1"].font = Font(bold=True, size=14)
    notes = [
        ("Sheets", "Candidates = full filterable list (77 rows, trimmed columns). Shortlist = 9 under-cap/time-fit candidates with full detail, sorted by toning tier. Focus = simplified quick decision sheet (7 options, Oasis and NPAC separate). Target sheets split by venue AND consistency: Consistent Oasis, Consistent NPAC, Seasonal Oasis, Seasonal NPAC (work-hours filtered); Priority column = P1 BODYPUMP > P2 LES MILLS CEREMONY > P3 BOXING (BODYCOMBAT/SELcius-Box) > P4 SELcius > P5 SUPPORT (SHAPES/Core). Notes = definitions/verification."),
        ("Toning tiers", "Top > High > Medium > Low. Top = strongest progressive full-body resistance / high-skill strength-control (e.g. BodyPump/HYROX, calisthenics/gymnastics, BJJ/wrestling, aerial/pole). High = strong resistance/control but more endurance or mixed; Medium = full-body movement/conditioning not consistent progressive resistance; Low = primarily social/artistic/cardio. All movement contributes some toning."),
        ("Bike assumption", "Travel simplified: assume bike within 45 min one-way for all options for planning; bike column in Candidates shows calibrated minutes at your 15 km/h typical (16-18 km/h smooth roads). 30 min one-way ~7.5-9 km."),
        ("Cost convention", "Low/High yearly = cheapest vs dearest ongoing option x 52 weekly sessions/year. Intro offers/joining fees in Cost basis. Budget fit <= $1.5k/yr; hard cap not paying over A$1.5k/yr."),
        ("Expensive flag", "High yearly > $1.5k flagged; Budget fit column shows Yes/No/Unknown."),
        ("Upper-body columns", "Ratings High/Medium/Low/None for Chest, Back/lats, Shoulders, Arms, Core/trunk, Grip/forearms. Focus sheet lists the areas rated High/Medium in one concise column."),
        ("Simplification", "Only Focus was simplified to an 8-column quick-decision view. Shortlist remains as a full-detail sheet. Suburb, Group class?, verbose Toning coverage and Upper-body coverage summary removed from Candidates; body-part columns retained."),
        ("Focus logic", "Budget <= $1.5k, near/easy travel, preferred time, upper-body toning focus (cycling already covers legs). 7 options, Oasis and NPAC separate: Genesis Dandenong (Top), Dandenong Oasis (Top), Noble Park Aquatic Centre/NPAC (Top), Shuzoku (High), Capoeira Senzala (High), Boulder Lab Clayton South (High, upper-body pulling/grip/back/core; group via Meetup/partner not coached), Energy Badminton (Medium). Same $20.95/wk Gym & Aquatic membership covers both Oasis and NPAC."),
        ("Top tier examples", "Genesis Dandenong/Oasis group fitness (BodyPump/Boxing/HYROX), Pure MVMT calisthenics/gymnastics, South East BJJ, Raptor BJJ/Taekwondo, The Pole Room, Fine Line aerial, functional HYROX/CrossFit-style."),
        ("Pickleball added", "Pickleball 365/Noble Park (Mon adult Come & Try 6:30-8:30pm; ~6.4km), PickleBoom Springvale (16 Newcomen Rd; ~7.5km; social/beginner clinics), Pickleball Casey (Fleetwood Narre Warren Tue/Thu + Beaconhills Berwick Wed/Sun). Medium toning/shoulders-core-legs; high social."),
        ("Time fit detail", "Genesis Dandenong: toning-relevant classes under Standard membership follow normal-week pattern BodyPump Tue 6pm, BodyCombat Mon/Thu 6pm, LL Core Tue 5:30pm, Abs Wed 5:30pm, Mat Pilates Thu 5:15pm; no Standard weekend toning class. CZ Strength/HYROX/Reformer are Premium-only ($34.95+/wk ~ $1,817+/yr, over $1.5k cap). Live Clubware timetable currently holiday-reduced. Dandenong Oasis live portal (Jan 2027): SELcius 45m coached functional HIIT/strength circuit Mon 6:15pm, Wed 6:00am & 6:00pm, Sat 9:00am; SELcius-Box Mon 6:00am, Fri 6:00pm; Core 30m Sat 9:50am; Mat Pilates Tue 10:30am. Same $20.95/wk 12-mo membership ($1,089/yr) includes NPAC (live portal Jan 2027): live BodyPump Mon 9:25am & 5:35pm Heavy, Wed 9:25am & 6:00pm, Thu 6:00am & 6:20pm Heavy, Fri 9:25am, Sat 9:15am, Sun 8:45am; LES MILLS CEREMONY circuit Mon 5:30pm, Tue 6am & 6pm, Wed 6pm, Thu 6am & 6pm, Fri 6am, Sat 9:30am, Sun 9:45am; BODYCOMBAT Mon 6:30pm, Fri 5:00pm; Les Mills SHAPES Tue 6:00am, Wed 8:50am & 9:00am, Sat 8:25am. Shuzoku Fitness Tue/Thu 6-7pm, Teens & Adults karate Mon/Wed/Fri 7-8pm (no Saturday). Capoeira Tue/Thu 7:30-9pm. Energy Badminton Sat 8-11pm/Sun 8-10pm. Boulder Lab Clayton South open Sat/Sun 8am-8pm + weekday 9am-10pm; group via CLIMB Meetup/partner. Pickleball Noble Park Mon 6:30pm; Pickleball Casey Tue/Thu 5:30/7pm & Sun morning."),
        ("Data checked", "Melbourne provider times/prices checked Dec 2026 from provider/council/league pages; confirm before booking. Holiday timetables reduced until mid-January."),
        ("Key verifications", "Infinity Gym from $12.99/wk (Flexi $15.99 + fees); Revo $504-660/yr; Dandenong Oasis/NPAC Gym & Aquatic $20.95/wk 12-mo = $1,089/yr includes group fitness at both, no-min $27/wk = $1,404/yr; NPAC live BodyPump + LES MILLS CEREMONY + Oasis SELcius verified via PerfectGym portal Jan 2027; 'Virtual' NPAC classes are screened not live; confirm joining fees/Reformer surcharge; Pure MVMT $40/class/$55-65wk (over cap); South East BJJ $30 casual = $1,560 (over cap); Shukokai Karate $1,680 (over); The Pole Room $2,184 (over)."),
        ("Swimming", "Oasis/NPAC pool + aqua classes included in membership; lap swimming is low-load cardio/upper-back endurance and evidence (Lahart & Metsios 2017) shows modest fat/lean-mass benefits but it does not replace progressive resistance for strength/muscle; use as optional bonus/active recovery, not the one weekly group activity; group option: Casey Seals Masters Mon/Wed 7-8:30pm $889-1,248/yr; NPAC Intro Swim Wed 6pm (learn-to-swim, cap 6)."),
        ("Oasis redevelopment", "New $122M Oasis Aquatics and Wellbeing is under construction at Mills Reserve, opening expected 2027 (Q3 2027 practical completion in council Oct 2026 report). Old Dandenong Oasis still operating with reduced group fitness (SELcius/Core/Aqua/Yoga etc; no BodyPump/Boxing on live Jan 2027 portal, though a 2022 Oasis PDF had Sat 9:30am BodyPump and website still describes it). Strength classes currently concentrated at reciprocal NPAC (BodyPump/Heavy, LES MILLS CEREMONY, SHAPES). New centre will include Level 1 dry health/fitness facilities but its group fitness program is not yet published - confirm with South East Leisure whether BodyPump/classes expand after opening."),
        ("Target pick", "Consistent Oasis/NPAC/Seasonal Oasis/Seasonal NPAC sheets split target classes by venue and consistency, filtered for assumed work Mon-Fri 8:00-4:30 or 8:30-5:00. Consistency checked across 4 weeks (4, 11, 18, 25 Jan 2027): Consistent = present every week checked; Seasonal = normal-term only / missed holiday weeks / pop-up. Priority column = user-ranked upper-body preference: P1 BODYPUMP (incl. HEAVY) > P2 LES MILLS CEREMONY > P3 BOXING (BODYCOMBAT / SELcius-Box) > P4 SELcius > P5 SUPPORT (SHAPES / Core). Sheets sorted by rank then day/time. Note: boxing is upper-body endurance/cardio (less progressive load) than BodyPump/Ceremony — ranked by preference/upper-body emphasis, not pure loading. Weekday daytime (9:25/10:30am) and 6am classes excluded as work clashes; Sunday excluded (church). Suggested anchor: Sat 9:15am NPAC BODYPUMP when normal term runs (P1); otherwise Sat 9:30am NPAC LES MILLS CEREMONY (P2 consistent) or Oasis SELcius 9:00am (P4 consistent). Boxing options: NPAC BODYCOMBAT Mon 6:30pm (consistent) / Fri 5:00pm (seasonal) and Oasis SELcius-Box Fri 6:00pm (seasonal). Support only: Core 9:50am Oasis, SHAPES 8:25am NPAC. Weekday second session: Wed 6:00pm NPAC BODYPUMP (P1) or Ceremony (P2)."),
    ]
    for i, (k, v) in enumerate(notes, 3):
        ws3.cell(row=i, column=1, value=k).font = Font(bold=True)
        ws3.cell(row=i, column=2, value=v).alignment = Alignment(wrap_text=True, vertical="top")
    wb.save(OUT)
    print(f"Wrote {OUT} ({len(rows)} candidates, {len(focus_rows)} focus rows)")


if __name__ == "__main__":
    main()
