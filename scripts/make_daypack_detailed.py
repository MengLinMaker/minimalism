"""Build the detailed daypack comparison PDF.

Run: python3 scripts/make_daypack_detailed.py
Output: inventory/carry-daypack-comparison-detailed.pdf
"""

from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import mm
from reportlab.platypus import (
    PageBreak,
    Paragraph,
    SimpleDocTemplate,
    Spacer,
    Table,
    TableStyle,
)

OUT = "inventory/carry-daypack-comparison-detailed.pdf"
INK = colors.HexColor("#111827")
MUTED = colors.HexColor("#6b7280")
RULE = colors.HexColor("#d1d5db")
HEAD = colors.HexColor("#1f2937")
ALT = colors.HexColor("#f3f4f6")
BASE = colors.HexColor("#fef3c7")
GREEN = colors.HexColor("#047857")
RED = colors.HexColor("#b91c1c")

LINKS = {
    "Macaroon Large Cordura (benchmark)": "https://doughnutofficial.com/products/macaroon-large-cordura-backpack",
    "Ortlieb Commuter Daypack City": "https://us.ortlieb.com/products/commuter-daypack",
    "Ortlieb Commuter 21": "https://us.ortlieb.com/products/commuter-daypack",
    "Osprey Transporter WP 30": "https://www.rei.com/product/C14028/osprey-transporter-waterproof-30-l-pack",
    "Fjällräven Ulvö Rolltop 30": "https://www.fjallraven.com/us/en-us/bags-gear/backpacks-bags/daypacks/ulvo-rolltop-30",
    "Ulvö Rolltop 23": "https://www.fjallraven.com/us/en-us/bags-gear/backpacks-bags/daypacks/ulvo-rolltop-23",
    "Red Equipment Adventure 30": "https://red.equipment/products/waterproof-backpack",
    "Sea to Summit Big River 30": "https://seatosummit.com/products/big-river-dry-backpack",
    "Simms Dry Creek Rolltop 30": "https://www.simmsfishing.com/products/dry-creek-rolltop-backpack",
    "Simms Dry Creek Z 25": "https://www.simmsfishing.com/products/dry-creek-z-backpack",
    "Patagonia Guidewater 29": "https://www.patagonia.com/product/guidewater-backpack-29-liters/49155.html",
    "YETI Panga 28": "https://www.rei.com/product/145115/yeti-panga-pack-28",
    "Ortlieb Atrack 25": "https://us.ortlieb.com/products/atrack",
}


def linked(name):
    url = LINKS.get(name)
    if not url:
        return name
    return '<a href="%s" color="#1d4ed8">%s</a>' % (url, name)

title = ParagraphStyle("title", fontName="Helvetica-Bold", fontSize=15, leading=18, textColor=INK)
sub = ParagraphStyle("sub", fontName="Helvetica", fontSize=8, leading=10.5, textColor=MUTED)
h = ParagraphStyle("h", fontName="Helvetica-Bold", fontSize=6.9, leading=8.2, textColor=colors.white)
cell = ParagraphStyle("cell", fontName="Helvetica", fontSize=6.7, leading=7.9, textColor=INK)
cell_b = ParagraphStyle("cellb", fontName="Helvetica-Bold", fontSize=6.7, leading=7.9, textColor=INK)
note = ParagraphStyle("note", fontName="Helvetica", fontSize=7.2, leading=9.2, textColor=INK)
note_b = ParagraphStyle("noteb", fontName="Helvetica-Bold", fontSize=7.6, leading=9.6, textColor=INK)
plus = ParagraphStyle("plus", fontName="Helvetica", fontSize=6.7, leading=7.9, textColor=GREEN)
minus = ParagraphStyle("minus", fontName="Helvetica", fontSize=6.7, leading=7.9, textColor=RED)
same = ParagraphStyle("same", fontName="Helvetica", fontSize=6.7, leading=7.9, textColor=MUTED)


def table(headers, rows, widths, highlight_first=False):
    data = [[Paragraph(str(x), h) for x in headers]]
    for r in rows:
        data.append(
            [Paragraph(linked(str(r[0])), cell_b)]
            + [Paragraph(str(x), cell) for x in r[1:]]
        )
    t = Table(data, colWidths=[w * mm for w in widths], repeatRows=1)
    style = [
        ("BACKGROUND", (0, 0), (-1, 0), HEAD),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("GRID", (0, 0), (-1, -1), 0.4, RULE),
        ("LEFTPADDING", (0, 0), (-1, -1), 2.2),
        ("RIGHTPADDING", (0, 0), (-1, -1), 2.2),
        ("TOPPADDING", (0, 0), (-1, -1), 2.0),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 2.0),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, ALT]),
    ]
    if highlight_first:
        style.append(("BACKGROUND", (0, 1), (-1, 1), BASE))
    t.setStyle(TableStyle(style))
    return t


def build():
    doc = SimpleDocTemplate(
        OUT,
        pagesize=landscape(A4),
        leftMargin=10 * mm,
        rightMargin=10 * mm,
        topMargin=9 * mm,
        bottomMargin=10 * mm,
        title="Waterproof ~30 L daypack comparison",
        author="minimalism inventory",
    )

    story = []
    story.append(Paragraph("Waterproof ~30 L daypack comparison", title))
    story.append(
        Paragraph(
            "Benchmark: Doughnut Macaroon Large Cordura, already owned. Hard "
            "requirements: rolltop over welded or taped coated fabric, 15 in "
            "laptop, two side pockets for a bottle plus an umbrella or stuffed "
            "Torrentshell. Bottle count is a hard filter. Scope: only "
            "main-compartment contents must stay dry; external pockets may be "
            "non-waterproof. Pack names link to product pages.",
            sub,
        )
    )
    story.append(Spacer(1, 3.5 * mm))

    headers = ["Pack", "Vol", "Weight", "Rain new", "Rain 5y", "Rain 10y", "Laptop", "Bottles",
               "Org", "WPO", "Rating", "Price (AUD)", "Differs from benchmark"]
    rows = [
        ["Macaroon Large Cordura (benchmark)", "20 L", "972 g", "0.5", "0.3", "0.1", '15"', "2", "5.0", "1.0", "-", "~A$165", "Benchmark"],
        ["Ortlieb Commuter Daypack City", "27 L", "800 g", "8", "4", "3", '15.4"', "0", "5.0", "4.0", "4.97/5 (36)", "~A$280", "+7 L; -172 g; IP64; 0 bottles; +A$115"],
        ["Osprey Transporter WP 30", "30 L", "855 g", "8", "5", "4", '13"', "0", "3.5", "2.5", "4.5/5 expert", "~A$300", "+10 L; -117 g; 0 bottles; -2 in laptop; +A$135"],
        ["Fjällräven Ulvö Rolltop 30", "30 L", "1,040 g", "4", "2", "1", '15"', "2", "4.5", "3.0", "4.0/5 expert", "~A$365", "+10 L; +68 g; 2 bottles; -0.5 org; +A$200"],
        ["Red Equipment Adventure 30", "30 L", "1,570 g", "10", "6", "4", '15"', "2", "4.5", "3.5", "4.8/5 (206)", "~A$199", "+10 L; +598 g; 2 dedicated bottles; +A$34"],
        ["Sea to Summit Big River 30", "30 L", "670 g", "4", "2", "1", "None", "0", "1.0", "0.5", "4.8/5 (84)", "~A$170", "+10 L; -302 g; 0 bottles; -4 org; +A$5"],
        ["Simms Dry Creek Rolltop 30", "30 L", "880 g", "8", "5", "4", "None", "2", "3.0", "2.0", "4.88/5 (17)", "~A$355", "+10 L; -92 g; 2 bottles; -2 org; +A$190"],
        ["Patagonia Guidewater 29", "29 L", "960 g", "12", "8", "6", '15" snug', "0", "2.5", "1.5", "8.1/10; 3.5/5", "~A$460", "+9 L; -12 g; 0 bottles; -2.5 org; +A$295"],
        ["YETI Panga 28", "28 L", "1,800 g", "12", "8", "6", '15"', "0", "3.0", "2.5", "4.8/5 long-term", "~A$500", "+8 L; +828 g; 0 bottles; -2 org; +A$335"],
        ["Ortlieb Atrack 25", "25 L", "1,430 g", "12", "6", "4", "None", "2", "5.0", "4.5", "80/100 (OGL)", "~A$300", "+5 L; +458 g; 2 bottles; org equal; +A$135"],
    ]
    story.append(table(headers, rows, [46, 10, 12, 12, 12, 12, 12, 11, 9, 9, 21, 11, 55], True))
    story.append(Spacer(1, 2 * mm))
    story.append(
        Paragraph(
            "Bottle count is measured as external side pockets that hold a 750 ml "
            "bottle without consuming main-compartment space. The benchmark has "
            "two. Two of the leading candidates have none, which disqualifies them "
            "under the stated requirement, not on quality.",
            sub,
        )
    )
    story.append(Spacer(1, 2 * mm))
    story.append(
        Paragraph(
            "Rain hours = conservative lower bound of modelled time to first "
            "ingress at 10 mm/h, three rolls, main compartment. Columns are new, "
            "five years and ten years of care (clean, dry storage, annual DWR, zip "
            "lubrication). By year ten taped seams lose about 75%, welded TPU about "
            "50%, and a maintained waterproof zip about 40%. Neglect halves each "
            "aged figure.",
            sub,
        )
    )
    story.append(Spacer(1, 2 * mm))
    story.append(
        Paragraph(
            "Two packs pass every hard requirement. The Ulvö is the light option "
            "(1,040 g, taped, 4.0/5 expert). The Red Equipment is the strongly "
            "rated option (welded, 4.8/5 from 206 reviews, two dedicated bottle "
            "pockets) but weighs 1,570 g. The Atrack 25 also passes on bottles and "
            "waterproofing but has no laptop sleeve.",
            note,
        )
    )
    story.append(Spacer(1, 3 * mm))

    story.append(Paragraph("Below the floor: under 25 L, only if weight wins", note_b))
    story.append(Spacer(1, 1.2 * mm))
    edc_rows = [
        ["Ulvö Rolltop 23", "23 L; 650 g; Bergshell taped; 15 in sleeve; bike light loop; ~A$300", "No bottle pockets"],
        ["Ortlieb Commuter 21", "21 L; 707 g; IP64; 15.4 in sleeve + organiser; ~A$280", "No bottle pockets"],
        ["Simms Dry Creek Z 25", "25 L; 1.0 kg; submersible; 2 bottles; laptop sleeve; A$510", "Fishing look; zip care"],
        ["Ortlieb Atrack 25", "25 L; 1.43 kg; IP67; 2 bottles; WPO 4.5", "Heavy for EDC; no sleeve"],
    ]
    story.append(table(["Pack", "Case for it", "Catch"],
                       edc_rows, [42, 150, 60]))
    story.append(Spacer(1, 1.2 * mm))
    story.append(
        Paragraph(
            "These trade the 25 L minimum for weight. The 23 L Ulvö is 650 g and "
            "still takes a 15 in laptop; the 21 L Commuter is 707 g with the best "
            "device organisation. Both give up the two bottle pockets.",
            sub,
        )
    )

    story.append(PageBreak())

    story.append(Paragraph("Diff vs benchmark (signed)", note_b))
    story.append(
        Paragraph(
            "Green = improvement, red = regression, grey = unchanged. Price is "
            "inverted. No laptop sleeve is shown as -15 in. Net counts axes, "
            "unweighted. Δ Life is structural years to first leak; the main table's "
            "rain columns are the waterproof years.",
            sub,
        )
    )
    story.append(Spacer(1, 2 * mm))

    diff_rows = [
        ["Macaroon Large Cordura (benchmark)", "-", "-", "-", "-", "-", "-", "-", "=", "=", "-"],
        ["Ortlieb Commuter Daypack City", "+7 L", "-172 g", "0.0", '+0.4"', "-2", "+3 y", "+A$115", "+", "+", "+6 / -2"],
        ["Osprey Transporter WP 30", "+10 L", "-117 g", "-1.5", '-2.0"', "-2", "+2 y", "+A$135", "+", "+", "+5 / -4"],
        ["Fjällräven Ulvö Rolltop 30", "+10 L", "+68 g", "-0.5", "0.0\"", "0", "0 y", "+A$200", "+", "=", "+2 / -3"],
        ["Red Equipment Adventure 30", "+10 L", "+598 g", "-0.5", "0.0\"", "0", "+2 y", "+A$34", "+", "+", "+4 / -3"],
        ["Sea to Summit Big River 30", "+10 L", "-302 g", "-4.0", '-15"', "-2", "-1 y", "+A$5", "+", "-", "+3 / -6"],
        ["Simms Dry Creek Rolltop 30", "+10 L", "-92 g", "-2.0", '-15"', "0", "+1 y", "+A$190", "+", "+", "+5 / -3"],
        ["Patagonia Guidewater 29", "+9 L", "-12 g", "-2.5", "0.0\"", "-2", "+3 y", "+A$295", "+", "+", "+5 / -3"],
        ["YETI Panga 28", "+8 L", "+828 g", "-2.0", "0.0\"", "-2", "+5 y", "+A$335", "+", "+", "+4 / -4"],
        ["Ortlieb Atrack 25", "+5 L", "+458 g", "0.0", '-15"', "0", "+5 y", "+A$135", "+", "+", "+4 / -3"],
    ]

    def style_for(col, text):
        if text in ("-", "=", "0", "0 y", "0.0", "0.0\""):
            return same
        if col == 2:
            return plus if text.startswith("-") else minus
        if col == 7:
            return plus if text.startswith("-") else minus
        if text.startswith("+"):
            return plus
        if text.startswith("-"):
            return minus
        return same

    ddata = [[Paragraph(x, h) for x in ["Pack", "Δ Vol", "Δ Weight", "Δ Org", "Δ Laptop",
                                        "Δ Bottles", "Δ Life (struct.)", "Δ Price", "WP", "Dur", "Net"]]]
    for row in diff_rows:
        out = [Paragraph(row[0], cell_b)]
        for c, val in enumerate(row[1:], start=1):
            out.append(Paragraph(str(val), style_for(c, str(val))))
        ddata.append(out)

    dt = Table(
        ddata,
        colWidths=[56 * mm, 17 * mm, 19 * mm, 14 * mm, 18 * mm, 17 * mm,
                   15 * mm, 17 * mm, 11 * mm, 11 * mm, 21 * mm],
        repeatRows=1,
    )
    dt.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), HEAD),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("GRID", (0, 0), (-1, -1), 0.4, RULE),
        ("LEFTPADDING", (0, 0), (-1, -1), 2.2),
        ("RIGHTPADDING", (0, 0), (-1, -1), 2.2),
        ("TOPPADDING", (0, 0), (-1, -1), 2.2),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 2.2),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, ALT]),
        ("BACKGROUND", (0, 1), (-1, 1), BASE),
    ]))
    story.append(dt)
    story.append(Spacer(1, 3 * mm))

    story.append(Paragraph("Organisation vs waterproof organisation", note_b))
    story.append(Spacer(1, 1.2 * mm))
    org_rows = [
        ["Macaroon Large Cordura (benchmark)", "3.0", "1.0", "1.0", "0.0", "5.0", "1.0", "4.0"],
        ["Ortlieb Commuter Daypack City", "2.0", "1.0", "1.0", "1.0", "5.0", "4.0", "1.0"],
        ["Osprey Transporter WP 30", "1.0", "1.0", "1.0", "0.5", "3.5", "2.5", "1.0"],
        ["Fjällräven Ulvö Rolltop 30", "2.0", "1.0", "1.0", "0.5", "4.5", "3.0", "1.5"],
        ["Red Equipment Adventure 30", "2.0", "1.0", "1.0", "0.5", "4.5", "3.5", "1.0"],
        ["Sea to Summit Big River 30", "0.0", "0.0", "0.0", "1.0", "1.0", "0.5", "0.5"],
        ["Simms Dry Creek Rolltop 30", "1.0", "0.0", "1.0", "1.0", "3.0", "2.0", "1.0"],
        ["Patagonia Guidewater 29", "1.0", "0.5", "0.0", "1.0", "2.5", "1.5", "1.0"],
        ["YETI Panga 28", "1.0", "1.0", "0.0", "1.0", "3.0", "2.5", "0.5"],
        ["Ortlieb Atrack 25", "3.0", "0.0", "1.0", "1.0", "5.0", "4.5", "0.5"],
    ]
    story.append(table(
        ["Pack", "Comp (0-3)", "Laptop (0-1)", "Quick (0-1)", "Modular (0-1)",
         "Org", "WPO", "Gap"],
        org_rows, [58, 24, 24, 24, 24, 16, 16, 14], True,
    ))
    story.append(Spacer(1, 1.2 * mm))
    story.append(
        Paragraph(
            "WPO counts only storage usable for dry items in sustained rain: inside "
            "the waterproof main compartment, or in external pockets rated IPX5+. "
            "It excludes water-resistant zips and bottle pockets (wet storage). "
            "Gap = Org - WPO. The Macaroon's 12 compartments are fair-weather "
            "organisation: its WPO collapses to 1.0.",
            sub,
        )
    )
    story.append(Spacer(1, 3 * mm))

    story.append(Paragraph("Durability check: two different properties", note_b))
    story.append(
        Paragraph(
            "Abrasion resistance is the face fabric (denier). Waterproof integrity "
            "is the laminate and the seams. A scuff that cuts a coating leaks even "
            "if the fabric survives; a scuff on uncoated Cordura is cosmetic. PU "
            "laminates hydrolyse and peel, especially stored damp or hot, and DWR "
            "needs re-treatment every 2-5 years. Estimates are years to first leak.",
            sub,
        )
    )
    story.append(Spacer(1, 1.5 * mm))
    dur_rows = [
        ["Macaroon Large Cordura (benchmark)", "1000D Cordura", "5", "0", "5 y", "High abrasion, low water", "DWR wets out; stitch/leather wear"],
        ["Ortlieb Commuter Daypack City", "PU-coated nylon", "3.5", "5", "8 y", "Medium-high", "PU delamination; welded seam"],
        ["Osprey Transporter WP 30", "400D TPU", "3.5", "4.5", "7 y", "Low (new)", "Laminate; front zip"],
        ["Fjällräven Ulvö Rolltop 30", "400D Bergshell", "4", "4", "5 y", "Medium", "Taped seam lift; buckle/strap"],
        ["Red Equipment Adventure 30", "420D TPU", "3.5", "5", "7 y", "Medium-high", "Welded seam or TPU delamination"],
        ["Sea to Summit Big River 30", "420D ripstop", "3.5", "3.5", "4 y", "Medium", "Seam tape lift"],
        ["Simms Dry Creek Rolltop 30", "300D PU/TPU", "3", "4.5", "6 y", "Medium", "Seam delamination (duffel reports)"],
        ["Patagonia Guidewater 29", "14.4 oz nylon", "4.5", "5", "8 y", "Medium", "Waterproof zip wear"],
        ["YETI Panga 28", "1000D TPU", "5", "5", "10 y", "Medium-high", "Inner liner peel; zip gasket"],
        ["Ortlieb Atrack 25", "PU nylon, welded", "4", "5", "10 y", "Medium-high", "PU delamination; rear zip"],
    ]
    story.append(table(
        ["Pack", "Face fabric", "Abrasion /5", "Waterproof /5", "Est. life",
         "Confidence", "First failure mode"],
        dur_rows, [50, 30, 16, 18, 14, 24, 56], True,
    ))
    story.append(Spacer(1, 1.5 * mm))

    story.append(PageBreak())

    story.append(Paragraph("Devil's advocate", note_b))
    story.append(Spacer(1, 1.5 * mm))
    challenges = [
        "The bottle rule is a proxy. A $20 strap-on cage restores the Ortlieb "
        "Commuter, which still has the best commuter evidence. Built-in pockets "
        "are convenience, not physics.",
        "The axes are unweighted. Weight, durability and organisation trade "
        "differently; a weighted model can pick any of three bags.",
        "The candidate pool was too narrow. The first pass missed the Red "
        "Equipment and Simms Dry Creek Z, and adding them changed the answer.",
        "Longevity is a judgement, not data. The confidence label matters more "
        "than the year count.",
        "Counter-evidence exists: YETI liner peel at 48 h, Simms duffel seam "
        "delamination with a refused claim, Ortlieb PS10 delamination at 6 years, "
        "and Tom Bihn's 2026 note that all PU coatings eventually peel.",
    ]
    for c in challenges:
        story.append(Paragraph("• " + c, note))
        story.append(Spacer(1, 1.0 * mm))
    story.append(Spacer(1, 3 * mm))

    story.append(Paragraph("Better fits found", note_b))
    story.append(Spacer(1, 1.2 * mm))
    fit_rows = [
        ["Red Equipment Adventure 30", "30 L; welded 420D TPU; 2 dedicated bottle pockets; 15 in sleeve; 4.8/5 (206); A$199", "1,570 g; top-only access"],
        ["Simms Dry Creek Z 25", "25 L; TRU Zip submersible; 2 bottle pockets; laptop sleeve; 1.0 kg; 4.6/5 (24); A$510", "25 L; zipper needs care"],
        ["Filson Dry 28", "28 L; 840D TPU, RF-welded, submersible; 992 g; A$330", "No bottle pockets"],
        ["Kilometer Spin 30", "30 L; heat-welded; 16 in laptop; 1.25 kg; 4.7/5; A$250-350", "External bottle pockets unconfirmed"],
    ]
    story.append(table(["Pack", "Case for it", "Catch"],
                       fit_rows, [42, 150, 60]))
    story.append(Spacer(1, 4 * mm))

    story.append(Paragraph("Scope and decision", note_b))
    story.append(
        Paragraph(
            "Only the main compartment must stay dry. External bottle pockets can "
            "be ordinary mesh; the bottle and umbrella are already wet. A one-hour "
            "downpour needs rain-proof: a 10k taped or welded main plus three rolls "
            "clears it. Brief submersion is acceptable, so submersible is allowed "
            "but not required.",
            sub,
        )
    )
    story.append(Spacer(1, 2 * mm))
    bullets = [
        "If brief submersion is acceptable: Simms Dry Creek Z 25 is the functional "
        "pick. TRU Zip submersible, 1.0 kg, two bottle pockets, laptop sleeve, "
        "4.6/5 (24), A$510. Catches: 25 L, zip maintenance, fishing look. A 35 L "
        "version is referenced in reviews.",
        "Best clean option for a one-hour downpour: Ulvö 30. Taped 10k, two "
        "bottles, 15 in laptop, 1,040 g, A$365. Compromises: 5-year estimate, "
        "shared bottle/zip pocket.",
        "If you will add bottle cages: Ortlieb Commuter 27. 0.80 kg, IP64, WPO "
        "4.0, 15.4 in sleeve, zero built-in bottles.",
        "Margin only: Red Equipment 30. Welded, two dedicated bottles, 4.8/5 "
        "(206), but 1,570 g and a technical look.",
        "Organisation king, no sleeve: Ortlieb Atrack 35. WPO 4.5, IP67, two "
        "bottles, 1.47 kg.",
    ]
    for b in bullets:
        story.append(Paragraph("• " + b, note))
        story.append(Spacer(1, 1.2 * mm))
    story.append(Spacer(1, 4 * mm))

    story.append(Paragraph("Check before buying", note_b))
    story.append(Spacer(1, 1.5 * mm))
    checks = [
        "Fit the actual bottle and a stuffed Torrentshell in the side pockets. On "
        "the Ulvö the zip pocket shares the bottle pocket and jams when full.",
        "Measure the laptop in its case against the sleeve. Vendor inches are "
        "optimistic; the Osprey's 13 in limit is a hard stop.",
        "Confirm three full rolls over a packed load, not an empty bag.",
        "Ask what the warranty covers: seams and laminates, or only defects. "
        "Simms refused a delaminated seam claim.",
        "Check the return window and whether a used return is accepted.",
        "Plan care: store dry, avoid heat, re-proof DWR every 2-5 years.",
    ]
    for c in checks:
        story.append(Paragraph("- " + c, note))
        story.append(Spacer(1, 1.0 * mm))
    story.append(Spacer(1, 4 * mm))

    story.append(Paragraph("Cut from the shortlist", note_b))
    story.append(Spacer(1, 1.2 * mm))
    cut_rows = [
        ["Chrome Urban Ex 30", "4.2/5 REI; 4.0/5 Chrome", "Waterproof, welded", "Ratings too low; coating flaked after ~8 years"],
        ["Mission Workshop Rambler", "Wired 9/10", "Water-resistant zips", "Fails the strict waterproof test"],
        ["SealLine Big Fork 30", "4.0/5 REI (n=3)", "Waterproof, welded", "Sweaty; rolltop presses into the neck"],
    ]
    story.append(table(["Pack", "Rating", "Waterproof status", "Reason cut"],
                       cut_rows, [55, 60, 48, 110]))
    story.append(Spacer(1, 6 * mm))

    story.append(Paragraph("Sources", note_b))
    story.append(Spacer(1, 1.2 * mm))
    story.append(
        Paragraph(
            "road.cc and Cycling Weekly (Ortlieb Commuter); Live For The Outdoors "
            "and Advnture (Osprey Transporter, Fjällräven Ulvö); OutdoorGearLab "
            "(Ortlieb Atrack 25); Pack Hacker and Halfway Anywhere (Patagonia "
            "Guidewater, YETI Panga); The Wading List (Simms Dry Creek, YETI); "
            "Reddit r/YetiCoolers (Panga liner peel); Simms and Trailspace "
            "(delamination reports); Tom Bihn (PU hydrolysis); Sea to Summit, REI, "
            "Chrome and Doughnut product pages. Retrieved November 2026.",
            sub,
        )
    )

    def footer(canvas, doc_):
        canvas.saveState()
        canvas.setFont("Helvetica", 6.5)
        canvas.setFillColor(MUTED)
        canvas.drawString(10 * mm, 5.5 * mm, "minimalism inventory - carry & identity")
        canvas.drawRightString(landscape(A4)[0] - 10 * mm, 5.5 * mm, "page %d" % doc_.page)
        canvas.restoreState()

    doc.build(story, onFirstPage=footer, onLaterPages=footer)


if __name__ == "__main__":
    build()
