"""Build the daypack comparison PDF.

Run: python3 scripts/make_daypack_pdf.py
Output: inventory/carry-daypack-comparison.pdf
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

OUT = "inventory/carry-daypack-comparison.pdf"
INK = colors.HexColor("#111827")
MUTED = colors.HexColor("#6b7280")
RULE = colors.HexColor("#d1d5db")
HEAD = colors.HexColor("#1f2937")
ALT = colors.HexColor("#f3f4f6")
BASE = colors.HexColor("#fef3c7")

title = ParagraphStyle(
    "title", fontName="Helvetica-Bold", fontSize=15, leading=18, textColor=INK
)
sub = ParagraphStyle(
    "sub", fontName="Helvetica", fontSize=8, leading=10.5, textColor=MUTED
)
h = ParagraphStyle(
    "h", fontName="Helvetica-Bold", fontSize=7, leading=8.4, textColor=colors.white
)
cell = ParagraphStyle("cell", fontName="Helvetica", fontSize=6.9, leading=8.2, textColor=INK)
cell_b = ParagraphStyle(
    "cellb", fontName="Helvetica-Bold", fontSize=6.9, leading=8.2, textColor=INK
)
note = ParagraphStyle("note", fontName="Helvetica", fontSize=7.4, leading=9.4, textColor=INK)
note_b = ParagraphStyle(
    "noteb", fontName="Helvetica-Bold", fontSize=7.6, leading=9.6, textColor=INK
)
plus = ParagraphStyle(
    "plus", fontName="Helvetica", fontSize=6.6, leading=7.8,
    textColor=colors.HexColor("#047857"),
)
minus = ParagraphStyle(
    "minus", fontName="Helvetica", fontSize=6.6, leading=7.8,
    textColor=colors.HexColor("#b91c1c"),
)
same = ParagraphStyle(
    "same", fontName="Helvetica", fontSize=6.6, leading=7.8, textColor=MUTED
)


def table(headers, rows, widths, highlight_first=False):
    data = [[Paragraph(x, h) for x in headers]]
    for r in rows:
        data.append(
            [Paragraph(str(r[0]), cell_b)] + [Paragraph(str(x), cell) for x in r[1:]]
        )
    t = Table(data, colWidths=[w * mm for w in widths], repeatRows=1)
    style = [
        ("BACKGROUND", (0, 0), (-1, 0), HEAD),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("GRID", (0, 0), (-1, -1), 0.4, RULE),
        ("LEFTPADDING", (0, 0), (-1, -1), 2.2),
        ("RIGHTPADDING", (0, 0), (-1, -1), 2.2),
        ("TOPPADDING", (0, 0), (-1, -1), 2.2),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 2.2),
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
            "Benchmark: the bag already owned, Doughnut Macaroon Large Cordura. "
            "Every candidate is measured as a change from it. Strict filter: "
            "rolltop over welded or taped coated fabric, no zipped main "
            "compartment. Ratings and prices as of November 2026.",
            sub,
        )
    )
    story.append(Spacer(1, 3.5 * mm))

    headers = [
        "Pack", "Vol", "Weight", "Waterproof", "Laptop", "Org /6",
        "Rating", "Price", "Differs from benchmark", "Durability / caveat",
    ]

    rows = [
        [
            "Macaroon Large Cordura (benchmark)",
            "20 L", "972 g", "Water-repellent only", '15"', "5.0",
            "-", "~$95", "Benchmark",
            "1000D Cordura; reported stitching and thin-feel issues; coating wears",
        ],
        [
            "Ortlieb Commuter Daypack City",
            "27 L", "800 g", "IP64, welded, rolltop", '15.4"', "5.0",
            "4.97/5 (36)", "~$180",
            "+7 L; -172 g; fully waterproof; +$85",
            "Welded PU nylon; 5-year warranty; 10-year owner lifespans",
        ],
        [
            "Osprey Transporter WP 30",
            "30 L", "855 g", "IPX6, TPU, rolltop", '13"', "3.5",
            "4.5/5 expert", "~$200",
            "+10 L; -117 g; IPX6; -1.5 org; -2\" laptop",
            "400D TPU one-piece body; lifetime warranty; little long-term data",
        ],
        [
            "Fjällräven Ulvö Rolltop 30",
            "30 L", "1,040 g", "Bergshell, taped, rolltop", '15"', "4.5",
            "4.0/5 expert", "~$170",
            "+10 L; +68 g; taped waterproof; -0.5 org",
            "Bergshell 400D; reported buckle snap and seam loosening",
        ],
        [
            "Sea to Summit Big River 30",
            "30 L", "670 g", "10,000 mm, taped, rolltop", "None", "1.0",
            "4.8/5 (84)", "~$140",
            "+10 L; -302 g; waterproof; -4.0 org; no sleeve",
            "420D ripstop; taped seams are the weak point",
        ],
        [
            "Simms Dry Creek Rolltop 30",
            "30 L", "880 g", "300D PU/TPU, rolltop", "None", "3.0",
            "4.88/5 (17)", "~$230",
            "+10 L; -92 g; waterproof; -2.0 org; no sleeve",
            "300D ripstop; best long-term reports; pads abrade shirts",
        ],
        [
            "Patagonia Guidewater 29",
            "29 L", "960 g", "IPX7, waterproof zip", '15" snug', "2.5",
            "8.1/10; 3.5/5", "~$299",
            "+9 L; -12 g; submersible; -2.5 org",
            "14.4 oz nylon; month on a raft with cosmetic wear only",
        ],
        [
            "YETI Panga 28",
            "28 L", "1,800 g", "Submersible, HydroLok zip", '15"', "3.0",
            "4.8/5 long-term", "~$325",
            "+8 L; +828 g; submersible; -2.0 org",
            "1000D TPU; near-indestructible; zip needs lubrication",
        ],
        [
            "Ortlieb Atrack 25",
            "25 L", "1,430 g", "IP67, rear waterproof zip", "None", "5.0",
            "80/100 (OGL)", "~$185",
            "+5 L; +458 g; IP67; org equal; no sleeve",
            "Welded PU nylon; repairable; 5-year warranty",
        ],
    ]

    story.append(table(headers, rows, [38, 10, 12, 33, 12, 11, 22, 12, 47, 48], True))
    story.append(Spacer(1, 2.2 * mm))
    story.append(
        Paragraph(
            "Organisation score /6: compartments 0-3 (0 single cavity, 1 one or two "
            "pockets, 2 several pockets, 3 flat-open or multiple independent "
            "compartments) + laptop sleeve 0-1 + quick access 0-1 + modular 0-1.",
            sub,
        )
    )
    story.append(Spacer(1, 1.5 * mm))
    story.append(
        Paragraph(
            "Read the Differs column as a shopping brief: a candidate is only an "
            "upgrade where every cell is positive or neutral. No pack does that "
            "except the Ortlieb Commuter, which gains capacity, weight, "
            "waterproofing, durability and laptop size for +$85.",
            note,
        )
    )

    story.append(PageBreak())

    story.append(Paragraph("Diff vs benchmark (signed)", note_b))
    story.append(
        Paragraph(
            "Green = improvement, red = regression, grey = unchanged. Price is "
            "inverted: a red +$ figure means more expensive. No laptop sleeve is "
            "shown as -15 in. Durability is a judgement from the evidence table, "
            "not a measurement. Net counts axes, unweighted.",
            sub,
        )
    )
    story.append(Spacer(1, 2 * mm))

    diff_rows = [
        ["Macaroon Large Cordura (benchmark)", "-", "-", "-", "-", "-", "-", "=", "=", "-"],
        ["Ortlieb Commuter Daypack City", "+7 L", "-172 g", "0.0", '+0.4"', "+$85", "+5 y", "+", "+", "+6 / -1"],
        ["Osprey Transporter WP 30", "+10 L", "-117 g", "-1.5", '-2.0"', "+$105", "+5 y", "+", "+", "+5 / -3"],
        ["Fjällräven Ulvö Rolltop 30", "+10 L", "+68 g", "-0.5", "0.0\"", "+$75", "+1 y", "+", "=", "+3 / -3"],
        ["Sea to Summit Big River 30", "+10 L", "-302 g", "-4.0", '-15"', "+$45", "0 y", "+", "=", "+3 / -3"],
        ["Simms Dry Creek Rolltop 30", "+10 L", "-92 g", "-2.0", '-15"', "+$135", "+3 y", "+", "+", "+5 / -3"],
        ["Patagonia Guidewater 29", "+9 L", "-12 g", "-2.5", "0.0\"", "+$204", "+5 y", "+", "+", "+5 / -2"],
        ["YETI Panga 28", "+8 L", "+828 g", "-2.0", "0.0\"", "+$230", "+10 y", "+", "+", "+4 / -3"],
        ["Ortlieb Atrack 25", "+5 L", "+458 g", "0.0", '-15"', "+$90", "+7 y", "+", "+", "+4 / -3"],
    ]

    # (column index, better-when) : volume, weight, org, laptop are better high
    # except weight; price is better low; categorical columns are +/=/-
    def diff_style(col, text):
        if text in ("-", "=", "0.0", "0.0\""):
            return same
        if col == 2:  # weight: negative is better
            return plus if text.startswith("-") else minus
        if col == 5:  # price: negative is better
            return plus if text.startswith("-") else minus
        if text.startswith("+"):
            return plus
        if text.startswith("-"):
            return minus
        return same

    ddata = [[Paragraph(x, h) for x in ["Pack", "Δ Vol", "Δ Weight", "Δ Org",
                                        "Δ Laptop", "Δ Price", "Δ Life",
                                        "Waterproof", "Durability", "Net"]]]
    for row in diff_rows:
        out = [Paragraph(row[0], cell_b)]
        for c, val in enumerate(row[1:], start=1):
            out.append(Paragraph(str(val), diff_style(c, str(val))))
        ddata.append(out)

    dt = Table(
        ddata,
        colWidths=[56 * mm, 18 * mm, 21 * mm, 15 * mm, 19 * mm, 19 * mm,
                   17 * mm, 22 * mm, 22 * mm, 22 * mm],
        repeatRows=1,
    )
    dt.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, 0), HEAD),
                ("VALIGN", (0, 0), (-1, -1), "TOP"),
                ("GRID", (0, 0), (-1, -1), 0.4, RULE),
                ("LEFTPADDING", (0, 0), (-1, -1), 2.4),
                ("RIGHTPADDING", (0, 0), (-1, -1), 2.4),
                ("TOPPADDING", (0, 0), (-1, -1), 2.4),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 2.4),
                ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, ALT]),
                ("BACKGROUND", (0, 1), (-1, 1), BASE),
            ]
        )
    )
    story.append(dt)
    story.append(Spacer(1, 3 * mm))

    story.append(Paragraph("Organisability breakdown", note_b))
    story.append(Spacer(1, 1.2 * mm))
    org_rows = [
        ["Macaroon Large Cordura (benchmark)", "3.0", "1.0", "1.0", "0.0", "5.0"],
        ["Ortlieb Commuter Daypack City", "2.0", "1.0", "1.0", "1.0", "5.0"],
        ["Osprey Transporter WP 30", "1.0", "1.0", "1.0", "0.5", "3.5"],
        ["Fjällräven Ulvö Rolltop 30", "2.0", "1.0", "1.0", "0.5", "4.5"],
        ["Sea to Summit Big River 30", "0.0", "0.0", "0.0", "1.0", "1.0"],
        ["Simms Dry Creek Rolltop 30", "1.0", "0.0", "1.0", "1.0", "3.0"],
        ["Patagonia Guidewater 29", "1.0", "0.5", "0.0", "1.0", "2.5"],
        ["YETI Panga 28", "1.0", "1.0", "0.0", "1.0", "3.0"],
        ["Ortlieb Atrack 25", "3.0", "0.0", "1.0", "1.0", "5.0"],
    ]
    story.append(
        table(
            ["Pack", "Compartments (0-3)", "Laptop sleeve (0-1)",
             "Quick access (0-1)", "Modular (0-1)", "Score /6"],
            org_rows,
            [62, 38, 38, 38, 32, 26],
            True,
        )
    )
    story.append(Spacer(1, 3 * mm))

    story.append(Paragraph("Durability evidence", note_b))
    story.append(Spacer(1, 1.2 * mm))
    dur_rows = [
        ["Macaroon Large Cordura (benchmark)", "1000D Cordura, leather trim", "Stitching, thin-feel, coating wear", "5 y", "No long-term data cited"],
        ["Ortlieb Commuter Daypack City", "Welded PU nylon", "Flimsy chest and hip straps", "10 y", "10 years"],
        ["Osprey Transporter WP 30", "400D TPU, one-piece body", "None reported; newer model", "10 y", "<2 years"],
        ["Fjällräven Ulvö Rolltop 30", "Bergshell 400D, taped seams", "Buckle snap, seam loosening", "6 y", "3 years"],
        ["Sea to Summit Big River 30", "420D ripstop, taped seams", "Seam tape failure", "5 y", "Multi-year trips"],
        ["Simms Dry Creek Rolltop 30", "300D PU/TPU ripstop", "Back pads abrade shirts", "8 y", "4 years"],
        ["Patagonia Guidewater 29", "14.4 oz nylon, TPU", "Stiff zip", "10 y", "1 month raft"],
        ["YETI Panga 28", "1000D TPU", "Zip gasket needs lubrication", "15 y", "3.5 years"],
        ["Ortlieb Atrack 25", "PU nylon, welded", "Rear zip access, not wear", "12 y", "Submersion tested"],
    ]
    story.append(
        table(
            ["Pack", "Material", "Known failure mode", "Est. life", "Longest reported use"],
            dur_rows,
            [54, 44, 58, 15, 40],
            True,
        )
    )
    story.append(Spacer(1, 1.5 * mm))
    story.append(
        Paragraph(
            "Est. life is a rounded judgement from construction (welded > taped > "
            "coated), warranty length and the longest reported owner use. It is an "
            "estimate, not a lab result. The benchmark is set at 5 years because "
            "Cordura is abrasion-resistant but the reports concern stitching, "
            "thin-feel fabric and coating wear.",
            sub,
        )
    )
    story.append(Spacer(1, 3 * mm))

    story.append(PageBreak())

    story.append(Paragraph("Decision", note_b))
    story.append(Spacer(1, 2 * mm))
    bullets = [
        "Full-axis upgrade: Ortlieb Commuter Daypack City. +7 L, -172 g, IP64, "
        "organisation unchanged at 5.0, 15.4 in laptop, est. 10 y, +$85.",
        "If 30 L is non-negotiable: Ulvö Rolltop 30 (+3 / -3) keeps the 15 in "
        "sleeve; Osprey WP 30 (+5 / -3) is lighter and IPX6 but drops to a 13 in "
        "laptop.",
        "If submersible: YETI Panga 28 (+4 / -3) buys ten extra years at +828 g; "
        "Guidewater 29 (+5 / -2) is the lighter submersible.",
        "If budget: Big River 30 (+3 / -3) at -302 g and +$45, but organisation "
        "falls from 5.0 to 1.0 and there is no laptop sleeve.",
    ]
    for b in bullets:
        story.append(Paragraph("• " + b, note))
        story.append(Spacer(1, 1.2 * mm))
    story.append(Spacer(1, 4 * mm))

    story.append(Paragraph("Check before buying", note_b))
    story.append(Spacer(1, 1.5 * mm))
    checks = [
        "Measure the laptop inside its case against the sleeve. Vendor inches are "
        "optimistic; the Osprey's 13 in limit is a hard stop.",
        "Confirm the rolltop makes three full rolls over a packed load, not just "
        "an empty bag.",
        "Check the warranty covers seams and zippers, not only manufacturing "
        "defects.",
        "Ask whether the quick-access pocket is waterproof. On the Ortlieb, "
        "Fjällräven and Simms it is not.",
        "Confirm the return window, and that a used return is accepted if the fit "
        "is wrong.",
        "For commuting, confirm a bike-light loop and a U-lock attachment point.",
    ]
    for c in checks:
        story.append(Paragraph("- " + c, note))
        story.append(Spacer(1, 1.0 * mm))
    story.append(Spacer(1, 5 * mm))

    story.append(Paragraph("Cut from the shortlist", note_b))
    story.append(Spacer(1, 1.2 * mm))
    cut_rows = [
        ["Chrome Urban Ex 30", "4.2/5 REI; 4.0/5 Chrome", "Waterproof, welded", "Ratings too low; coating flaked after ~8 years"],
        ["Mission Workshop Rambler", "Wired 9/10", "Water-resistant zips", "Fails the strict waterproof test"],
        ["SealLine Big Fork 30", "4.0/5 REI (n=3)", "Waterproof, welded", "Sweaty; rolltop presses into the neck"],
    ]
    story.append(
        table(
            ["Pack", "Rating", "Waterproof status", "Reason cut"],
            cut_rows,
            [55, 60, 48, 110],
        )
    )
    story.append(Spacer(1, 6 * mm))

    story.append(Paragraph("Sources", note_b))
    story.append(Spacer(1, 1.2 * mm))
    story.append(
        Paragraph(
            "road.cc and Cycling Weekly (Ortlieb Commuter); Live For The Outdoors "
            "and Advnture (Osprey Transporter, Fjällräven Ulvö); OutdoorGearLab "
            "(Ortlieb Atrack 25); Pack Hacker and Halfway Anywhere (Patagonia "
            "Guidewater, YETI Panga); The Wading List (Simms Dry Creek, YETI); "
            "Sea to Summit, REI, Chrome, Simms and Doughnut product pages. Ratings "
            "and prices retrieved November 2026.",
            sub,
        )
    )

    def footer(canvas, doc_):
        canvas.saveState()
        canvas.setFont("Helvetica", 6.5)
        canvas.setFillColor(MUTED)
        canvas.drawString(10 * mm, 5.5 * mm, "minimalism inventory - carry & identity")
        canvas.drawRightString(
            landscape(A4)[0] - 10 * mm, 5.5 * mm, "page %d" % doc_.page
        )
        canvas.restoreState()

    doc.build(story, onFirstPage=footer, onLaterPages=footer)


if __name__ == "__main__":
    build()
