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
GREEN = colors.HexColor("#047857")
RED = colors.HexColor("#b91c1c")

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
        data.append([Paragraph(str(r[0]), cell_b)] + [Paragraph(str(x), cell) for x in r[1:]])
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
            "Torrentshell. Bottle count is a hard filter, not a preference.",
            sub,
        )
    )
    story.append(Spacer(1, 3.5 * mm))

    headers = ["Pack", "Vol", "Weight", "Waterproof", "Laptop", "Bottles", "Org /6",
               "Rating", "Price", "Differs from benchmark"]
    rows = [
        ["Macaroon Large Cordura (benchmark)", "20 L", "972 g", "Water-repellent only", '15"', "2", "5.0", "-", "~$95", "Benchmark"],
        ["Ortlieb Commuter Daypack City", "27 L", "800 g", "IP64, welded, rolltop", '15.4"', "0", "5.0", "4.97/5 (36)", "~$180", "+7 L; -172 g; IP64; 0 bottles; +$85"],
        ["Osprey Transporter WP 30", "30 L", "855 g", "IPX6, TPU, rolltop", '13"', "0", "3.5", "4.5/5 expert", "~$200", "+10 L; -117 g; 0 bottles; -2 in laptop; +$105"],
        ["Fjällräven Ulvö Rolltop 30", "30 L", "1,040 g", "Bergshell, taped, rolltop", '15"', "2", "4.5", "4.0/5 expert", "~$170", "+10 L; +68 g; 2 bottles; -0.5 org; +$75"],
        ["Sea to Summit Big River 30", "30 L", "670 g", "10,000 mm, taped, rolltop", "None", "0", "1.0", "4.8/5 (84)", "~$140", "+10 L; -302 g; 0 bottles; -4 org; +$45"],
        ["Simms Dry Creek Rolltop 30", "30 L", "880 g", "300D PU/TPU, rolltop", "None", "2", "3.0", "4.88/5 (17)", "~$230", "+10 L; -92 g; 2 bottles; -2 org; +$135"],
        ["Patagonia Guidewater 29", "29 L", "960 g", "IPX7, waterproof zip", '15" snug', "0", "2.5", "8.1/10; 3.5/5", "~$299", "+9 L; -12 g; 0 bottles; -2.5 org; +$204"],
        ["YETI Panga 28", "28 L", "1,800 g", "Submersible, HydroLok zip", '15"', "0", "3.0", "4.8/5 long-term", "~$325", "+8 L; +828 g; 0 bottles; -2 org; +$230"],
        ["Ortlieb Atrack 25", "25 L", "1,430 g", "IP67, rear waterproof zip", "None", "2", "5.0", "80/100 (OGL)", "~$185", "+5 L; +458 g; 2 bottles; org equal; +$90"],
    ]
    story.append(table(headers, rows, [46, 11, 13, 38, 12, 12, 11, 22, 12, 56], True))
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
            "Only the Ulvö passes every hard requirement: 30 L, 15 in laptop, two "
            "bottle pockets, taped waterproof fabric. Its weakness is durability "
            "confidence, not features. The Atrack 25 matches the bottle and "
            "waterproof requirements but has no laptop sleeve and is 458 g heavier.",
            note,
        )
    )

    story.append(PageBreak())

    story.append(Paragraph("Diff vs benchmark (signed)", note_b))
    story.append(
        Paragraph(
            "Green = improvement, red = regression, grey = unchanged. Price is "
            "inverted. No laptop sleeve is shown as -15 in. Net counts axes, "
            "unweighted. Life is years to first leak, not to destruction.",
            sub,
        )
    )
    story.append(Spacer(1, 2 * mm))

    diff_rows = [
        ["Macaroon Large Cordura (benchmark)", "-", "-", "-", "-", "-", "-", "-", "=", "=", "-"],
        ["Ortlieb Commuter Daypack City", "+7 L", "-172 g", "0.0", '+0.4"', "-2", "+3 y", "+$85", "+", "+", "+6 / -2"],
        ["Osprey Transporter WP 30", "+10 L", "-117 g", "-1.5", '-2.0"', "-2", "+2 y", "+$105", "+", "+", "+5 / -4"],
        ["Fjällräven Ulvö Rolltop 30", "+10 L", "+68 g", "-0.5", "0.0\"", "0", "0 y", "+$75", "+", "=", "+2 / -3"],
        ["Sea to Summit Big River 30", "+10 L", "-302 g", "-4.0", '-15"', "-2", "-1 y", "+$45", "+", "-", "+3 / -6"],
        ["Simms Dry Creek Rolltop 30", "+10 L", "-92 g", "-2.0", '-15"', "0", "+1 y", "+$135", "+", "+", "+5 / -3"],
        ["Patagonia Guidewater 29", "+9 L", "-12 g", "-2.5", "0.0\"", "-2", "+3 y", "+$204", "+", "+", "+5 / -3"],
        ["YETI Panga 28", "+8 L", "+828 g", "-2.0", "0.0\"", "-2", "+5 y", "+$230", "+", "+", "+4 / -4"],
        ["Ortlieb Atrack 25", "+5 L", "+458 g", "0.0", '-15"', "0", "+5 y", "+$90", "+", "+", "+4 / -3"],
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
                                        "Δ Bottles", "Δ Life", "Δ Price", "WP", "Dur", "Net"]]]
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
    story.append(table(
        ["Pack", "Compartments (0-3)", "Laptop sleeve (0-1)", "Quick access (0-1)",
         "Modular (0-1)", "Score /6"],
        org_rows, [62, 38, 38, 38, 32, 26], True,
    ))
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
    story.append(
        Paragraph(
            "Counter-evidence found: YETI Panga inner lining peeling within 48 h in "
            "80 F heat (Reddit, 2025); Simms Dry Creek duffel seams delaminated "
            "after 10-12 days and the warranty claim was refused (Simms review, "
            "2024); Ortlieb PS10 dry bags delaminated at 6 years (Trailspace); "
            "Tom Bihn's 2026 note that all PU coatings eventually peel.",
            sub,
        )
    )

    story.append(PageBreak())

    story.append(Paragraph("Decision", note_b))
    story.append(Spacer(1, 2 * mm))
    bullets = [
        "Passes every hard requirement: Fjällräven Ulvö Rolltop 30. 30 L, 15 in "
        "laptop, two bottle pockets, taped waterproof, 4.5 org. But est. 5 y is "
        "not a durability upgrade over the Macaroon; the gain is waterproofing.",
        "Durability first, laptop in a sleeve: Ortlieb Atrack 35 (not 25). Two "
        "mesh pockets, IP67, welded, est. 10 y, but +0.5 kg and rear access.",
        "Two bottles, no laptop: Simms Dry Creek 30. Est. 6 y, best backpack "
        "reports, but the duffel seam failure is a warning.",
        "Disqualified by bottle count: Ortlieb Commuter, Osprey WP 30, Big River, "
        "Guidewater, YETI Panga. All have zero external bottle pockets.",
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
