"""Build the daypack comparison PDF.

Run: python3 scripts/make_daypack_pdf.py
Output: inventory/carry-daypack-comparison.pdf
"""

from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import mm
from reportlab.platypus import (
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
BASE = colors.HexColor("#eef2ff")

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
    "noteb", fontName="Helvetica-Bold", fontSize=7.4, leading=9.4, textColor=INK
)


def build():
    doc = SimpleDocTemplate(
        OUT,
        pagesize=landscape(A4),
        leftMargin=10 * mm,
        rightMargin=10 * mm,
        topMargin=10 * mm,
        bottomMargin=11 * mm,
        title="Waterproof ~30 L daypack comparison",
        author="minimalism inventory",
    )

    story = []
    story.append(Paragraph("Waterproof ~30 L daypack comparison", title))
    story.append(
        Paragraph(
            "Strict filter: rolltop over welded or taped coated fabric, no zipped "
            "main compartment. Differences are stated relative to the top pick. "
            "Ratings and prices as of November 2026; prices vary by region.",
            sub,
        )
    )
    story.append(Spacer(1, 5 * mm))

    header = [
        "Pack", "Vol", "Weight", "Waterproof", "Closure", "Laptop",
        "Rating", "Price", "Differs from top pick", "Caveat",
    ]

    rows = [
        [
            "Ortlieb Commuter Daypack City",
            "27 L", "800 g", "IP64, welded PU nylon", "Rolltop", '15.4"',
            "4.97/5 (36)\nroad.cc 9/10", "~$180",
            "Baseline",
            "Front zip pocket not waterproof; not submersible",
        ],
        [
            "Osprey Transporter WP 30",
            "30 L", "855 g", "IPX6, 400D TPU, one-piece body", "Rolltop", '13"',
            "4.5/5 expert\nweatherproofing 5/5", "~$200",
            "+3 L; jet-rated; smaller laptop sleeve",
            '13" laptop limit; no bottle pockets',
        ],
        [
            "Fjällräven Ulvö Rolltop 30",
            "30 L", "1,040 g", "Bergshell 400D, taped seams", "Rolltop, top or side", '15"',
            "4.0/5 expert\n4.5/5 retail (small n)", "~$170",
            '+3 L; 15" laptop; +240 g',
            "Thin waist belt; buckle and seam wear reported",
        ],
        [
            "Sea to Summit Big River 30",
            "30 L", "670 g", "10,000 mm, taped seams", "Rolltop", "None",
            "4.8/5 (84)\nREI 4.6/5 (26)", "~$140",
            "-130 g; -$40; no laptop sleeve",
            "Taped, not welded; minimal harness",
        ],
        [
            "Simms Dry Creek Rolltop 30",
            "30 L", "880 g", "300D PU/TPU, rolltop", "Rolltop", "None",
            "4.88/5 (17)", "~$230",
            "+$50; fishing layout; no laptop sleeve",
            "Back pads abrade soft shirts",
        ],
        [
            "Patagonia Guidewater 29",
            "29 L", "960 g", "IPX7, submersible", "Waterproof zip", '15" snug',
            "Pack Hacker 8.1/10\n3.5/5 elsewhere", "~$299",
            "Submersible; +$120",
            "Stiff zip; slow access; limited pockets",
        ],
        [
            "YETI Panga 28",
            "28 L", "1,800 g", "Submersible, 1000D TPU", "HydroLok zip", '15"',
            "4.8/5 long-term", "~$325",
            "+1 kg; +$145; true immersion",
            "Zip needs periodic lubrication",
        ],
        [
            "Ortlieb Atrack 25",
            "25 L", "1,430 g", "IP67, submersible", "Rear waterproof zip", '15"',
            "80/100 (OGL)\n72% (LFTO)", "~$185+",
            "-2 L; +630 g; opens from the back",
            "Slow access while riding",
        ],
    ]

    data = [[Paragraph(x, h) for x in header]]
    for i, r in enumerate(rows):
        data.append(
            [Paragraph(str(r[0]), cell_b)] + [Paragraph(str(x), cell) for x in r[1:]]
        )

    widths = [37, 11, 13, 31, 20, 12, 29, 13, 38, 43]
    widths = [w * mm for w in widths]

    t = Table(data, colWidths=widths, repeatRows=1)
    t.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, 0), HEAD),
                ("VALIGN", (0, 0), (-1, -1), "TOP"),
                ("GRID", (0, 0), (-1, -1), 0.4, RULE),
                ("LEFTPADDING", (0, 0), (-1, -1), 2.2),
                ("RIGHTPADDING", (0, 0), (-1, -1), 2.2),
                ("TOPPADDING", (0, 0), (-1, -1), 2.6),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 2.6),
                ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, ALT]),
                ("BACKGROUND", (0, 1), (-1, 1), BASE),
            ]
        )
    )
    story.append(t)
    story.append(Spacer(1, 4 * mm))

    story.append(
        Paragraph(
            "If the laptop is 15 in or smaller and the use is a commute, the "
            "Ortlieb Commuter remains the only pack designed for that job. The "
            "Ulvo adds 3 L and a 15 in sleeve for about the same money, at +240 g "
            "and with a weaker waist belt.",
            note,
        )
    )
    story.append(Spacer(1, 4 * mm))

    story.append(Paragraph("Cut from the shortlist", note_b))
    story.append(Spacer(1, 1.5 * mm))

    cut_header = ["Pack", "Rating", "Waterproof status", "Reason cut"]
    cut_rows = [
        [
            "Chrome Urban Ex 30",
            "4.2/5 REI; 4.0/5 Chrome (6 x 1-star)",
            "Waterproof, welded",
            "Ratings too low; coating flaked after ~8 years",
        ],
        [
            "Mission Workshop Rambler",
            "Wired 9/10; road.cc 8/10",
            "Water-resistant zips",
            "Fails the strict waterproof test",
        ],
        [
            "SealLine Big Fork 30",
            "4.0/5 REI (n=3); 4.6/5 maker (n=17)",
            "Waterproof, welded",
            "Sweaty; rolltop presses into the neck",
        ],
    ]
    cut = [[Paragraph(x, h) for x in cut_header]]
    cut += [[Paragraph(str(x), cell) for x in r] for r in cut_rows]
    ct = Table(cut, colWidths=[52 * mm, 58 * mm, 45 * mm, 100 * mm], repeatRows=1)
    ct.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, 0), HEAD),
                ("VALIGN", (0, 0), (-1, -1), "TOP"),
                ("GRID", (0, 0), (-1, -1), 0.4, RULE),
                ("LEFTPADDING", (0, 0), (-1, -1), 2.2),
                ("RIGHTPADDING", (0, 0), (-1, -1), 2.2),
                ("TOPPADDING", (0, 0), (-1, -1), 2.6),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 2.6),
                ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, ALT]),
            ]
        )
    )
    story.append(ct)

    def footer(canvas, doc_):
        canvas.saveState()
        canvas.setFont("Helvetica", 6.5)
        canvas.setFillColor(MUTED)
        canvas.drawString(10 * mm, 6 * mm, "minimalism inventory - carry & identity")
        canvas.drawRightString(
            landscape(A4)[0] - 10 * mm, 6 * mm, "page %d" % doc_.page
        )
        canvas.restoreState()

    doc.build(story, onFirstPage=footer, onLaterPages=footer)


if __name__ == "__main__":
    build()
