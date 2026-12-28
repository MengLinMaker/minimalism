"""Build the minimal daypack shortlist PDF.

Run: python3 scripts/make_daypack_pdf.py
Output: research/2026/2026-11-28-daypack-comparison.pdf
"""

from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import mm
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

OUT = "research/2026/2026-11-28-daypack-comparison.pdf"
INK = colors.HexColor("#111827")
MUTED = colors.HexColor("#6b7280")
RULE = colors.HexColor("#e5e7eb")
HEAD = colors.HexColor("#111827")
PICK = colors.HexColor("#ecfdf5")
LINK = "#1d4ed8"

title = ParagraphStyle("title", fontName="Helvetica-Bold", fontSize=18, leading=21, textColor=INK)
sub = ParagraphStyle("sub", fontName="Helvetica", fontSize=8.5, leading=11, textColor=MUTED)
h = ParagraphStyle("h", fontName="Helvetica-Bold", fontSize=7.5, leading=8.5, textColor=colors.white)
h_c = ParagraphStyle("hc", fontName="Helvetica-Bold", fontSize=7.5, leading=8.5, textColor=colors.white, alignment=1)
cell = ParagraphStyle("cell", fontName="Helvetica", fontSize=8.8, leading=10.5, textColor=INK)
cell_b = ParagraphStyle("cellb", fontName="Helvetica-Bold", fontSize=8.8, leading=10.5, textColor=INK)
note = ParagraphStyle("note", fontName="Helvetica", fontSize=8.5, leading=11.5, textColor=MUTED)
body = ParagraphStyle("body", fontName="Helvetica", fontSize=9.5, leading=13, textColor=INK)
body_b = ParagraphStyle("bodyb", fontName="Helvetica-Bold", fontSize=10, leading=13, textColor=INK)

LINKS = {
    "Ulvö 30": "https://www.fjallraven.com/us/en-us/bags-gear/backpacks-bags/daypacks/ulvo-rolltop-30",
    "Simms Dry Creek Z 25": "https://www.simmsfishing.com/products/dry-creek-z-backpack",
    "Red Equipment 30": "https://red.equipment/products/waterproof-backpack",
    "Ortlieb Atrack 35": "https://us.ortlieb.com/products/atrack",
    "Ortlieb Commuter 27": "https://us.ortlieb.com/products/commuter-daypack",
    "Macaroon Large": "https://doughnutofficial.com/products/macaroon-large-cordura-backpack",
}


def linked(name):
    url = LINKS.get(name)
    if not url:
        return name
    return '<a href="%s" color="%s">%s</a>' % (url, LINK, name)


def build():
    doc = SimpleDocTemplate(
        OUT,
        pagesize=landscape(A4),
        leftMargin=14 * mm,
        rightMargin=14 * mm,
        topMargin=12 * mm,
        bottomMargin=12 * mm,
        title="Waterproof daypack shortlist",
        author="minimalism inventory",
    )

    story = [
        Paragraph("Waterproof daypack shortlist", title),
        Paragraph(
            "Benchmark: Macaroon Large, 20 L. Needs: 25 L+, 15 in laptop, two "
            "bottle pockets, a one-hour downpour, low weight. Prices in AUD, RRP "
            "Nov 2026 (converted where no local RRP). Pack names link to product "
            "pages.",
            sub,
        ),
        Spacer(1, 6 * mm),
    ]

    rows = [
        ["Ulvö 30", "30 L", "1,040 g", "4", "2", "1", "2", '15"', "A$320"],
        ["Simms Dry Creek Z 25", "25 L", "1,000 g", "12", "8", "6", "2", '15"', "A$510"],
        ["Red Equipment 30", "30 L", "1,570 g", "10", "6", "4", "2", '15"', "A$199"],
        ["Ortlieb Atrack 35", "35 L", "1,470 g", "12", "6", "4", "2", "None", "A$300"],
        ["Ortlieb Commuter 27", "27 L", "800 g", "8", "4", "3", "0", '15.4"', "A$280"],
        ["Macaroon Large", "20 L", "972 g", "0.5", "0.3", "0.1", "2", '15"', "A$165"],
    ]

    data = [
        [Paragraph("Pack", h)]
        + [Paragraph(x, h_c) for x in ["Vol", "Weight", "Rain hours", "", "", "Bottles", "Laptop", "Price"]],
        [Paragraph(x, h_c) for x in ["", "", "", "new", "5 y", "10 y", "", "", ""]],
    ]
    for i, r in enumerate(rows):
        style = cell_b if i == 0 else cell
        data.append(
            [Paragraph(linked(r[0]), style)]
            + [Paragraph(str(x), cell) for x in r[1:]]
        )

    widths = [86, 19, 21, 21, 21, 21, 21, 23, 23]
    t = Table(data, colWidths=[w * mm for w in widths], repeatRows=2)
    t.setStyle(TableStyle([
        ("SPAN", (3, 0), (5, 0)),
        ("SPAN", (0, 0), (0, 1)),
        ("SPAN", (1, 0), (1, 1)),
        ("SPAN", (2, 0), (2, 1)),
        ("SPAN", (6, 0), (6, 1)),
        ("SPAN", (7, 0), (7, 1)),
        ("SPAN", (8, 0), (8, 1)),
        ("BACKGROUND", (0, 0), (-1, 1), HEAD),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("ALIGN", (3, 0), (5, 0), "CENTER"),
        ("ALIGN", (1, 1), (-1, -1), "CENTER"),
        ("ALIGN", (0, 2), (0, -1), "LEFT"),
        ("TOPPADDING", (0, 0), (-1, -1), 6),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
        ("LEFTPADDING", (0, 0), (-1, -1), 3),
        ("RIGHTPADDING", (0, 0), (-1, -1), 3),
        ("LINEBELOW", (0, 1), (-1, 1), 1, HEAD),
        ("LINEBELOW", (0, 2), (-1, -2), 0.4, RULE),
        ("BACKGROUND", (0, 2), (-1, 2), PICK),
    ]))
    story.append(t)
    story.append(Spacer(1, 8 * mm))

    story.append(Paragraph("Pick", body_b))
    story.append(Spacer(1, 2 * mm))
    story.append(
        Paragraph(
            "<b>Ulvö 30</b> is the closest stock bag to the ideal: Commuter-level "
            "simplicity, plus two bottle pockets and a 15 in sleeve, at 1,040 g and "
            "A$320. The trade is taped seams: rain margin falls from 4 h to 1 h by "
            "year ten.",
            body,
        )
    )
    story.append(Spacer(1, 2.5 * mm))
    story.append(
        Paragraph(
            "The <b>Commuter 27</b> is out: no integrated bottles, and strap-on "
            "holders are a hack. No stock bag has its exact pocket set plus bottles. "
            "The Ulvö gives up the front quick zip and the laptop organiser, adds "
            "240 g, and buys two integrated bottle pockets, 30 L and a cleaner shape.",
            body,
        )
    )
    story.append(Spacer(1, 2.5 * mm))
    story.append(
        Paragraph(
            "<b>Simms Dry Creek Z 25</b> if you want the zip and immersion: 6 h at "
            "year ten, 1.0 kg, but 25 L, A$510 and a fishing look. <b>Red 30</b> is "
            "the welded alternative at 1,570 g and A$199.",
            body,
        )
    )
    story.append(Spacer(1, 8 * mm))
    story.append(
        Paragraph(
            "Rain hours: conservative estimate at 10 mm/h, three rolls, main "
            "compartment only; new, after 5 years, after 10 years of care. "
            "Not a manufacturer rating.",
            note,
        )
    )

    def footer(canvas, doc_):
        canvas.saveState()
        canvas.setFont("Helvetica", 7)
        canvas.setFillColor(MUTED)
        canvas.drawString(14 * mm, 7 * mm, "minimalism inventory - carry & identity")
        canvas.restoreState()

    doc.build(story, onFirstPage=footer, onLaterPages=footer)


if __name__ == "__main__":
    build()
