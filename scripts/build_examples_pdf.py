#!/usr/bin/env python3
"""Build one PDF from the examples/ markdown files.

Run:   python3 scripts/build_examples_pdf.py
Watch: python3 scripts/build_examples_pdf.py --watch
Output: examples/minimalism-examples.pdf

Every `.md` file in examples/ is included automatically: README first, numbered
guides in name order, sources last. The markdown is parsed directly into
ReportLab flowables so the source files stay the single source of truth. Tables,
code blocks, links, lists and headings are supported; complex markdown is
deliberately out of scope.
"""

from __future__ import annotations

import argparse
import os
import re
import textwrap
import time

from reportlab.lib import colors
from reportlab.lib.enums import TA_LEFT
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import mm
from reportlab.platypus import (
    BaseDocTemplate,
    Frame,
    HRFlowable,
    PageBreak,
    PageTemplate,
    Paragraph,
    Preformatted,
    Spacer,
    Table,
    TableStyle,
)
from reportlab.platypus.tableofcontents import TableOfContents

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
EXAMPLES = os.path.join(ROOT, "examples")
OUT = os.path.join(EXAMPLES, "minimalism-examples.pdf")

INK = colors.HexColor("#111827")
MUTED = colors.HexColor("#6b7280")
RULE = colors.HexColor("#e5e7eb")
HEAD = colors.HexColor("#111827")
LINK = "#1d4ed8"

LM = RM = 18 * mm
TM = BM = 18 * mm
PAGE_W, PAGE_H = A4
FRAME_W = PAGE_W - LM - RM
FRAME_H = PAGE_H - TM - BM

TITLE = ParagraphStyle(
    "Title", fontName="Helvetica-Bold", fontSize=30, leading=34,
    textColor=INK, spaceAfter=8,
)
SUBTITLE = ParagraphStyle(
    "Subtitle", fontName="Helvetica", fontSize=13, leading=18,
    textColor=MUTED, spaceAfter=10,
)
META = ParagraphStyle(
    "Meta", fontName="Helvetica", fontSize=9, leading=13, textColor=MUTED,
)
TOC_TITLE = ParagraphStyle(
    "TOCTitle", fontName="Helvetica-Bold", fontSize=20, leading=24,
    textColor=INK, spaceAfter=12,
)
H1 = ParagraphStyle(
    "H1", fontName="Helvetica-Bold", fontSize=20, leading=24, textColor=INK,
    spaceBefore=0, spaceAfter=8, keepWithNext=1,
)
H2 = ParagraphStyle(
    "H2", fontName="Helvetica-Bold", fontSize=13.5, leading=17, textColor=INK,
    spaceBefore=10, spaceAfter=4, keepWithNext=1,
)
H3 = ParagraphStyle(
    "H3", fontName="Helvetica-Bold", fontSize=11, leading=14, textColor=INK,
    spaceBefore=8, spaceAfter=3, keepWithNext=1,
)
H4 = ParagraphStyle(
    "H4", fontName="Helvetica-Bold", fontSize=10, leading=13, textColor=INK,
    spaceBefore=6, spaceAfter=2, keepWithNext=1,
)
BODY = ParagraphStyle(
    "Body", fontName="Helvetica", fontSize=9.8, leading=14, textColor=INK,
    spaceAfter=5, alignment=TA_LEFT,
)
BULLET = ParagraphStyle(
    "Bullet", parent=BODY, leftIndent=20, firstLineIndent=-14,
    spaceAfter=2.5,
)
QUOTE = ParagraphStyle(
    "Quote", parent=BODY, leftIndent=10, textColor=MUTED,
    borderPadding=6, borderWidth=0, spaceBefore=3, spaceAfter=5,
)
CODE = ParagraphStyle(
    "Code", fontName="Courier", fontSize=8.2, leading=10.2, textColor=INK,
    backColor=colors.HexColor("#f6f8fa"), borderPadding=6,
    borderWidth=0.5, borderColor=RULE, spaceBefore=4, spaceAfter=7,
)
TABLE_HEAD = ParagraphStyle(
    "TableHead", fontName="Helvetica-Bold", fontSize=8, leading=10,
    textColor=colors.white,
)
TABLE_CELL = ParagraphStyle(
    "TableCell", fontName="Helvetica", fontSize=8.4, leading=10.5, textColor=INK,
)
TABLE_CELL_SMALL = ParagraphStyle(
    "TableCellSmall", fontName="Helvetica", fontSize=7.3, leading=9.2, textColor=INK,
)

# Standard PDF fonts are WinAnsi. Replace characters they cannot draw.
UNICODE = {
    "\u2192": "->",
    "\u2190": "<-",
    "\u00d7": "x",
    "\u00f7": "/",
    "\u2212": "-",
    "\u2264": "<=",
    "\u2265": ">=",
    "\u2014": "-",
    "\u2013": "-",
    "\u2018": "'",
    "\u2019": "'",
    "\u201c": '"',
    "\u201d": '"',
    "\u2026": "...",
    "\u2022": "-",
    "\u2248": "~",
    "\u2260": "!=",
    "\u00b1": "+/-",
    "\u00b0": " deg",
}


def clean(text: str) -> str:
    for old, new in UNICODE.items():
        text = text.replace(old, new)
    return text


def inline(text: str) -> str:
    """Convert the small inline markdown subset used in examples/ to ReportLab HTML."""
    text = clean(text)
    text = text.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")

    stash: dict[str, str] = {}

    def keep(html: str) -> str:
        key = "\x00%d\x00" % len(stash)
        stash[key] = html
        return key

    text = re.sub(
        r"`([^`]+)`",
        lambda m: keep('<font name="Courier">%s</font>' % m.group(1)),
        text,
    )
    text = re.sub(
        r"\[([^\]]+)\]\(([^)]+)\)",
        lambda m: keep('<a href="%s" color="%s">%s</a>' % (m.group(2), LINK, m.group(1))),
        text,
    )
    text = re.sub(
        r"&lt;(https?://.+?)&gt;",
        lambda m: keep('<a href="%s" color="%s">%s</a>' % (m.group(1), LINK, m.group(1))),
        text,
    )
    text = re.sub(r"\*\*(.+?)\*\*", r"<b>\1</b>", text)
    text = re.sub(r"(?<!\*)\*(?!\*)(.+?)(?<!\*)\*(?!\*)", r"<i>\1</i>", text)

    for key, html in stash.items():
        text = text.replace(key, html)
    return text


def is_table_start(lines: list[str], i: int) -> bool:
    if "|" not in lines[i]:
        return False
    if i + 1 >= len(lines):
        return False
    sep = lines[i + 1]
    return bool(re.match(r"^\s*\|?[\s:|-]+\|?\s*$", sep) and "-" in sep)


def is_block_start(lines: list[str], i: int) -> bool:
    s = lines[i].strip()
    if not s:
        return True
    if s.startswith("```"):
        return True
    if re.match(r"^#{1,6}\s+", s):
        return True
    if re.match(r"^[-*+]\s+", s):
        return True
    if re.match(r"^\d+\.\s+", s):
        return True
    if s.startswith(">"):
        return True
    if re.match(r"^---+\s*$", s):
        return True
    if is_table_start(lines, i):
        return True
    return False


def table_flow(lines: list[str]) -> Table:
    rows: list[list[str]] = []
    for line in lines:
        raw = line.strip()
        if raw.startswith("|"):
            raw = raw[1:]
        if raw.endswith("|"):
            raw = raw[:-1]
        rows.append([c.strip() for c in raw.split("|")])

    ncols = max(len(r) for r in rows)
    rows = [r + [""] * (ncols - len(r)) for r in rows]

    data = []
    for ri, row in enumerate(rows):
        style = TABLE_HEAD if ri == 0 else (TABLE_CELL_SMALL if ncols >= 7 else TABLE_CELL)
        data.append([Paragraph(inline(c), style) for c in row])

    if ncols == 2:
        widths = [0.38, 0.62]
    elif ncols == 3:
        widths = [0.32, 0.34, 0.34]
    elif ncols == 4:
        widths = [0.28, 0.24, 0.24, 0.24]
    elif ncols == 5:
        widths = [0.24, 0.19, 0.19, 0.19, 0.19]
    elif ncols == 6:
        widths = [0.22, 0.16, 0.16, 0.16, 0.15, 0.15]
    elif ncols == 7:
        widths = [0.18, 0.14, 0.14, 0.14, 0.13, 0.13, 0.14]
    elif ncols == 8:
        widths = [0.17, 0.12, 0.12, 0.12, 0.12, 0.11, 0.12, 0.12]
    elif ncols == 9:
        widths = [0.16, 0.11, 0.11, 0.11, 0.11, 0.10, 0.10, 0.10, 0.10]
    else:
        widths = [1.0 / ncols] * ncols

    table = Table(
        data,
        colWidths=[w * FRAME_W for w in widths],
        repeatRows=1,
    )
    table.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, 0), HEAD),
                ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                ("VALIGN", (0, 0), (-1, -1), "TOP"),
                ("GRID", (0, 0), (-1, -1), 0.4, RULE),
                ("LEFTPADDING", (0, 0), (-1, -1), 3),
                ("RIGHTPADDING", (0, 0), (-1, -1), 3),
                ("TOPPADDING", (0, 0), (-1, -1), 4),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
                ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#f9fafb")]),
            ]
        )
    )
    return table


def code_flow(lines: list[str]) -> Preformatted:
    text = clean("\n".join(lines))
    # Preformatted does not wrap; wrap long CSV and formula lines so they stay
    # inside the frame instead of being clipped at the right margin.
    wrapped: list[str] = []
    for line in text.splitlines():
        if len(line) <= 92:
            wrapped.append(line)
        else:
            wrapped.extend(
                textwrap.wrap(
                    line,
                    width=92,
                    subsequent_indent="    ",
                    break_long_words=True,
                    break_on_hyphens=False,
                )
                or [""]
            )
    text = "\n".join(wrapped)
    return Preformatted(text, CODE)


def parse_markdown(text: str) -> list:
    flow: list = []
    lines = text.splitlines()
    i = 0

    while i < len(lines):
        line = lines[i]
        s = line.strip()

        if s.startswith("```"):
            i += 1
            code: list[str] = []
            while i < len(lines) and not lines[i].strip().startswith("```"):
                code.append(lines[i])
                i += 1
            i += 1
            if code and code[0].startswith("item,category"):
                flow.append(
                    Paragraph(
                        "The full 14-column CSV is in examples/sample-rows.csv; the "
                        "appendix shows a compact view.",
                        BODY,
                    )
                )
            else:
                flow.append(code_flow(code))
            continue

        if not s:
            i += 1
            continue

        if is_table_start(lines, i):
            table_lines = [line]
            i += 1
            i += 1  # separator
            while i < len(lines) and lines[i].strip() and "|" in lines[i]:
                table_lines.append(lines[i])
                i += 1
            flow.append(table_flow(table_lines))
            flow.append(Spacer(1, 3 * mm))
            continue

        m = re.match(r"^(#{1,6})\s+(.*)$", s)
        if m:
            level = len(m.group(1))
            heading = m.group(2).strip()
            style = H1 if level == 1 else H2 if level == 2 else H3 if level == 3 else H4
            flow.append(Paragraph(inline(heading), style))
            i += 1
            continue

        if re.match(r"^---+\s*$", s):
            flow.append(
                HRFlowable(width="100%", thickness=0.5, color=RULE, spaceBefore=3, spaceAfter=5)
            )
            i += 1
            continue

        if s.startswith(">"):
            flow.append(Paragraph(inline(s[1:].strip()), QUOTE))
            i += 1
            continue

        m = re.match(r"^[-*+]\s+(.*)$", s)
        if m:
            text = m.group(1).strip()
            i += 1
            while i < len(lines) and lines[i].strip() and not is_block_start(lines, i):
                text += " " + lines[i].strip()
                i += 1
            flow.append(Paragraph("- " + inline(text), BULLET))
            continue

        m = re.match(r"^(\d+)\.\s+(.*)$", s)
        if m:
            text = m.group(2).strip()
            i += 1
            while i < len(lines) and lines[i].strip() and not is_block_start(lines, i):
                text += " " + lines[i].strip()
                i += 1
            flow.append(Paragraph(m.group(1) + ". " + inline(text), BULLET))
            continue

        para = [s]
        i += 1
        while i < len(lines) and lines[i].strip() and not is_block_start(lines, i):
            para.append(lines[i].strip())
            i += 1
        flow.append(Paragraph(inline(" ".join(para)), BODY))

    return flow


def footer(canvas, doc) -> None:
    if doc.page == 1:
        return
    canvas.saveState()
    canvas.setStrokeColor(RULE)
    canvas.setLineWidth(0.5)
    canvas.line(LM, 13 * mm, PAGE_W - RM, 13 * mm)
    canvas.setFont("Helvetica", 8)
    canvas.setFillColor(MUTED)
    canvas.drawString(LM, 8.5 * mm, "Minimalism examples")
    canvas.drawRightString(PAGE_W - RM, 8.5 * mm, str(doc.page))
    canvas.restoreState()


class ExampleDoc(BaseDocTemplate):
    def __init__(self, filename: str, **kwargs):
        super().__init__(filename, **kwargs)
        frame = Frame(
            LM,
            BM,
            FRAME_W,
            FRAME_H,
            id="normal",
            leftPadding=0,
            rightPadding=0,
            topPadding=0,
            bottomPadding=0,
        )
        self.addPageTemplates([PageTemplate(id="main", frames=[frame], onPage=footer)])

    def afterFlowable(self, flowable) -> None:
        if isinstance(flowable, Paragraph):
            style = flowable.style.name
            if style in ("H1", "H2"):
                level = 0 if style == "H1" else 1
                self.notify("TOCEntry", (level, flowable.getPlainText(), self.page))


def sample_table() -> Table:
    headers = ["Item", "Type", "Sharing", "Pack", "Annual cost", "Reserve"]
    rows = [
        ["Lip balm", "consumable", "personal", "4.25 g", "$35.06", "-"],
        ["Toothpaste", "consumable", "personal", "210 g", "$9.52", "-"],
        ["CeraVe 1 L", "consumable", "personal", "1 L", "$39.00", "-"],
        ["Sunscreen", "consumable", "shared", "200 ml", "$159.90", "-"],
        ["Goat milk soap", "consumable", "personal", "200 g", "$25.00", "-"],
        ["Laundry powder", "consumable", "shared", "10 kg", "$20.70", "-"],
        ["Fridge", "durable", "fixed", "1", "-", "$169.90"],
        ["Jeans", "durable", "personal", "1", "-", "$21.43"],
    ]
    data = [[Paragraph(h, TABLE_HEAD) for h in headers]]
    data += [[Paragraph(c, TABLE_CELL) for c in row] for row in rows]
    table = Table(
        data,
        colWidths=[w * FRAME_W for w in [0.26, 0.16, 0.16, 0.16, 0.14, 0.12]],
        repeatRows=1,
    )
    table.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, 0), HEAD),
                ("VALIGN", (0, 0), (-1, -1), "TOP"),
                ("GRID", (0, 0), (-1, -1), 0.4, RULE),
                ("LEFTPADDING", (0, 0), (-1, -1), 3),
                ("RIGHTPADDING", (0, 0), (-1, -1), 3),
                ("TOPPADDING", (0, 0), (-1, -1), 4),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
                ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#f9fafb")]),
            ]
        )
    )
    return table


def discover_files() -> tuple[list[str], str | None]:
    """All examples/*.md, with README first and sources last."""
    names = sorted(name for name in os.listdir(EXAMPLES) if name.endswith(".md"))
    sources = "sources.md" if "sources.md" in names else None
    names = [name for name in names if name != "sources.md"]
    if "README.md" in names:
        names.remove("README.md")
        names.insert(0, "README.md")
    return names, sources


def build() -> None:
    files, sources = discover_files()

    doc = ExampleDoc(
        OUT,
        pagesize=A4,
        leftMargin=LM,
        rightMargin=RM,
        topMargin=TM,
        bottomMargin=BM,
        title="Minimalism examples",
        author="minimalism inventory",
        subject="Reference models for inventory, consumables, reserves and wardrobe",
    )

    toc = TableOfContents()
    toc.levelStyles = [
        ParagraphStyle(
            "TOC0", fontName="Helvetica-Bold", fontSize=10, leading=14,
            spaceBefore=4, textColor=INK,
        ),
        ParagraphStyle(
            "TOC1", fontName="Helvetica", fontSize=9, leading=12,
            leftIndent=12, textColor=INK,
        ),
    ]

    story: list = [
        Spacer(1, 40 * mm),
        Paragraph("Minimalism examples", TITLE),
        Paragraph(
            "Reference models for inventory, consumables, replacement reserves and wardrobe.",
            SUBTITLE,
        ),
        Spacer(1, 6 * mm),
        Paragraph("Compiled from the examples/ folder · December 2026", META),
        PageBreak(),
        Paragraph("Contents", TOC_TITLE),
        toc,
        PageBreak(),
    ]

    for index, name in enumerate(files):
        if index > 0:
            story.append(PageBreak())
        with open(os.path.join(EXAMPLES, name), encoding="utf-8") as handle:
            text = handle.read()
        if name == "README.md":
            text = text.replace("# Examples", "# About these examples", 1)
        story.extend(parse_markdown(text))

    story.extend(
        [
            PageBreak(),
            Paragraph("Appendix - sample rows", H1),
            Paragraph(
                "A compact version of examples/sample-rows.csv. The full CSV has more "
                "columns for price tracking and notes.",
                BODY,
            ),
            Spacer(1, 3 * mm),
            sample_table(),
            PageBreak(),
        ]
    )

    if sources:
        with open(os.path.join(EXAMPLES, sources), encoding="utf-8") as handle:
            story.extend(parse_markdown(handle.read()))

    doc.multiBuild(story)
    print(OUT)


def source_state() -> dict[str, tuple[float, int]]:
    paths = [
        os.path.join(EXAMPLES, name)
        for name in os.listdir(EXAMPLES)
        if name.endswith((".md", ".csv"))
    ]
    paths.append(os.path.abspath(__file__))
    return {path: (os.path.getmtime(path), os.path.getsize(path)) for path in paths}


def watch() -> None:
    print("Watching examples/ for changes. Ctrl-C to stop.")
    state = source_state()
    while True:
        time.sleep(1.0)
        current = source_state()
        if current == state:
            continue
        time.sleep(0.3)
        try:
            build()
        except Exception as exc:  # keep watching after a bad edit
            print("Build failed: %s" % exc)
        state = source_state()


def main() -> None:
    parser = argparse.ArgumentParser(description="Build one PDF from examples/*.md")
    parser.add_argument(
        "--watch",
        action="store_true",
        help="rebuild whenever a markdown or CSV file in examples/ changes",
    )
    args = parser.parse_args()

    if args.watch:
        try:
            build()
        except Exception as exc:
            print("Initial build failed: %s" % exc)
        watch()
    else:
        build()


if __name__ == "__main__":
    main()
