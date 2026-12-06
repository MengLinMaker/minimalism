#!/usr/bin/env python3
"""Add the appliances sheet and rebuild the combined summary in the budget workbook.

The workbook lives outside the repo, so this script edits it in place. It works on
the XLSX XML directly rather than through openpyxl: openpyxl drops cached formula
values, drawings and a few other parts when it re-saves this Google-Sheets export.
"""

from __future__ import annotations

import os
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path
from xml.sax.saxutils import escape

SRC = Path(__file__).resolve().parent.parent / "inventory" / "yearly-budget.xlsx"
TMP = SRC.with_name("yearly-budget.all.tmp.xlsx")

NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS_PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships"
NS_CT = "http://schemas.openxmlformats.org/package/2006/content-types"

ET.register_namespace("", NS_MAIN)
ET.register_namespace("r", NS_R)

# Style indices already added to the workbook by the wardrobe pass.
S_TITLE = 32
S_SUB = 33
S_LABEL = 34
S_CUR = 35
S_COUNT = 36
S_HEAD = 37
S_HEAD_CALC = 38
S_BODY = 39
S_QTY = 40
S_BDCUR = 41
S_DEC = 42
S_LIFE = 43
S_STATUS = 44
S_LINK = 45
S_NOTE = 46
S_PCT = 47
S_PCT_TOTAL = 48


def c_str(ref: str, style: int, text: object) -> str:
    return f'<c r="{ref}" s="{style}" t="inlineStr"><is><t>{escape(str(text))}</t></is></c>'


def c_num(ref: str, style: int, num: object) -> str:
    return f'<c r="{ref}" s="{style}"><v>{num}</v></c>'


def c_formula(ref: str, style: int, formula: str) -> str:
    return f'<c r="{ref}" s="{style}"><f>{escape(formula)}</f></c>'


def c_blank(ref: str, style: int) -> str:
    return f'<c r="{ref}" s="{style}"/>'


def row_xml(row: int, cells: list[str], height: int = 22) -> str:
    return f'<row r="{row}" ht="{height}" customHeight="1">{"".join(cells)}</row>'


# ---------------------------------------------------------------------------
# Appliances & furniture
# ---------------------------------------------------------------------------

APP_ROWS = [
    ("Fridge/Freezer", "Mitsubishi 4S8LEA", "", "Home & household", "General", 1, 1699, 10, "Keep", 0,
     "Old note; verify exact model."),
    ("Washing machine", "Bosch Series 6", "", "Home & household", "General", 1, 999, 10, "Keep", 0, ""),
    ("Dishwasher", "Bosch Series 6", "", "Home & household", "General", 1, 1499, 10, "Keep", 0, ""),
    ("Vacuum", "Miele C3 family", "", "Home & household", "General", 1, 699, 15, "Keep", 0, ""),
    ("Food processor", "Breville Paradice 9", "", "Kitchen & dining", "Kitchen", 1, 525, 10, "Keep", 0,
     "Old note range $499-549; midpoint used."),
    ("Multi cooker", "Instant Pot Duo 5.7L", "", "Kitchen & dining", "Kitchen", 1, 399, 10, "Keep", 0, ""),
    ("Scale", "Anko", "", "Kitchen & dining", "Kitchen", 1, 10, 5, "Keep", 0, ""),
    ("Futon mattress", "Futon mattress", "", "Home & household", "Bedroom", 1, None, 10, "Keep", 0,
     "Price TBD in old notes."),
    ("Clothes store", "Clothes storage", "", "Home & household", "Bedroom", 1, None, 5, "Keep", 0,
     "Price TBD in old notes."),
    ("Desk", "IKEA desk", "", "Home & household", "Workspace", 1, 374, 10, "Keep", 0, ""),
    ("Laptop", "Apple MacBook Pro M4 16-inch", "", "Tech & digital", "Computing", 1, 2399, 5, "Keep", 0,
     "Old note: Apple M4 16 inch."),
    ("Earbuds", "Technics AZ100", "", "Tech & digital", "Audio", 1, 349, 5, "Keep", 0, ""),
    ("Phone", "Phone (model TBD)", "", "Tech & digital", "Mobile", 1, 1000, 3, "Keep", 0,
     "Old note $1000; model TBD."),
    ("E-reader", "BOOX Note Air4 C", "https://boox.com/", "Tech & digital", "E-reader", 1, 699, 5, "Keep", 0,
     "Got Note Air4 C. Old note called it 'Notes'."),
]

APP_HEADERS = [
    "Product type", "Product name", "Link", "Major category", "Minor category",
    "Target qty", "Price (total)", "Unit price", "Annual units", "Yearly cost",
    "Discounted total", "Discounted unit", "Yearly discounted", "Lifespan (yr)",
    "Status", "Qty to buy", "One-off cost", "Notes / role",
]


def build_appliances_sheet() -> str:
    rows: list[str] = []

    rows.append(row_xml(1, [c_str("A1", S_TITLE, "Appliances & furniture - replacement cost and longevity")], 26))
    rows.append(row_xml(2, [c_str(
        "A2", S_SUB,
        "Old notes, cleaned up. Price is the total for the target quantity; annual cost = unit price x "
        "(target qty / lifespan). AUD estimates.",
    )], 30))

    month_formula = 'IFERROR(B4/12,"")'
    idea_formula = 'SUMIFS(J8:J21,O8:O21,"Idea")'
    rows.append(row_xml(4, [
        c_str("A4", S_LABEL, "Annual replacement cost"),
        c_formula("B4", S_CUR, "SUM(J8:J21)"),
        c_str("D4", S_LABEL, "Monthly"),
        c_formula("E4", S_CUR, month_formula),
        c_str("G4", S_LABEL, "Items tracked"),
        c_formula("H4", S_COUNT, "COUNTA(B8:B21)"),
    ], 20))
    rows.append(row_xml(5, [
        c_str("A5", S_LABEL, "One-off needs"),
        c_formula("B5", S_CUR, "SUM(Q8:Q21)"),
        c_str("D5", S_LABEL, "Ideas"),
        c_formula("E5", S_CUR, idea_formula),
        c_str("G5", S_LABEL, "Status"),
        c_str("H5", S_BODY, "Old notes: all Keep"),
    ], 20))

    header_cells = []
    for i, header in enumerate(APP_HEADERS, start=1):
        style = S_HEAD_CALC if i in (8, 9, 10, 12, 13, 17) else S_HEAD
        header_cells.append(c_str(f"{chr(64 + i)}7", style, header))
    rows.append(row_xml(7, header_cells, 34))

    for r, (ptype, name, link, major, minor, qty, price, life, status, buy, note) in enumerate(APP_ROWS, start=8):
        cells = [
            c_str(f"A{r}", S_BODY, ptype),
            c_str(f"B{r}", S_BODY, name),
            c_str(f"C{r}", S_LINK, link) if link else c_blank(f"C{r}", S_LINK),
            c_str(f"D{r}", S_BODY, major),
            c_str(f"E{r}", S_BODY, minor),
            c_num(f"F{r}", S_QTY, qty),
        ]
        cells.append(c_blank(f"G{r}", S_BDCUR) if price is None else c_num(f"G{r}", S_BDCUR, price))
        cells.extend([
            c_formula(f"H{r}", S_BDCUR, f'IFERROR(G{r}/F{r},"")'),
            c_formula(f"I{r}", S_DEC, f'IFERROR(F{r}/N{r},"")'),
            c_formula(f"J{r}", S_BDCUR, f'IFERROR(H{r}*I{r},"")'),
            c_blank(f"K{r}", S_BDCUR),
            c_formula(f"L{r}", S_BDCUR, f'IF(K{r}="","",IFERROR(K{r}/F{r},""))'),
            c_formula(f"M{r}", S_BDCUR, f'IF(L{r}="","",IFERROR(L{r}*I{r},""))'),
            c_num(f"N{r}", S_LIFE, life),
            c_str(f"O{r}", S_STATUS, status),
            c_num(f"P{r}", S_QTY, buy),
            c_formula(f"Q{r}", S_BDCUR, f'IF(P{r}=0,"",IFERROR(H{r}*P{r},""))'),
            c_str(f"R{r}", S_BODY, note),
        ])
        rows.append(row_xml(r, cells, 28))

    note = (
        "Old note: bag line (Fjallraven Raven 28L) is not the actual bag; track the real bag in "
        "Wardrobe / Carry & identity. Tech budget old note was $1000/yr; the cleaned rows come close. "
        "Futon and clothes store prices are still TBD."
    )
    rows.append(row_xml(23, [c_str("A23", S_NOTE, note)], 40))

    cols = "".join(
        f'<col min="{i}" max="{i}" width="{w}" customWidth="1"/>'
        for i, w in enumerate([18, 34, 42, 18, 16, 9, 12, 12, 10, 12, 12, 12, 12, 10, 9, 9, 12, 62], start=1)
    )
    return f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="{NS_MAIN}" xmlns:r="{NS_R}">
<dimension ref="A1:R23"/>
<sheetViews><sheetView workbookViewId="0"><pane ySplit="7" topLeftCell="A8" activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft" activeCell="A8" sqref="A8"/></sheetView></sheetViews>
<sheetFormatPr defaultRowHeight="15"/>
<cols>{cols}</cols>
<sheetData>{"".join(rows)}</sheetData>
<autoFilter ref="A7:R21"/>
<mergeCells count="3"><mergeCell ref="A1:R1"/><mergeCell ref="A2:R2"/><mergeCell ref="A23:R23"/></mergeCells>
<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>
<pageSetup orientation="landscape" fitToWidth="1"/>
</worksheet>'''


# ---------------------------------------------------------------------------
# Combined summary
# ---------------------------------------------------------------------------

MAJOR_ROWS = [
    ("Grocery", "Consumables only"),
    ("Appliance", "Consumables only"),
    ("Clothes", "Wardrobe plus clothes consumables"),
    ("Upkeep", "Haircut"),
    ("Home & household", "Fridge, laundry, vacuum, furniture"),
    ("Kitchen & dining", "Small kitchen appliances"),
    ("Tech & digital", "Laptop, phone, audio, e-reader"),
]

MINOR_ROWS = [
    ("Grocery", "Personal hygiene"), ("Grocery", "Inanimate hygiene"),
    ("Appliance", "Cleaning appliance"), ("Upkeep", "Personal"),
    ("Clothes", "Tops"), ("Clothes", "Bottoms"), ("Clothes", "Outerwear"),
    ("Clothes", "Base layer"), ("Clothes", "Footwear"), ("Clothes", "Accessories"),
    ("Home & household", "General"), ("Home & household", "Bedroom"), ("Home & household", "Workspace"),
    ("Kitchen & dining", "Kitchen"),
    ("Tech & digital", "Computing"), ("Tech & digital", "Audio"), ("Tech & digital", "Mobile"),
    ("Tech & digital", "E-reader"),
]


def build_summary_sheet() -> str:
    rows: list[str] = []

    rows.append(row_xml(1, [c_str("A1", S_TITLE, "Summary - consumables + wardrobe + appliances")], 26))
    rows.append(row_xml(2, [c_str(
        "A2", S_SUB,
        "Combined annual replacement budget. One-off wardrobe purchases are shown separately. All figures AUD.",
    )], 30))

    rows.append(row_xml(4, [
        c_str("A4", S_LABEL, "Consumables annual"),
        c_formula("B4", S_CUR, "SUM('Detailed budget'!J3:J997)"),
        c_str("C4", S_LABEL, "Wardrobe annual"),
        c_formula("D4", S_CUR, "Wardrobe!B4"),
        c_str("E4", S_LABEL, "Appliances annual"),
        c_formula("F4", S_CUR, "'Appliances & furniture'!B4"),
        c_str("G4", S_LABEL, "Total annual"),
        c_formula("H4", S_CUR, "B4+D4+F4"),
    ], 20))
    rows.append(row_xml(5, [
        c_str("A5", S_LABEL, "One-off needs"),
        c_formula("B5", S_CUR, "Wardrobe!H4+'Appliances & furniture'!B5"),
        c_str("C5", S_LABEL, "Combined monthly"),
        c_formula("D5", S_CUR, 'IFERROR(H4/12,"")'),
        c_str("E5", S_LABEL, "Items tracked"),
        c_formula("F5", S_COUNT, "COUNTA(Wardrobe!B8:B34)+COUNTA('Appliances & furniture'!B8:B21)"),
        c_str("G5", S_LABEL, "Sources"),
        c_str("H5", S_BODY, "3 detail sheets"),
    ], 20))

    # Section 1: major categories
    rows.append(row_xml(7, [c_str("A7", S_HEAD, "1. Major categories")], 22))
    header1 = ["Major category", "All subcategories", "Consumables annual", "Wardrobe annual",
               "Appliances annual", "Combined annual", "Share", "Notes"]
    rows.append(row_xml(8, [c_str(f"{chr(64 + i)}8", S_HEAD, h) for i, h in enumerate(header1, start=1)], 30))

    for r, (major, note) in enumerate(MAJOR_ROWS, start=9):
        cells = [
            c_str(f"A{r}", S_BODY, major),
            c_str(f"B{r}", S_BODY, ""),
            c_formula(f"C{r}", S_BDCUR,
                      f"SUMIFS('Detailed budget'!$J$3:$J$997,'Detailed budget'!$D$3:$D$997,$A{r})"),
            c_formula(f"D{r}", S_BDCUR,
                      f'SUMIFS(Wardrobe!$J$8:$J$34,Wardrobe!$D$8:$D$34,$A{r},'
                      f'Wardrobe!$O$8:$O$34,"<>Replace",Wardrobe!$O$8:$O$34,"<>Idea")'),
            c_formula(f"E{r}", S_BDCUR,
                      f"SUMIFS('Appliances & furniture'!$J$8:$J$21,"
                      f"'Appliances & furniture'!$D$8:$D$21,$A{r})"),
            c_formula(f"F{r}", S_BDCUR, f"C{r}+D{r}+E{r}"),
            c_formula(f"G{r}", S_PCT, f"IFERROR(F{r}/$F$16,0)"),
            c_str(f"H{r}", S_BODY, note),
        ]
        rows.append(row_xml(r, cells, 24))

    rows.append(row_xml(16, [
        c_str("A16", S_LABEL, "Total"), c_str("B16", S_LABEL, ""),
        c_formula("C16", S_CUR, "SUM(C9:C15)"),
        c_formula("D16", S_CUR, "SUM(D9:D15)"),
        c_formula("E16", S_CUR, "SUM(E9:E15)"),
        c_formula("F16", S_CUR, "SUM(F9:F15)"),
        c_formula("G16", S_PCT_TOTAL, "IFERROR(F16/$F$16,0)"),
        c_str("H16", S_LABEL, ""),
    ], 22))

    # Section 2: subcategories
    rows.append(row_xml(18, [c_str("A18", S_HEAD, "2. Subcategory budgets")], 22))
    header2 = ["Major category", "Minor category", "Consumables annual", "Wardrobe annual",
               "Appliances annual", "Combined annual", "Share", "Notes"]
    rows.append(row_xml(19, [c_str(f"{chr(64 + i)}19", S_HEAD, h) for i, h in enumerate(header2, start=1)], 30))

    for r, (major, minor) in enumerate(MINOR_ROWS, start=20):
        cells = [
            c_str(f"A{r}", S_BODY, major),
            c_str(f"B{r}", S_BODY, minor),
            c_formula(f"C{r}", S_BDCUR,
                      f"SUMIFS('Detailed budget'!$J$3:$J$997,'Detailed budget'!$D$3:$D$997,$A{r},"
                      f"'Detailed budget'!$E$3:$E$997,$B{r})"),
            c_formula(f"D{r}", S_BDCUR,
                      f'SUMIFS(Wardrobe!$J$8:$J$34,Wardrobe!$D$8:$D$34,$A{r},Wardrobe!$E$8:$E$34,$B{r},'
                      f'Wardrobe!$O$8:$O$34,"<>Replace",Wardrobe!$O$8:$O$34,"<>Idea")'),
            c_formula(f"E{r}", S_BDCUR,
                      f"SUMIFS('Appliances & furniture'!$J$8:$J$21,"
                      f"'Appliances & furniture'!$D$8:$D$21,$A{r},"
                      f"'Appliances & furniture'!$E$8:$E$21,$B{r})"),
            c_formula(f"F{r}", S_BDCUR, f"C{r}+D{r}+E{r}"),
            c_formula(f"G{r}", S_PCT, f"IFERROR(F{r}/$F$38,0)"),
            c_str(f"H{r}", S_BODY, ""),
        ]
        rows.append(row_xml(r, cells, 22))

    rows.append(row_xml(38, [
        c_str("A38", S_LABEL, "Total"), c_str("B38", S_LABEL, ""),
        c_formula("C38", S_CUR, "SUM(C20:C37)"),
        c_formula("D38", S_CUR, "SUM(D20:D37)"),
        c_formula("E38", S_CUR, "SUM(E20:E37)"),
        c_formula("F38", S_CUR, "SUM(F20:F37)"),
        c_formula("G38", S_PCT_TOTAL, "IFERROR(F38/$F$38,0)"),
        c_str("H38", S_LABEL, ""),
    ], 22))

    # Section 3: durable-goods status
    rows.append(row_xml(40, [c_str("A40", S_HEAD, "3. Status - owned / resell / buy (durable goods)")], 22))
    header3 = ["Status", "Rows", "Annual", "One-off", "Share of annual", "Notes"]
    rows.append(row_xml(41, [c_str(f"{chr(64 + i)}41", S_HEAD, h) for i, h in enumerate(header3, start=1)], 30))
    for r, (label, key, note) in enumerate([
        ("Owned", "Keep", "Wardrobe Keep + appliances"),
        ("Resell", "Replace", "Wardrobe Replace"),
        ("Buy", "Need", "Wardrobe Need"),
        ("Idea (not committed)", "Idea", "Wardrobe Idea"),
    ], start=42):
        cells = [
            c_str(f"A{r}", S_STATUS, label),
            c_formula(
                f"B{r}", S_QTY,
                f'COUNTIF(Wardrobe!$O$8:$O$34,"{key}")+'
                f'COUNTIF(\'Appliances & furniture\'!$O$8:$O$21,"{key}")',
            ),
            c_formula(
                f"C{r}", S_BDCUR,
                f'SUMIFS(Wardrobe!$J$8:$J$34,Wardrobe!$O$8:$O$34,"{key}")+'
                f'SUMIFS(\'Appliances & furniture\'!$J$8:$J$21,'
                f'\'Appliances & furniture\'!$O$8:$O$21,"{key}")',
            ),
            c_formula(
                f"D{r}", S_BDCUR,
                f'SUMIFS(Wardrobe!$Q$8:$Q$34,Wardrobe!$O$8:$O$34,"{key}")+'
                f'SUMIFS(\'Appliances & furniture\'!$Q$8:$Q$21,'
                f'\'Appliances & furniture\'!$O$8:$O$21,"{key}")',
            ),
            c_formula(f"E{r}", S_PCT, f"IFERROR(C{r}/$C$46,0)"),
            c_str(f"F{r}", S_BODY, note),
        ]
        rows.append(row_xml(r, cells, 22))

    rows.append(row_xml(46, [
        c_str("A46", S_LABEL, "Total"),
        c_formula("B46", S_COUNT, "SUM(B42:B45)"),
        c_formula("C46", S_CUR, "SUM(C42:C45)"),
        c_formula("D46", S_CUR, "SUM(D42:D45)"),
        c_formula("E46", S_PCT_TOTAL, "IFERROR(C46/$C$46,0)"),
        c_str("F46", S_LABEL, ""),
    ], 22))

    # Section 4: one-off wardrobe purchases
    rows.append(row_xml(48, [c_str("A48", S_HEAD, "4. One-off purchases - Wardrobe Need only")], 22))
    header4 = ["Minor category", "Items", "One-off cost", "Notes"]
    rows.append(row_xml(49, [c_str(f"{chr(64 + i)}49", S_HEAD, h) for i, h in enumerate(header4, start=1)], 30))
    for r, minor in enumerate(["Tops", "Bottoms", "Outerwear", "Base layer", "Footwear", "Accessories"], start=50):
        cells = [
            c_str(f"A{r}", S_BODY, minor),
            c_formula(f"B{r}", S_QTY,
                      f'COUNTIFS(Wardrobe!$O$8:$O$34,"Need",Wardrobe!$E$8:$E$34,$A{r})'),
            c_formula(f"C{r}", S_BDCUR,
                      f'SUMIFS(Wardrobe!$Q$8:$Q$34,Wardrobe!$O$8:$O$34,"Need",'
                      f"Wardrobe!$E$8:$E$34,$A{r})"),
        ]
        rows.append(row_xml(r, cells, 22))

    rows.append(row_xml(56, [
        c_str("A56", S_LABEL, "Total"),
        c_formula("B56", S_COUNT, "SUM(B50:B55)"),
        c_formula("C56", S_CUR, "SUM(C50:C55)"),
    ], 22))

    note = (
        "Annual figures combine consumables (Detailed budget J), wardrobe planned replacement "
        "(Wardrobe J, Keep+Need), and appliances/furniture (Appliances & furniture J). "
        "One-off purchases are wardrobe Need only. Status covers durable goods (wardrobe + appliances); "
        "consumables are not status-tracked. The old Consumables summary starts at row 5 and "
        "omits the first Detailed budget entry; this Summary sums from row 3. The bag line in the old "
        "appliance notes was not the actual bag; see Wardrobe / Carry & identity."
    )
    rows.append(row_xml(58, [c_str("A58", S_NOTE, note)], 50))

    cols = "".join(
        f'<col min="{i}" max="{i}" width="{w}" customWidth="1"/>'
        for i, w in enumerate([20, 24, 18, 16, 18, 16, 10, 44], start=1)
    )
    return f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="{NS_MAIN}" xmlns:r="{NS_R}">
<dimension ref="A1:H58"/>
<sheetViews><sheetView tabSelected="1" workbookViewId="0"><pane ySplit="3" topLeftCell="A4" activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft" activeCell="A4" sqref="A4"/></sheetView></sheetViews>
<sheetFormatPr defaultRowHeight="15"/>
<cols>{cols}</cols>
<sheetData>{"".join(rows)}</sheetData>
<mergeCells count="6"><mergeCell ref="A1:H1"/><mergeCell ref="A2:H2"/><mergeCell ref="A7:H7"/><mergeCell ref="A18:H18"/><mergeCell ref="A40:H40"/><mergeCell ref="A48:H48"/></mergeCells>
<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>
<pageSetup orientation="landscape" fitToWidth="1"/>
</worksheet>'''


def main() -> None:
    with zipfile.ZipFile(SRC, "r") as zin:
        entries = {name: zin.read(name) for name in zin.namelist()}

    app_sheet_xml = build_appliances_sheet()
    summary_xml = build_summary_sheet()

    wb_root = ET.fromstring(entries["xl/workbook.xml"])
    sheets = wb_root.find(f"{{{NS_MAIN}}}sheets")
    if sheets is None:
        raise RuntimeError("workbook has no sheets element")

    existing = {sheet.get("name"): sheet for sheet in list(sheets)}
    for sheet in list(sheets):
        sheets.remove(sheet)

    app_sheet = ET.Element(f"{{{NS_MAIN}}}sheet", {
        "state": "visible", "name": "Appliances & furniture", "sheetId": "5",
    })
    app_sheet.set(f"{{{NS_R}}}id", "rId9")

    summary_sheet = ET.Element(f"{{{NS_MAIN}}}sheet", {
        "state": "visible", "name": "Summary", "sheetId": "4",
    })
    summary_sheet.set(f"{{{NS_R}}}id", "rId8")

    order = [
        ("Detailed budget", None),
        ("Consumables summary", None),
        ("Wardrobe", None),
        ("Appliances & furniture", app_sheet),
        ("Summary", summary_sheet),
    ]
    for name, replacement in order:
        if replacement is not None:
            sheets.append(replacement)
        elif name in existing:
            sheets.append(existing[name])

    for book_views in wb_root.findall(f"{{{NS_MAIN}}}bookViews"):
        wb_root.remove(book_views)
    book_views = ET.Element(f"{{{NS_MAIN}}}bookViews")
    ET.SubElement(book_views, f"{{{NS_MAIN}}}workbookView", {"activeTab": "4"})
    wb_root.insert(1, book_views)

    calc = wb_root.find(f"{{{NS_MAIN}}}calcPr")
    if calc is None:
        calc = ET.SubElement(wb_root, f"{{{NS_MAIN}}}calcPr")
    calc.set("fullCalcOnLoad", "1")

    workbook_xml = ET.tostring(wb_root, encoding="UTF-8", xml_declaration=True)

    rels_root = ET.fromstring(entries["xl/_rels/workbook.xml.rels"])
    for rel in list(rels_root):
        if rel.get("Id") in ("rId8", "rId9"):
            rels_root.remove(rel)
    for rel_id, target in (("rId8", "worksheets/sheet4.xml"), ("rId9", "worksheets/sheet5.xml")):
        ET.SubElement(rels_root, f"{{{NS_PKG_REL}}}Relationship", {
            "Id": rel_id,
            "Type": "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet",
            "Target": target,
        })
    rels_xml = ET.tostring(rels_root, encoding="UTF-8", xml_declaration=True)

    content_types = ET.fromstring(entries["[Content_Types].xml"])
    for override in list(content_types):
        if override.get("PartName") in ("/xl/worksheets/sheet4.xml", "/xl/worksheets/sheet5.xml"):
            content_types.remove(override)
    for part in ("/xl/worksheets/sheet4.xml", "/xl/worksheets/sheet5.xml"):
        ET.SubElement(content_types, f"{{{NS_CT}}}Override", {
            "ContentType": "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml",
            "PartName": part,
        })
    content_types_xml = ET.tostring(content_types, encoding="UTF-8", xml_declaration=True)

    with zipfile.ZipFile(TMP, "w", zipfile.ZIP_DEFLATED) as zout:
        for name, data in entries.items():
            if name == "xl/workbook.xml":
                zout.writestr(name, workbook_xml)
            elif name == "xl/_rels/workbook.xml.rels":
                zout.writestr(name, rels_xml)
            elif name == "[Content_Types].xml":
                zout.writestr(name, content_types_xml)
            elif name == "xl/worksheets/sheet4.xml":
                zout.writestr(name, summary_xml)
            elif name == "xl/worksheets/sheet5.xml":
                continue
            else:
                zout.writestr(name, data)
        zout.writestr("xl/worksheets/sheet5.xml", app_sheet_xml)

    os.replace(TMP, SRC)
    print(f"Wrote {SRC}")


if __name__ == "__main__":
    main()
