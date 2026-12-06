#!/usr/bin/env python3
"""Restructure the budget workbook into category sheets, category summaries and a total.

Sheets after this script:
  Consumables | Consumables summary | Wardrobe | Wardrobe summary |
  Appliances & furniture | Appliances summary | Total summary

Run it, then open the workbook once in Numbers or Excel and save it so the
calculated values are cached for viewers that do not recalculate formulas.
"""

from __future__ import annotations

import os
import zipfile
import xml.etree.ElementTree as ET
from xml.sax.saxutils import escape

SRC = os.path.join(os.path.dirname(__file__), "..", "inventory", "yearly-budget.xlsx")
TMP = os.path.join(os.path.dirname(__file__), "..", "inventory", "yearly-budget.category.tmp.xlsx")

NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS_PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships"
NS_CT = "http://schemas.openxmlformats.org/package/2006/content-types"

ET.register_namespace("", NS_MAIN)
ET.register_namespace("r", NS_R)

S_TITLE = 32
S_SUB = 33
S_LABEL = 34
S_CUR = 35
S_COUNT = 36
S_HEAD = 37
S_BODY = 39
S_QTY = 40
S_BDCUR = 41
S_PCT = 47
S_PCT_TOTAL = 48
S_NOTE = 46
S_STATUS = 44


def c_str(ref: str, style: int, text: object) -> str:
    return f'<c r="{ref}" s="{style}" t="inlineStr"><is><t>{escape(str(text))}</t></is></c>'


def c_num(ref: str, style: int, num: object) -> str:
    return f'<c r="{ref}" s="{style}"><v>{num}</v></c>'


def c_formula(ref: str, style: int, formula: str) -> str:
    return f'<c r="{ref}" s="{style}"><f>{escape(formula)}</f></c>'


def row_xml(row: int, cells: list[str], height: int = 22) -> str:
    return f'<row r="{row}" ht="{height}" customHeight="1">{"".join(cells)}</row>'


def sheet_xml(rows: list[str], merges: list[str], widths: list[int], dimension: str) -> str:
    cols = "".join(
        f'<col min="{i}" max="{i}" width="{w}" customWidth="1"/>'
        for i, w in enumerate(widths, start=1)
    )
    merge_xml = "".join(f'<mergeCell ref="{m}"/>' for m in merges)
    return f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="{NS_MAIN}" xmlns:r="{NS_R}">
<dimension ref="{dimension}"/>
<sheetViews><sheetView workbookViewId="0"><pane ySplit="3" topLeftCell="A4" activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft" activeCell="A4" sqref="A4"/></sheetView></sheetViews>
<sheetFormatPr defaultRowHeight="15"/>
<cols>{cols}</cols>
<sheetData>{"".join(rows)}</sheetData>
<mergeCells count="{len(merges)}">{merge_xml}</mergeCells>
<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>
<pageSetup orientation="landscape" fitToWidth="1"/>
</worksheet>'''


def build_consumables_summary() -> str:
    rows: list[str] = []
    rows.append(row_xml(1, [c_str("A1", S_TITLE, "Consumables summary")], 26))
    rows.append(row_xml(2, [c_str("A2", S_SUB, "Annual spend on repeat purchases. Discounted figures come from column M of the detail sheet.")], 30))
    rows.append(row_xml(4, [
        c_str("A4", S_LABEL, "Annual"),
        c_formula("B4", S_CUR, "SUM(Consumables!J3:J997)"),
        c_str("C4", S_LABEL, "Discounted annual"),
        c_formula("D4", S_CUR, "SUM(Consumables!M3:M997)"),
        c_str("E4", S_LABEL, "Rows"),
        c_formula("F4", S_COUNT, "COUNTA(Consumables!B3:B997)"),
    ], 20))
    rows.append(row_xml(6, [c_str("A6", S_HEAD, "1. Major categories")], 22))
    rows.append(row_xml(7, [
        c_str("A7", S_HEAD, "Major category"),
        c_str("B7", S_HEAD, "Annual"),
        c_str("C7", S_HEAD, "Discounted"),
        c_str("D7", S_HEAD, "Share"),
        c_str("E7", S_HEAD, "Notes"),
    ], 30))
    majors = [
        ("Grocery", "Food, personal and household consumables"),
        ("Appliance", "Consumable parts for appliances"),
        ("Clothes", "Clothing consumables if any"),
        ("Upkeep", "Services such as haircuts"),
    ]
    for r, (major, note) in enumerate(majors, start=8):
        rows.append(row_xml(r, [
            c_str(f"A{r}", S_BODY, major),
            c_formula(f"B{r}", S_BDCUR, f"SUMIFS(Consumables!$J$3:$J$997,Consumables!$D$3:$D$997,$A{r})"),
            c_formula(f"C{r}", S_BDCUR, f"SUMIFS(Consumables!$M$3:$M$997,Consumables!$D$3:$D$997,$A{r})"),
            c_formula(f"D{r}", S_PCT, f"IFERROR(B{r}/$B$12,0)"),
            c_str(f"E{r}", S_BODY, note),
        ], 24))
    rows.append(row_xml(12, [
        c_str("A12", S_LABEL, "Total"),
        c_formula("B12", S_CUR, "SUM(B8:B11)"),
        c_formula("C12", S_CUR, "SUM(C8:C11)"),
        c_formula("D12", S_PCT_TOTAL, "IFERROR(B12/$B$12,0)"),
        c_str("E12", S_LABEL, ""),
    ], 22))
    rows.append(row_xml(14, [c_str("A14", S_HEAD, "2. Subcategories")], 22))
    rows.append(row_xml(15, [
        c_str("A15", S_HEAD, "Major category"),
        c_str("B15", S_HEAD, "Minor category"),
        c_str("C15", S_HEAD, "Annual"),
        c_str("D15", S_HEAD, "Discounted"),
        c_str("E15", S_HEAD, "Share"),
    ], 30))
    subs = [
        ("Grocery", "Personal hygiene"), ("Grocery", "Inanimate hygiene"),
        ("Appliance", "Cleaning appliance"), ("Upkeep", "Personal"),
    ]
    for r, (major, minor) in enumerate(subs, start=16):
        rows.append(row_xml(r, [
            c_str(f"A{r}", S_BODY, major),
            c_str(f"B{r}", S_BODY, minor),
            c_formula(f"C{r}", S_BDCUR, f"SUMIFS(Consumables!$J$3:$J$997,Consumables!$D$3:$D$997,$A{r},Consumables!$E$3:$E$997,$B{r})"),
            c_formula(f"D{r}", S_BDCUR, f"SUMIFS(Consumables!$M$3:$M$997,Consumables!$D$3:$D$997,$A{r},Consumables!$E$3:$E$997,$B{r})"),
            c_formula(f"E{r}", S_PCT, f"IFERROR(C{r}/$C$20,0)"),
        ], 22))
    rows.append(row_xml(20, [
        c_str("A20", S_LABEL, "Total"), c_str("B20", S_LABEL, ""),
        c_formula("C20", S_CUR, "SUM(C16:C19)"),
        c_formula("D20", S_CUR, "SUM(D16:D19)"),
        c_formula("E20", S_PCT_TOTAL, "IFERROR(C20/$C$20,0)"),
    ], 22))
    rows.append(row_xml(22, [c_str("A22", S_NOTE, "Consumables are tracked by annual usage, not lifespan. The old Summary skipped the first detail row; this one starts at row 3.")], 32))
    return sheet_xml(rows, ["A1:E1", "A2:E2", "A6:E6", "A14:E14", "A22:E22"], [24, 22, 16, 14, 12, 10], "A1:E22")


def build_wardrobe_summary() -> str:
    rows: list[str] = []
    rows.append(row_xml(1, [c_str("A1", S_TITLE, "Wardrobe summary")], 26))
    rows.append(row_xml(2, [c_str("A2", S_SUB, "Clothing, footwear and accessories. Planned annual = Keep + Need; Resell and Idea are shown but excluded.")], 30))
    rows.append(row_xml(4, [
        c_str("A4", S_LABEL, "Planned annual"),
        c_formula("B4", S_CUR, 'SUMIFS(Wardrobe!J8:J34,Wardrobe!O8:O34,"Keep")+SUMIFS(Wardrobe!J8:J34,Wardrobe!O8:O34,"Need")'),
        c_str("C4", S_LABEL, "Monthly"),
        c_formula("D4", S_CUR, 'IFERROR(B4/12,"")'),
        c_str("E4", S_LABEL, "One-off needs"),
        c_formula("F4", S_CUR, 'SUMIFS(Wardrobe!Q8:Q34,Wardrobe!O8:O34,"Need")'),
    ], 20))
    rows.append(row_xml(5, [
        c_str("A5", S_LABEL, "Items"),
        c_formula("B5", S_COUNT, "COUNTA(Wardrobe!B8:B34)"),
        c_str("C5", S_LABEL, "Owned"),
        c_formula("D5", S_COUNT, 'COUNTIF(Wardrobe!O8:O34,"Keep")'),
        c_str("E5", S_LABEL, "Buy"),
        c_formula("F5", S_COUNT, 'COUNTIF(Wardrobe!O8:O34,"Need")'),
    ], 20))
    rows.append(row_xml(7, [c_str("A7", S_HEAD, "1. Status")], 22))
    rows.append(row_xml(8, [
        c_str("A8", S_HEAD, "Status"),
        c_str("B8", S_HEAD, "Rows"),
        c_str("C8", S_HEAD, "Annual"),
        c_str("D8", S_HEAD, "One-off"),
        c_str("E8", S_HEAD, "Share"),
        c_str("F8", S_HEAD, "Notes"),
    ], 30))
    statuses = [
        ("Owned", "Keep", "Owned and staying"),
        ("Resell", "Replace", "Owned but leaving"),
        ("Buy", "Need", "To buy"),
        ("Idea (not committed)", "Idea", "Candidate only"),
    ]
    for r, (label, key, note) in enumerate(statuses, start=9):
        rows.append(row_xml(r, [
            c_str(f"A{r}", S_STATUS, label),
            c_formula(f"B{r}", S_QTY, f'COUNTIF(Wardrobe!$O$8:$O$34,"{key}")'),
            c_formula(f"C{r}", S_BDCUR, f'SUMIFS(Wardrobe!$J$8:$J$34,Wardrobe!$O$8:$O$34,"{key}")'),
            c_formula(f"D{r}", S_BDCUR, f'SUMIFS(Wardrobe!$Q$8:$Q$34,Wardrobe!$O$8:$O$34,"{key}")'),
            c_formula(f"E{r}", S_PCT, f"IFERROR(C{r}/$C$13,0)"),
            c_str(f"F{r}", S_BODY, note),
        ], 22))
    rows.append(row_xml(13, [
        c_str("A13", S_LABEL, "All statuses"),
        c_formula("B13", S_COUNT, "SUM(B9:B12)"),
        c_formula("C13", S_CUR, "SUM(C9:C12)"),
        c_formula("D13", S_CUR, "SUM(D9:D12)"),
        c_formula("E13", S_PCT_TOTAL, "IFERROR(C13/$C$13,0)"),
        c_str("F13", S_LABEL, "Planned annual in B4"),
    ], 22))
    rows.append(row_xml(15, [c_str("A15", S_HEAD, "2. Subcategories")], 22))
    rows.append(row_xml(16, [
        c_str("A16", S_HEAD, "Minor category"),
        c_str("B16", S_HEAD, "Annual"),
        c_str("C16", S_HEAD, "Share"),
        c_str("D16", S_HEAD, "One-off"),
    ], 30))
    subs = ["Tops", "Bottoms", "Outerwear", "Base layer", "Footwear", "Accessories"]
    for r, minor in enumerate(subs, start=17):
        rows.append(row_xml(r, [
            c_str(f"A{r}", S_BODY, minor),
            c_formula(f"B{r}", S_BDCUR, f'SUMIFS(Wardrobe!$J$8:$J$34,Wardrobe!$E$8:$E$34,$A{r},Wardrobe!$O$8:$O$34,"<>Replace",Wardrobe!$O$8:$O$34,"<>Idea")'),
            c_formula(f"C{r}", S_PCT, f"IFERROR(B{r}/$B$23,0)"),
            c_formula(f"D{r}", S_BDCUR, f'SUMIFS(Wardrobe!$Q$8:$Q$34,Wardrobe!$E$8:$E$34,$A{r},Wardrobe!$O$8:$O$34,"Need")'),
        ], 22))
    rows.append(row_xml(23, [
        c_str("A23", S_LABEL, "Total"),
        c_formula("B23", S_CUR, "SUM(B17:B22)"),
        c_formula("C23", S_PCT_TOTAL, "IFERROR(B23/$B$23,0)"),
        c_formula("D23", S_CUR, "SUM(D17:D22)"),
    ], 22))
    rows.append(row_xml(25, [c_str("A25", S_NOTE, "Annual cost uses the lifespan in column N of the detail sheet. The one-off column is the quantity still to buy, not the full replacement cost. The status total includes Resell + Idea; planned annual is B4.")], 32))
    return sheet_xml(rows, ["A1:F1", "A2:F2", "A7:F7", "A15:F15", "A25:F25"], [22, 20, 16, 16, 12, 38], "A1:F25")


def build_appliances_summary() -> str:
    rows: list[str] = []
    rows.append(row_xml(1, [c_str("A1", S_TITLE, "Appliances & furniture summary")], 26))
    rows.append(row_xml(2, [c_str("A2", S_SUB, "Old appliance/furniture notes plus current tech. Annual cost = price ÷ lifespan.")], 30))
    rows.append(row_xml(4, [
        c_str("A4", S_LABEL, "Annual"),
        c_formula("B4", S_CUR, "SUM('Appliances & furniture'!J8:J21)"),
        c_str("C4", S_LABEL, "Monthly"),
        c_formula("D4", S_CUR, 'IFERROR(B4/12,"")'),
        c_str("E4", S_LABEL, "Items"),
        c_formula("F4", S_COUNT, "COUNTA('Appliances & furniture'!B8:B21)"),
    ], 20))
    rows.append(row_xml(6, [c_str("A6", S_HEAD, "1. Major categories")], 22))
    rows.append(row_xml(7, [
        c_str("A7", S_HEAD, "Major category"),
        c_str("B7", S_HEAD, "Annual"),
        c_str("C7", S_HEAD, "Share"),
        c_str("D7", S_HEAD, "Notes"),
    ], 30))
    majors = [
        ("Home & household", "Fridge, laundry, vacuum, furniture"),
        ("Kitchen & dining", "Small kitchen appliances"),
        ("Tech & digital", "Laptop, phone, audio, e-reader"),
    ]
    for r, (major, note) in enumerate(majors, start=8):
        rows.append(row_xml(r, [
            c_str(f"A{r}", S_BODY, major),
            c_formula(f"B{r}", S_BDCUR, f"SUMIFS('Appliances & furniture'!$J$8:$J$21,'Appliances & furniture'!$D$8:$D$21,$A{r})"),
            c_formula(f"C{r}", S_PCT, f"IFERROR(B{r}/$B$11,0)"),
            c_str(f"D{r}", S_BODY, note),
        ], 24))
    rows.append(row_xml(11, [
        c_str("A11", S_LABEL, "Total"),
        c_formula("B11", S_CUR, "SUM(B8:B10)"),
        c_formula("C11", S_PCT_TOTAL, "IFERROR(B11/$B$11,0)"),
        c_str("D11", S_LABEL, ""),
    ], 22))
    rows.append(row_xml(13, [c_str("A13", S_HEAD, "2. Subcategories")], 22))
    rows.append(row_xml(14, [
        c_str("A14", S_HEAD, "Major category"),
        c_str("B14", S_HEAD, "Minor category"),
        c_str("C14", S_HEAD, "Annual"),
        c_str("D14", S_HEAD, "Share"),
    ], 30))
    subs = [
        ("Home & household", "General"), ("Home & household", "Bedroom"), ("Home & household", "Workspace"),
        ("Kitchen & dining", "Kitchen"),
        ("Tech & digital", "Computing"), ("Tech & digital", "Audio"), ("Tech & digital", "Mobile"), ("Tech & digital", "E-reader"),
    ]
    for r, (major, minor) in enumerate(subs, start=15):
        rows.append(row_xml(r, [
            c_str(f"A{r}", S_BODY, major),
            c_str(f"B{r}", S_BODY, minor),
            c_formula(f"C{r}", S_BDCUR, f"SUMIFS('Appliances & furniture'!$J$8:$J$21,'Appliances & furniture'!$D$8:$D$21,$A{r},'Appliances & furniture'!$E$8:$E$21,$B{r})"),
            c_formula(f"D{r}", S_PCT, f"IFERROR(C{r}/$C$23,0)"),
        ], 22))
    rows.append(row_xml(23, [
        c_str("A23", S_LABEL, "Total"),
        c_str("B23", S_LABEL, ""),
        c_formula("C23", S_CUR, "SUM(C15:C22)"),
        c_formula("D23", S_PCT_TOTAL, "IFERROR(C23/$C$23,0)"),
    ], 22))
    rows.append(row_xml(25, [c_str("A25", S_NOTE, "Futon mattress and clothes-store prices are still TBD; they stay at zero until filled in.")], 30))
    return sheet_xml(rows, ["A1:F1", "A2:F2", "A6:F6", "A13:F13", "A25:F25"], [22, 24, 16, 12, 10, 38], "A1:F25")


def build_total_summary() -> str:
    rows: list[str] = []
    rows.append(row_xml(1, [c_str("A1", S_TITLE, "Total summary")], 26))
    rows.append(row_xml(2, [c_str("A2", S_SUB, "Adds the category summaries into one annual total. One-off wardrobe purchases are shown separately.")], 30))
    rows.append(row_xml(4, [
        c_str("A4", S_HEAD, "Category"),
        c_str("B4", S_HEAD, "Annual"),
        c_str("C4", S_HEAD, "Share"),
        c_str("D4", S_HEAD, "Notes"),
    ], 30))
    cats = [
        ("Consumables", "='Consumables summary'!B4", "Repeat purchases"),
        ("Wardrobe", "='Wardrobe summary'!B4", "Clothing, footwear, accessories"),
        ("Appliances & furniture", "='Appliances summary'!B4", "Home, kitchen, tech"),
    ]
    for r, (label, formula, note) in enumerate(cats, start=5):
        rows.append(row_xml(r, [
            c_str(f"A{r}", S_BODY, label),
            c_formula(f"B{r}", S_BDCUR, formula.lstrip("=")),
            c_formula(f"C{r}", S_PCT, f"IFERROR(B{r}/$B$8,0)"),
            c_str(f"D{r}", S_BODY, note),
        ], 24))
    rows.append(row_xml(8, [
        c_str("A8", S_LABEL, "Total"),
        c_formula("B8", S_CUR, "SUM(B5:B7)"),
        c_formula("C8", S_PCT_TOTAL, "IFERROR(B8/$B$8,0)"),
        c_str("D8", S_LABEL, ""),
    ], 22))
    rows.append(row_xml(10, [
        c_str("A10", S_LABEL, "Total annual"),
        c_formula("B10", S_CUR, "B8"),
        c_str("C10", S_LABEL, "Monthly"),
        c_formula("D10", S_CUR, 'IFERROR(B8/12,"")'),
        c_str("E10", S_LABEL, "One-off needs"),
        c_formula("F10", S_CUR, "'Wardrobe summary'!F4"),
    ], 20))
    rows.append(row_xml(12, [c_str("A12", S_HEAD, "Combined major categories")], 22))
    rows.append(row_xml(13, [
        c_str("A13", S_HEAD, "Major category"),
        c_str("B13", S_HEAD, "Consumables"),
        c_str("C13", S_HEAD, "Wardrobe"),
        c_str("D13", S_HEAD, "Appliances"),
        c_str("E13", S_HEAD, "Total"),
        c_str("F13", S_HEAD, "Share"),
    ], 30))
    majors = ["Grocery", "Appliance", "Clothes", "Upkeep", "Home & household", "Kitchen & dining", "Tech & digital"]
    for r, major in enumerate(majors, start=14):
        rows.append(row_xml(r, [
            c_str(f"A{r}", S_BODY, major),
            c_formula(f"B{r}", S_BDCUR, f"SUMIFS(Consumables!$J$3:$J$997,Consumables!$D$3:$D$997,$A{r})"),
            c_formula(f"C{r}", S_BDCUR, f'SUMIFS(Wardrobe!$J$8:$J$34,Wardrobe!$D$8:$D$34,$A{r},Wardrobe!$O$8:$O$34,"<>Replace",Wardrobe!$O$8:$O$34,"<>Idea")'),
            c_formula(f"D{r}", S_BDCUR, f"SUMIFS('Appliances & furniture'!$J$8:$J$21,'Appliances & furniture'!$D$8:$D$21,$A{r})"),
            c_formula(f"E{r}", S_BDCUR, f"B{r}+C{r}+D{r}"),
            c_formula(f"F{r}", S_PCT, f"IFERROR(E{r}/$E$21,0)"),
        ], 22))
    rows.append(row_xml(21, [
        c_str("A21", S_LABEL, "Total"),
        c_formula("B21", S_CUR, "SUM(B14:B20)"),
        c_formula("C21", S_CUR, "SUM(C14:C20)"),
        c_formula("D21", S_CUR, "SUM(D14:D20)"),
        c_formula("E21", S_CUR, "SUM(E14:E20)"),
        c_formula("F21", S_PCT_TOTAL, "IFERROR(E21/$E$21,0)"),
    ], 22))
    rows.append(row_xml(23, [c_str("A23", S_NOTE, "Category totals come from the category summary sheets. The combined table is a cross-check by major category; its total should match B8.")], 32))
    return sheet_xml(rows, ["A1:F1", "A2:F2", "A12:F12", "A23:F23"], [24, 18, 16, 16, 16, 10], "A1:F23")


def patch_lifespans(entries: dict[str, bytes]) -> None:
    ns = {"m": NS_MAIN}
    wardrobe_life = {
        8: 5, 9: 7, 10: 7, 11: 1.5, 12: 10, 13: 10, 14: 10, 15: 10, 16: 10,
        17: 7, 18: 2, 19: 2, 20: 7, 21: 3, 22: 3, 23: 2, 24: 10, 25: 2,
        26: 3, 27: 10, 28: 10, 29: 10, 30: 20, 31: 10, 32: 10, 33: 15, 34: 15,
    }
    appliance_life = {
        8: 12, 9: 12, 10: 12, 11: 15, 12: 12, 13: 12, 14: 5, 15: 10,
        16: 5, 17: 15, 18: 7, 19: 5, 20: 5, 21: 7,
    }
    for sheet, mapping in (("xl/worksheets/sheet3.xml", wardrobe_life), ("xl/worksheets/sheet5.xml", appliance_life)):
        root = ET.fromstring(entries[sheet])
        for row, life in mapping.items():
            for c in root.iter(f"{{{NS_MAIN}}}c"):
                if c.get("r") == f"N{row}":
                    for v in c.findall(f"{{{NS_MAIN}}}v"):
                        c.remove(v)
                    ET.SubElement(c, f"{{{NS_MAIN}}}v").text = str(life)
                    break
        entries[sheet] = ET.tostring(root, encoding="UTF-8", xml_declaration=True)


def main() -> None:
    with zipfile.ZipFile(SRC, "r") as zin:
        entries = {name: zin.read(name) for name in zin.namelist()}

    # Rename the detail sheet so category names are consistent.
    wb_root = ET.fromstring(entries["xl/workbook.xml"])
    for sheet in wb_root.iter(f"{{{NS_MAIN}}}sheet"):
        if sheet.get("name") == "Detailed budget":
            sheet.set("name", "Consumables")

    patch_lifespans(entries)

    entries["xl/worksheets/sheet2.xml"] = build_consumables_summary().encode("utf-8")
    entries["xl/worksheets/sheet4.xml"] = build_total_summary().encode("utf-8")
    entries["xl/worksheets/sheet6.xml"] = build_wardrobe_summary().encode("utf-8")
    entries["xl/worksheets/sheet7.xml"] = build_appliances_summary().encode("utf-8")

    # Rebuild the sheet list in the intended order.
    sheets = wb_root.find(f"{{{NS_MAIN}}}sheets")
    existing = {s.get("name"): s for s in list(sheets)}
    for s in list(sheets):
        sheets.remove(s)

    def sheet(name: str, sheet_id: int, rel_id: str) -> ET.Element:
        el = ET.Element(f"{{{NS_MAIN}}}sheet", {"state": "visible", "name": name, "sheetId": str(sheet_id)})
        el.set(f"{{{NS_R}}}id", rel_id)
        return el

    order = [
        ("Consumables", existing["Consumables"]),
        ("Consumables summary", sheet("Consumables summary", 2, "rId6")),
        ("Wardrobe", existing["Wardrobe"]),
        ("Wardrobe summary", sheet("Wardrobe summary", 6, "rId10")),
        ("Appliances & furniture", existing["Appliances & furniture"]),
        ("Appliances summary", sheet("Appliances summary", 7, "rId11")),
        ("Total summary", sheet("Total summary", 4, "rId8")),
    ]
    for _, el in order:
        sheets.append(el)

    for bv in wb_root.findall(f"{{{NS_MAIN}}}bookViews"):
        wb_root.remove(bv)
    bookviews = ET.Element(f"{{{NS_MAIN}}}bookViews")
    ET.SubElement(bookviews, f"{{{NS_MAIN}}}workbookView", {"activeTab": "6"})
    wb_root.insert(1, bookviews)

    calc = wb_root.find(f"{{{NS_MAIN}}}calcPr")
    if calc is None:
        calc = ET.SubElement(wb_root, f"{{{NS_MAIN}}}calcPr")
    calc.set("fullCalcOnLoad", "1")

    entries["xl/workbook.xml"] = ET.tostring(wb_root, encoding="UTF-8", xml_declaration=True)

    rels_root = ET.fromstring(entries["xl/_rels/workbook.xml.rels"])
    for rel in list(rels_root):
        if rel.get("Id") in ("rId10", "rId11"):
            rels_root.remove(rel)
    for rel_id, target in (("rId10", "worksheets/sheet6.xml"), ("rId11", "worksheets/sheet7.xml")):
        ET.SubElement(rels_root, f"{{{NS_PKG_REL}}}Relationship", {
            "Id": rel_id,
            "Type": "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet",
            "Target": target,
        })
    entries["xl/_rels/workbook.xml.rels"] = ET.tostring(rels_root, encoding="UTF-8", xml_declaration=True)

    content_types = ET.fromstring(entries["[Content_Types].xml"])
    for override in list(content_types):
        if override.get("PartName") in ("/xl/worksheets/sheet6.xml", "/xl/worksheets/sheet7.xml"):
            content_types.remove(override)
    for part in ("/xl/worksheets/sheet6.xml", "/xl/worksheets/sheet7.xml"):
        ET.SubElement(content_types, f"{{{NS_CT}}}Override", {
            "ContentType": "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml",
            "PartName": part,
        })
    entries["[Content_Types].xml"] = ET.tostring(content_types, encoding="UTF-8", xml_declaration=True)

    with zipfile.ZipFile(TMP, "w", zipfile.ZIP_DEFLATED) as zout:
        for name, data in entries.items():
            zout.writestr(name, data)

    os.replace(TMP, SRC)
    print(f"Wrote {SRC}")


if __name__ == "__main__":
    main()
