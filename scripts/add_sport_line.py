#!/usr/bin/env python3
"""Add the Sport budget sheet and Sport line to the budget workbook total.

Idempotent: rebuilds sheet8.xml ("Sport") and sheet7.xml ("Total summary") and
ensures the sheet/relationship/content-type entries exist. Writes cached values
for formula cells so previewers that do not recalculate still show numbers.
"""

from __future__ import annotations

import importlib.util
import os
import zipfile
import xml.etree.ElementTree as ET

HERE = os.path.dirname(__file__)
spec = importlib.util.spec_from_file_location("bcw", os.path.join(HERE, "build_category_workbook.py"))
bcw = importlib.util.module_from_spec(spec)
spec.loader.exec_module(bcw)

SRC = os.path.join(HERE, "..", "inventory", "yearly-budget.xlsx")
TMP = os.path.join(HERE, "..", "inventory", "yearly-budget.sport.tmp.xlsx")

NS_MAIN = bcw.NS_MAIN
NS_R = bcw.NS_R
NS_PKG_REL = bcw.NS_PKG_REL
NS_CT = bcw.NS_CT
# Style indices actually present in yearly-budget.xlsx (cellXfs count = 46)
S_TITLE, S_SUB, S_LABEL = 17, 18, 27
S_CUR, S_COUNT, S_HEAD, S_BODY, S_BDCUR = 32, 21, 23, 24, 35
S_PCT, S_PCT_TOTAL, S_NOTE = 26, 29, 18


def c_formula_val(ref: str, style: int, formula: str, val: float | int) -> str:
    return f'<c r="{ref}" s="{style}"><f>{bcw.escape(formula)}</f><v>{val}</v></c>'


SPORT_CAP = 1500
SPORT_MEMBERSHIP = 1089   # $20.95/wk x 52
SPORT_BOULDERING = 190    # Boulder Lab adult 10-visit pass, 1/yr
SPORT_RESERVE = SPORT_CAP - SPORT_MEMBERSHIP - SPORT_BOULDERING  # 221
SPORT_PLANNED = SPORT_MEMBERSHIP + SPORT_BOULDERING              # 1279


def build_sport_sheet() -> str:
    c_str, c_num, c_formula, row_xml, sheet_xml = (
        bcw.c_str, bcw.c_num, bcw.c_formula, bcw.row_xml, bcw.sheet_xml
    )
    rows: list[str] = []
    rows.append(row_xml(1, [c_str("A1", S_TITLE, "Sport - fitness activity budget")], 26))
    rows.append(row_xml(2, [c_str(
        "A2", S_SUB,
        "A$1,500/yr sport envelope: NPAC/Oasis membership + occasional bouldering 10-pass + equipment/bike reserve.",
    )], 30))
    rows.append(row_xml(4, [
        c_str("A4", S_LABEL, "Budget cap"),
        c_num("B4", S_CUR, SPORT_CAP),
        c_str("C4", S_LABEL, "Monthly"),
        c_formula_val("D4", S_CUR, "IFERROR(B4/12,\"\")", SPORT_CAP / 12),
        c_str("E4", S_LABEL, "Planned spend"),
        c_formula_val("F4", S_CUR, "SUM(B8:B9)", SPORT_PLANNED),
        c_str("G4", S_LABEL, "Margin"),
        c_formula_val("H4", S_CUR, "B4-F4", SPORT_RESERVE),
    ], 20))
    rows.append(row_xml(6, [
        c_str("A6", S_HEAD, "Item"),
        c_str("B6", S_HEAD, "Type"),
        c_str("C6", S_HEAD, "Annual cost"),
        c_str("D6", S_HEAD, "Notes"),
    ], 30))
    rows.append(row_xml(7, [
        c_str("A7", S_BODY, "NPAC/Oasis Gym & Aquatic membership"),
        c_str("B7", S_BODY, "Recurring"),
        c_num("C7", S_BDCUR, SPORT_MEMBERSHIP),
        c_str("D7", S_BODY,
              "$20.95/wk x 52; includes group fitness at NPAC + Oasis, gym, pool/sauna; joining fee confirm; "
              "target classes BodyPump / LES MILLS CEREMONY at NPAC"),
    ], 42))
    rows.append(row_xml(8, [
        c_str("A8", S_BODY, "Boulder Lab Clayton South 10-pass (occasional)"),
        c_str("B8", S_BODY, "Annual pass"),
        c_num("C8", S_BDCUR, SPORT_BOULDERING),
        c_str("D8", S_BODY,
              "1 pass/yr: $190, 10 visits, valid 12 months, all 3 locations; ~$19/visit; "
              "upper-body pulling/grip/back/core bonus; gear hire $7/visit extra; second pass would exceed cap"),
    ], 42))
    rows.append(row_xml(9, [
        c_str("A9", S_BODY, "Equipment / bike reserve (unallocated margin)"),
        c_str("B9", S_BODY, "Reserve"),
        c_formula_val("C9", S_BDCUR, "B4-B7-B8", SPORT_RESERVE),
        c_str("D9", S_BODY,
              "Remaining margin for bike cover/bag, lights, puncture-resistant tyres, lock, swim kit, "
              "optional resistance bands; spend only as needed"),
    ], 42))
    rows.append(row_xml(11, [
        c_str("A11", S_LABEL, "Total allocated"),
        c_formula_val("B11", S_CUR, "SUM(C7:C9)", SPORT_CAP),
        c_str("C11", S_LABEL, "Hard cap"),
        c_num("D11", S_CUR, SPORT_CAP),
        c_str("E11", S_LABEL, "Planned spend"),
        c_formula_val("F11", S_CUR, "C7+C8", SPORT_PLANNED),
        c_str("G11", S_LABEL, "Margin"),
        c_formula_val("H11", S_CUR, "B11-F11", SPORT_RESERVE),
    ], 22))
    rows.append(row_xml(13, [c_str("A13", S_NOTE,
        "Budget rule: hard cap A$1,500/yr for sport. Membership is recurring; bouldering 10-pass is once per year; "
        "remaining margin is for equipment/bike upgrades and only counted as spent when used. "
        "If a joining fee is charged, take it from the equipment/bike reserve. Check timetable/signup fees before locking in.")], 40))
    return sheet_xml(rows, ["A1:H1", "A2:H2", "A6:D6", "A13:H13"],
                     [38, 14, 14, 80, 14, 14, 12, 12], "A1:H13")


def build_total_summary() -> str:
    c_str, c_num, c_formula, row_xml, sheet_xml = (
        bcw.c_str, bcw.c_num, bcw.c_formula, bcw.row_xml, bcw.sheet_xml
    )
    cons, ward, appl, food = 786.6121568627451, 767.4238095238095, 1212.654761904762, 2400
    sport = SPORT_CAP
    total = cons + ward + appl + food + sport
    rows: list[str] = []
    rows.append(row_xml(1, [c_str("A1", S_TITLE, "Total summary")], 26))
    rows.append(row_xml(2, [c_str("A2", S_SUB,
        "Adds the category summaries into one annual total. Food is a single variable line; Sport is a A$1,500/yr envelope.")], 30))
    rows.append(row_xml(4, [
        c_str("A4", S_HEAD, "Category"),
        c_str("B4", S_HEAD, "Annual"),
        c_str("C4", S_HEAD, "Share"),
        c_str("D4", S_HEAD, "Notes"),
    ], 30))
    cats = [
        ("Consumables", "='Consumables summary'!B4", "Repeat purchases", cons),
        ("Wardrobe", "='Wardrobe summary'!B4", "Clothing, footwear, accessories", ward),
        ("Appliances & furniture", "='Appliances summary'!B4", "Home, kitchen, tech", appl),
        ("Food (variable)", None, "Single line; not itemised", food),
        ("Sport (envelope)", "=Sport!B4", "A$1,500 cap: $1,089 membership + $190 bouldering 10-pass + $221 equipment/bike reserve", sport),
    ]
    for r, (label, formula, note, val) in enumerate(cats, start=5):
        cells = [c_str(f"A{r}", S_BODY, label)]
        if formula:
            cells.append(c_formula_val(f"B{r}", S_BDCUR, formula.lstrip("="), val))
        else:
            cells.append(c_num(f"B{r}", S_BDCUR, val))
        cells.extend([
            c_formula_val(f"C{r}", S_PCT, f"IFERROR(B{r}/$B$10,0)", val / total),
            c_str(f"D{r}", S_BODY, note),
        ])
        rows.append(row_xml(r, cells, 30))
    rows.append(row_xml(10, [
        c_str("A10", S_LABEL, "Total"),
        c_formula_val("B10", S_CUR, "SUM(B5:B9)", total),
        c_formula_val("C10", S_PCT_TOTAL, "IFERROR(B10/$B$10,0)", 1),
        c_str("D10", S_LABEL, ""),
    ], 22))
    rows.append(row_xml(12, [
        c_str("A12", S_LABEL, "Total annual"),
        c_formula_val("B12", S_CUR, "B10", total),
        c_str("C12", S_LABEL, "Monthly"),
        c_formula_val("D12", S_CUR, 'IFERROR(B10/12,"")', total / 12),
        c_str("E12", S_LABEL, "Items"),
        c_formula_val("F12", S_CUR,
                      "COUNTA(Consumables!B3:B997)+COUNTA(Wardrobe!B2:B31)+COUNTA('Appliances & furniture'!B8:B21)+COUNTA(Sport!A7:A9)",
                      62),
    ], 20))
    rows.append(row_xml(14, [c_str("A14", S_HEAD, "Combined major categories")], 22))
    rows.append(row_xml(15, [
        c_str("A15", S_HEAD, "Major category"),
        c_str("B15", S_HEAD, "Consumables"),
        c_str("C15", S_HEAD, "Wardrobe"),
        c_str("D15", S_HEAD, "Appliances"),
        c_str("E15", S_HEAD, "Total"),
        c_str("F15", S_HEAD, "Share"),
    ], 30))
    majors = [
        ("Grocery", 369.1121568627451, 0, 0),
        ("Appliance", 57.5, 0, 0),
        ("Clothes", 0, 767.4238095238095, 0),
        ("Upkeep", 360, 0, 0),
        ("Home & household", 0, 0, 421.28333333333336),
        ("Kitchen & dining", 0, 0, 79),
        ("Tech & digital", 0, 0, 712.3714285714286),
    ]
    for r, (major, bv, cv, dv) in enumerate(majors, start=16):
        ev = bv + cv + dv
        rows.append(row_xml(r, [
            c_str(f"A{r}", S_BODY, major),
            c_formula_val(f"B{r}", S_BDCUR, f"SUMIFS(Consumables!$J$3:$J$997,Consumables!$D$3:$D$997,$A{r})", bv),
            c_formula_val(f"C{r}", S_BDCUR, f'SUMIFS(Wardrobe!$K$2:$K$31,Wardrobe!$D$2:$D$31,$A{r})', cv),
            c_formula_val(f"D{r}", S_BDCUR, f"SUMIFS('Appliances & furniture'!$J$8:$J$21,'Appliances & furniture'!$D$8:$D$21,$A{r})", dv),
            c_formula_val(f"E{r}", S_BDCUR, f"B{r}+C{r}+D{r}", ev),
            c_formula_val(f"F{r}", S_PCT, f"IFERROR(E{r}/$E$25,0)", ev / total),
        ], 22))
    rows.append(row_xml(23, [
        c_str("A23", S_BODY, "Food (variable)"),
        c_num("B23", S_BDCUR, 0), c_num("C23", S_BDCUR, 0), c_num("D23", S_BDCUR, 0),
        c_formula_val("E23", S_BDCUR, "B8", food),
        c_formula_val("F23", S_PCT, "IFERROR(E23/$E$25,0)", food / total),
    ], 22))
    rows.append(row_xml(24, [
        c_str("A24", S_BODY, "Sport (envelope)"),
        c_num("B24", S_BDCUR, 0), c_num("C24", S_BDCUR, 0), c_num("D24", S_BDCUR, 0),
        c_formula_val("E24", S_BDCUR, "B9", sport),
        c_formula_val("F24", S_PCT, "IFERROR(E24/$E$25,0)", sport / total),
    ], 22))
    rows.append(row_xml(25, [
        c_str("A25", S_LABEL, "Total"),
        c_formula_val("B25", S_CUR, "SUM(B16:B24)", cons),
        c_formula_val("C25", S_CUR, "SUM(C16:C24)", ward),
        c_formula_val("D25", S_CUR, "SUM(D16:D24)", appl),
        c_formula_val("E25", S_CUR, "SUM(E16:E24)", total),
        c_formula_val("F25", S_PCT_TOTAL, "IFERROR(E25/$E$25,0)", 1),
    ], 22))
    rows.append(row_xml(27, [c_str("A27", S_NOTE,
        "Category totals are an annual projection. Food is a single line; Sport is a A$1,500/yr envelope "
        "($1,279 planned + $221 equipment/bike reserve). One-off purchases are amortised, not tracked as cash flow.")], 32))
    return sheet_xml(rows, ["A1:F1", "A2:F2", "A14:F14", "A27:F27"], [24, 18, 16, 16, 16, 10], "A1:F27")


def main() -> None:
    with zipfile.ZipFile(SRC, "r") as zin:
        entries = {n: zin.read(n) for n in zin.namelist()}

    entries["xl/worksheets/sheet8.xml"] = build_sport_sheet().encode("utf-8")
    entries["xl/worksheets/sheet7.xml"] = build_total_summary().encode("utf-8")

    wb_root = ET.fromstring(entries["xl/workbook.xml"])
    sheets = wb_root.find(f"{{{NS_MAIN}}}sheets")
    # drop existing Sport
    for s in list(sheets):
        if s.get("name") == "Sport":
            sheets.remove(s)
    # insert Sport before Total summary
    sport_el = ET.Element(f"{{{NS_MAIN}}}sheet", {
        "state": "visible", "name": "Sport", "sheetId": "8",
        f"{{{NS_R}}}id": "rId21",
    })
    total_el = None
    for s in list(sheets):
        if s.get("name") == "Total summary":
            total_el = s
            sheets.remove(s)
    sheets.append(sport_el)
    if total_el is not None:
        sheets.append(total_el)
    calc = wb_root.find(f"{{{NS_MAIN}}}calcPr")
    if calc is not None:
        calc.set("fullCalcOnLoad", "1")
    entries["xl/workbook.xml"] = ET.tostring(wb_root, encoding="UTF-8", xml_declaration=True)

    rels_root = ET.fromstring(entries["xl/_rels/workbook.xml.rels"])
    for rel in list(rels_root):
        if rel.get("Id") == "rId21":
            rels_root.remove(rel)
    ET.SubElement(rels_root, f"{{{NS_PKG_REL}}}Relationship", {
        "Id": "rId21",
        "Type": "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet",
        "Target": "worksheets/sheet8.xml",
    })
    entries["xl/_rels/workbook.xml.rels"] = ET.tostring(rels_root, encoding="UTF-8", xml_declaration=True)

    ct = ET.fromstring(entries["[Content_Types].xml"])
    for ov in list(ct):
        if ov.get("PartName") == "/xl/worksheets/sheet8.xml":
            ct.remove(ov)
    ET.SubElement(ct, f"{{{NS_CT}}}Override", {
        "ContentType": "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml",
        "PartName": "/xl/worksheets/sheet8.xml",
    })
    entries["[Content_Types].xml"] = ET.tostring(ct, encoding="UTF-8", xml_declaration=True)

    with zipfile.ZipFile(TMP, "w", zipfile.ZIP_DEFLATED) as zout:
        for name, data in entries.items():
            zout.writestr(name, data)
    os.replace(TMP, SRC)
    print(f"Wrote {SRC}")


if __name__ == "__main__":
    main()
