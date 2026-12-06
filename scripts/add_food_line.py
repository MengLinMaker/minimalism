#!/usr/bin/env python3
"""Add a single variable Food line to the Total summary."""

from __future__ import annotations

import importlib.util
import os
import zipfile

HERE = os.path.dirname(__file__)
spec = importlib.util.spec_from_file_location("bcw", os.path.join(HERE, "build_category_workbook.py"))
bcw = importlib.util.module_from_spec(spec)
spec.loader.exec_module(bcw)

SRC = os.path.join(HERE, "..", "inventory", "yearly-budget.xlsx")
TMP = os.path.join(HERE, "..", "inventory", "yearly-budget.food.tmp.xlsx")


def build() -> str:
    c_str = bcw.c_str
    c_formula = bcw.c_formula
    c_num = bcw.c_num
    row_xml = bcw.row_xml
    sheet_xml = bcw.sheet_xml
    S_TITLE, S_SUB, S_LABEL = bcw.S_TITLE, bcw.S_SUB, bcw.S_LABEL
    S_CUR, S_HEAD, S_BODY, S_BDCUR = bcw.S_CUR, bcw.S_HEAD, bcw.S_BODY, bcw.S_BDCUR
    S_PCT, S_PCT_TOTAL, S_NOTE = bcw.S_PCT, bcw.S_PCT_TOTAL, bcw.S_NOTE

    rows: list[str] = []
    rows.append(row_xml(1, [c_str("A1", S_TITLE, "Total summary")], 26))
    rows.append(row_xml(2, [c_str("A2", S_SUB, "Adds the category summaries into one annual total. Food is a single variable line, not itemised.")], 30))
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
        ("Food (variable)", None, "Single line; not itemised"),
    ]
    for r, (label, formula, note) in enumerate(cats, start=5):
        cells = [c_str(f"A{r}", S_BODY, label)]
        if formula:
            cells.append(c_formula(f"B{r}", S_BDCUR, formula.lstrip("=")))
        else:
            cells.append(c_num(f"B{r}", S_BDCUR, 2000))
        cells.extend([
            c_formula(f"C{r}", S_PCT, f"IFERROR(B{r}/$B$9,0)"),
            c_str(f"D{r}", S_BODY, note),
        ])
        rows.append(row_xml(r, cells, 24))
    rows.append(row_xml(9, [
        c_str("A9", S_LABEL, "Total"),
        c_formula("B9", S_CUR, "SUM(B5:B8)"),
        c_formula("C9", S_PCT_TOTAL, "IFERROR(B9/$B$9,0)"),
        c_str("D9", S_LABEL, ""),
    ], 22))
    rows.append(row_xml(11, [
        c_str("A11", S_LABEL, "Total annual"),
        c_formula("B11", S_CUR, "B9"),
        c_str("C11", S_LABEL, "Monthly"),
        c_formula("D11", S_CUR, 'IFERROR(B9/12,"")'),
        c_str("E11", S_LABEL, "One-off needs"),
        c_formula("F11", S_CUR, "'Wardrobe summary'!F4"),
    ], 20))
    rows.append(row_xml(13, [c_str("A13", S_HEAD, "Combined major categories")], 22))
    rows.append(row_xml(14, [
        c_str("A14", S_HEAD, "Major category"),
        c_str("B14", S_HEAD, "Consumables"),
        c_str("C14", S_HEAD, "Wardrobe"),
        c_str("D14", S_HEAD, "Appliances"),
        c_str("E14", S_HEAD, "Total"),
        c_str("F14", S_HEAD, "Share"),
    ], 30))
    majors = ["Grocery", "Appliance", "Clothes", "Upkeep", "Home & household", "Kitchen & dining", "Tech & digital"]
    for r, major in enumerate(majors, start=15):
        rows.append(row_xml(r, [
            c_str(f"A{r}", S_BODY, major),
            c_formula(f"B{r}", S_BDCUR, f"SUMIFS(Consumables!$J$3:$J$997,Consumables!$D$3:$D$997,$A{r})"),
            c_formula(f"C{r}", S_BDCUR, f'SUMIFS(Wardrobe!$J$8:$J$34,Wardrobe!$D$8:$D$34,$A{r},Wardrobe!$O$8:$O$34,"<>Replace",Wardrobe!$O$8:$O$34,"<>Idea")'),
            c_formula(f"D{r}", S_BDCUR, f"SUMIFS('Appliances & furniture'!$J$8:$J$21,'Appliances & furniture'!$D$8:$D$21,$A{r})"),
            c_formula(f"E{r}", S_BDCUR, f"B{r}+C{r}+D{r}"),
            c_formula(f"F{r}", S_PCT, f"IFERROR(E{r}/$E$23,0)"),
        ], 22))
    rows.append(row_xml(22, [
        c_str("A22", S_BODY, "Food (variable)"),
        c_num("B22", S_BDCUR, 0),
        c_num("C22", S_BDCUR, 0),
        c_num("D22", S_BDCUR, 0),
        c_formula("E22", S_BDCUR, "B8"),
        c_formula("F22", S_PCT, "IFERROR(E22/$E$23,0)"),
    ], 22))
    rows.append(row_xml(23, [
        c_str("A23", S_LABEL, "Total"),
        c_formula("B23", S_CUR, "SUM(B15:B22)"),
        c_formula("C23", S_CUR, "SUM(C15:C22)"),
        c_formula("D23", S_CUR, "SUM(D15:D22)"),
        c_formula("E23", S_CUR, "SUM(E15:E22)"),
        c_formula("F23", S_PCT_TOTAL, "IFERROR(E23/$E$23,0)"),
    ], 22))
    rows.append(row_xml(25, [c_str("A25", S_NOTE, "Category totals come from the category summaries. Food is a single A$2,000/year line and is not itemised; the combined table includes it only as a total.")], 32))
    return sheet_xml(rows, ["A1:F1", "A2:F2", "A13:F13", "A25:F25"], [24, 18, 16, 16, 16, 10], "A1:F25")


def main() -> None:
    with zipfile.ZipFile(SRC, "r") as zin:
        entries = {n: zin.read(n) for n in zin.namelist()}
    entries["xl/worksheets/sheet4.xml"] = build().encode("utf-8")
    with zipfile.ZipFile(TMP, "w", zipfile.ZIP_DEFLATED) as zout:
        for n, d in entries.items():
            zout.writestr(n, d)
    os.replace(TMP, SRC)
    print(f"Wrote {SRC}")


if __name__ == "__main__":
    main()
