# -*- coding: utf-8 -*-
"""Repair Sources-sheet value/hyperlink pairing after insert_rows.

openpyxl's insert_rows does not move cell hyperlinks, so rows below the
insertion point (234) ended up with values shifted but hyperlinks stuck at
their old positions. Rebuild those rows from the pre-edit backup, keeping
value + hyperlink + style aligned, then write the GO2106 row.
"""
import sys
from copy import copy
from pathlib import Path

import openpyxl

sys.stdout.reconfigure(encoding="utf-8")

BASE = Path(__file__).resolve().parent.parent
TAG = "pre_go2106add"

CN_SRC_ROW = ("GO2106", 2021, "2021年能源工作指导意见", "Guiding Opinions on Energy-Related Work in 2021",
              "国家能源局", "指导意见", "经济规划（含气候）", "B.1", "2021", "含目标", "DOCX", "中文",
              "https://www.nea.gov.cn/2021-04/22/c_139898478.htm")
EN_SRC_ROW = ("GO2106", 2021, "2021年能源工作指导意见", "Guiding Opinions on Energy-Related Work in 2021",
              "National Energy Administration", "指导意见", "Economy planning incl. climate", "B.1", "2021",
              "TAR", "DOCX", "CN", "https://www.nea.gov.cn/2021-04/22/c_139898478.htm")

INS_AT = 234  # row where GO2106 was inserted (before old GO2107)


def copy_style(src_cell, dst_cell):
    dst_cell.font = copy(src_cell.font)
    dst_cell.border = copy(src_cell.border)
    if src_cell.fill is not None and src_cell.fill.patternType:
        dst_cell.fill = copy(src_cell.fill)
    dst_cell.alignment = copy(src_cell.alignment)
    dst_cell.number_format = src_cell.number_format


def repair(name, sheet, src_row, go2203_mark):
    new_path = BASE / name
    bak_path = BASE / name.replace(".xlsx", f".{TAG}.bak.xlsx")
    wb = openpyxl.load_workbook(new_path)
    bak = openpyxl.load_workbook(bak_path)
    ws, bws = wb[sheet], bak[sheet]

    for cell in list(ws._cells.values()):
        cell.hyperlink = None
    ws._hyperlinks = []

    max_c = max(bws.max_column, 15)
    for r in range(1, bws.max_row + 1):
        tr = r + 1 if r >= INS_AT else r
        for c in range(1, max_c + 1):
            sc, dc = bws.cell(row=r, column=c), ws.cell(row=tr, column=c)
            dc.value = sc.value
            copy_style(sc, dc)
            dc.hyperlink = copy(sc.hyperlink) if sc.hyperlink else None
        if bws.cell(row=r, column=2).value == "GO2203":
            ws.cell(row=tr, column=11).value = go2203_mark
        ws.row_dimensions[tr].height = bws.row_dimensions[r].height

    for c, val in enumerate(src_row, start=2):
        cell = ws.cell(row=INS_AT, column=c)
        copy_style(ws.cell(row=INS_AT - 1, column=c), cell)
        cell.value = val
        if c == 14:
            cell.hyperlink = openpyxl.worksheet.hyperlink.Hyperlink(ref=cell.coordinate, target=val)

    wb.save(new_path)
    print(f"{name}: sources repaired")


def main():
    repair("China_Climate_Target_Tracker_cn.xlsx", "来源", CN_SRC_ROW, "含目标")
    repair("China_Climate_Target_Tracker_en.xlsx", "Sources", EN_SRC_ROW, "TAR")


if __name__ == "__main__":
    main()
