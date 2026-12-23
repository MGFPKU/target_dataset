# -*- coding: utf-8 -*-
"""Move the three N2O targets from Pollution to GHG Emissions (CN+EN).

N2O is a greenhouse gas; per the sheet definitions these targets belong in
the GHG Emissions sheet. Also fixes the gas name on the HL0801 row, whose
metric and quote said nitrogen oxides/NO2 although the source (2008 annual
report) says nitrous oxide N2O.

Rows moved (Pollution): 43 (HL0801, 2008), 45 (HL1902, farmland peaking),
46 (HL1902, industrial 2010). Inserted into GHG Emissions after r128
(HL1902 HFC-23 row), ordered by announcement year.
"""
import sys
from copy import copy
from pathlib import Path

import openpyxl

sys.stdout.reconfigure(encoding="utf-8")

BASE = Path(__file__).resolve().parent.parent

# file, source sheet, target sheet, H value, L value
FILES = [
    ("China_Climate_Target_Tracker_cn.xlsx", "污染", "温室气体排放", "碳减排", "温室气体排放"),
    ("China_Climate_Target_Tracker_en.xlsx", "Pollution", "GHG Emissions", "Carbon reduction", "GHG Emissions"),
]

SRC_ROWS = [43, 45, 46]
INS_AT = 129  # insert before this row in target sheet (i.e. after r128)

# (row, column, old, new) gas-name fixes for the HL0801 row (r43)
CN_FIXES = [(43, 2, "氮氧化物（NOₓ）工业排放", "氧化亚氮（N₂O）工业排放"),
            (43, 10, "二氧化氮（NO₂）", "氧化亚氮（N₂O）")]
EN_FIXES = [(43, 2, "nitrogen oxides (NOₓ) industrial emissions", "nitrous oxide (N₂O) industrial emissions"),
            (43, 10, "NO2", "N₂O")]


def capture_row(ws, r, max_c):
    cells = {}
    for c in range(1, max_c + 1):
        src = ws.cell(row=r, column=c)
        cells[c] = {
            "value": src.value,
            "font": copy(src.font),
            "border": copy(src.border),
            "fill": copy(src.fill),
            "alignment": copy(src.alignment),
            "number_format": src.number_format,
        }
    return cells, ws.row_dimensions[r].height


def write_row(ws, r, cells, height):
    for c, spec in cells.items():
        dst = ws.cell(row=r, column=c)
        dst.value = spec["value"]
        dst.font = spec["font"]
        dst.border = spec["border"]
        dst.fill = spec["fill"]
        dst.alignment = spec["alignment"]
        dst.number_format = spec["number_format"]
    if height is not None:
        ws.row_dimensions[r].height = height


def process(fn, sh_src, sh_dst, h_val, l_val, fixes):
    path = BASE / fn
    wb = openpyxl.load_workbook(path)
    src_ws, dst_ws = wb[sh_src], wb[sh_dst]

    max_c = max(src_ws.max_column, dst_ws.max_column, 12)

    # sanity checks
    assert src_ws.cell(row=43, column=11).value == "HL0801.pdf", src_ws.cell(row=43, column=11).value
    assert src_ws.cell(row=45, column=11).value == "HL1902.pdf", src_ws.cell(row=45, column=11).value
    assert src_ws.cell(row=46, column=11).value == "HL1902.pdf", src_ws.cell(row=46, column=11).value
    assert dst_ws.cell(row=128, column=2).value and "HFC-23" in str(dst_ws.cell(row=128, column=2).value), \
        dst_ws.cell(row=128, column=2).value

    # capture + fix
    captured = []
    for r in SRC_ROWS:
        cells, height = capture_row(src_ws, r, max_c)
        for (fr, fc, old, new) in fixes:
            if fr == r and cells[fc]["value"] is not None:
                assert old in str(cells[fc]["value"]), f"{fn} r{fr} c{fc}: {cells[fc]['value']!r}"
                cells[fc]["value"] = str(cells[fc]["value"]).replace(old, new)
        cells[8]["value"] = h_val   # H 目标类别
        cells[12]["value"] = l_val  # L 主题标签
        captured.append((cells, height))

    # insert into target sheet (order: 2008 row first, then the two 2019 rows)
    dst_ws.insert_rows(INS_AT, 3)
    for i, (cells, height) in enumerate(captured):
        write_row(dst_ws, INS_AT + i, cells, height)

    # delete from source sheet bottom-up
    for r in reversed(SRC_ROWS):
        src_ws.delete_rows(r)

    wb.save(path)
    print(f"{fn}: moved 3 rows {sh_src} -> {sh_dst}; "
          f"{sh_src} max_row={src_ws.max_row}, {sh_dst} max_row={dst_ws.max_row}")


def main():
    for fn, sh_src, sh_dst, h_val, l_val in FILES:
        fixes = CN_FIXES if fn.endswith("cn.xlsx") else EN_FIXES
        process(fn, sh_src, sh_dst, h_val, l_val, fixes)


if __name__ == "__main__":
    main()
