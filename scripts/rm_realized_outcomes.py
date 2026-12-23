# -*- coding: utf-8 -*-
"""Remove two realised-outcome entries (retrospective statistics, not targets).

Deletes:
- Buildings 建筑 row 66 (HL2404 green-building share 95% by 2023)
- Circular Economy 循环经济 row 86 (FYP1618 per-capita water -17.84% by 2015)
- Sources 来源 row 139 (FYP1618, no remaining entries)

openpyxl's delete_rows does not move cell hyperlinks, so Sources-sheet
hyperlinks below the deleted row are captured and re-applied shifted up.
Also updates the version 2.0 description on the 说明/README sheet.
"""
import sys
from copy import copy
from pathlib import Path

import openpyxl
from openpyxl.worksheet.hyperlink import Hyperlink

sys.stdout.reconfigure(encoding="utf-8")

BASE = Path(__file__).resolve().parent.parent

CN_V20_DESC = ("方法学正式化：气候相关性四条标准、判定规则（纳入/排除/待复核）"
               "及 22 条筛选示例写入 GitHub README；拒绝决策开始连同理由记录。"
               "另移除 2 条成果性条目（回顾性统计，非目标承诺）。")
EN_V20_DESC = ("Methodology formalised: explicit climate-relevance criteria, "
               "decision rules (include / exclude / flag for review) and 22 illustrative "
               "screening examples added to the GitHub README; rejected candidates are now "
               "logged with rationale. Also removed two realised-outcome entries "
               "(retrospective statistics, not target commitments).")

FILES = [
    ("China_Climate_Target_Tracker_cn.xlsx", "建筑", "循环经济", "来源", "说明", CN_V20_DESC),
    ("China_Climate_Target_Tracker_en.xlsx", "Buildings", "Circular Economy", "Sources", "README", EN_V20_DESC),
]

DEL_ROWS = {66, 86}          # data-sheet rows to delete
SRC_DEL_ROW = 139            # sources-sheet row to delete
V20_ROW = 76                 # version-history description row on 说明/README


def process(fn, sh_b, sh_c, sh_s, sh_readme, v20_desc):
    path = BASE / fn
    wb = openpyxl.load_workbook(path)

    ws_src = wb[sh_s]
    links_before = sum(1 for c in ws_src._cells.values() if c.hyperlink)
    captured = {}
    for cell in ws_src._cells.values():
        if cell.hyperlink:
            hl = cell.hyperlink
            captured[(cell.row, cell.column)] = (hl.target, hl.location, hl.display, hl.tooltip)

    # verify the rows we are about to delete before touching anything
    b66 = wb[sh_b].cell(row=66, column=11).value
    c86 = wb[sh_c].cell(row=86, column=11).value
    s139 = ws_src.cell(row=SRC_DEL_ROW, column=2).value
    assert b66 == "HL2404.pdf", f"{fn} 建筑/66 unexpected: {b66!r}"
    assert c86 == "FYP1618.htm", f"{fn} 循环/86 unexpected: {c86!r}"
    assert s139 == "FYP1618", f"{fn} 来源/139 unexpected: {s139!r}"
    print(f"{fn}: hyperlinks before={links_before}, rows verified")

    wb[sh_b].delete_rows(66)
    wb[sh_c].delete_rows(86)
    ws_src.delete_rows(SRC_DEL_ROW)

    # re-apply sources hyperlinks shifted up by one below the deleted row
    for cell in list(ws_src._cells.values()):
        cell.hyperlink = None
    ws_src._hyperlinks = []
    reapplied = 0
    for (r, c), (target, loc, disp, tip) in captured.items():
        if r == SRC_DEL_ROW:
            continue
        nr = r - 1 if r > SRC_DEL_ROW else r
        cell = ws_src.cell(row=nr, column=c)
        cell.hyperlink = Hyperlink(ref=cell.coordinate, target=target,
                                   location=loc, display=disp, tooltip=tip)
        reapplied += 1

    # version-history text
    wb[sh_readme].cell(row=V20_ROW, column=3).value = v20_desc

    wb.save(path)
    links_after = sum(1 for c in ws_src._cells.values() if c.hyperlink)
    print(f"{fn}: hyperlinks after={links_after}, reapplied={reapplied}, saved")


def main():
    for args in FILES:
        process(*args)


if __name__ == "__main__":
    main()
