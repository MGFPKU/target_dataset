# -*- coding: utf-8 -*-
"""One-off: add targets from 2021 (GO2106) & 2022 (GO2203) Energy Work Guidance.

CN rows follow the policy original text verbatim; EN rows are translations
reusing existing dataset terminology. Backs up both workbooks first.
"""
import datetime
import re
import shutil
import sys
from copy import copy
from pathlib import Path

sys.stdout.reconfigure(encoding="utf-8")

import openpyxl

BASE = Path(__file__).resolve().parent.parent
CN = BASE / "China_Climate_Target_Tracker_cn.xlsx"
EN = BASE / "China_Climate_Target_Tracker_en.xlsx"
TAG = "pre_go2106add"

# (year, metric, direction, magnitude, baseline, target_year, count, category,
#  accountability, sentence, document, topic, subtopic)
CN_ROWS = {
    "A": (2021, "煤炭占一次能源消费比重", "下降到", "56%以下", None, 2021, "新目标", "化石能源", "全社会经济",
          "煤炭消费比重下降到56%以下", "GO2106.docx", "能源|电力", "能源消费"),
    "B": (2021, "电能占终端能源消费比重", "力争达到", "28%左右", None, 2021, "新目标", "电气化", "全社会经济",
          "电能占终端能源消费比重力争达到28%左右", "GO2106.docx", "能源|电力", "能源消费"),
    "C": (2021, "非化石能源发电装机容量", "力争达到", "11亿千瓦左右", None, 2021, "新目标", "非化石能源", "全社会经济",
          "非化石能源发电装机力争达到11亿千瓦左右", "GO2106.docx", "能源|电力", "电力供应"),
    "D": (2021, "跨区输电通道平均利用小时数", "提升至", "4100小时左右", None, 2021, "新目标", "非化石能源", "不明确",
          "跨区输电通道平均利用小时数提升至4100小时左右", "GO2106.docx", "能源|电力", "电力传输/能源运输"),
    "E": (2021, "新增电能替代电量", "新增", "2000亿千瓦时左右", None, 2021, "新目标", "电气化", "不明确",
          "新增电能替代电量2000亿千瓦时左右", "GO2106.docx", "能源|电力", "电力供应"),
    "F": (2021, "风电和光伏发电量占全社会用电量的比重", "达到", "11%左右", None, 2021, "新目标", "非化石能源", "全社会经济",
          "2021年风电、光伏发电量占全社会用电量的比重达到11%左右", "GO2106.docx", "能源|电力", "能源消费"),
    "G": (2022, "非化石能源占一次能源消费比重", "提高到", "17.3%左右", None, 2022, "新目标", "非化石能源", "全社会经济",
          "非化石能源占能源消费总量比重提高到17.3%左右", "GO2203.pdf", "能源|电力", "能源消费"),
    "H": (2022, "新增电能替代电量", "新增", "1800亿千瓦时左右", None, 2022, "新目标", "电气化", "不明确",
          "新增电能替代电量1800亿千瓦时左右", "GO2203.pdf", "能源|电力", "电力供应"),
    "I": (2022, "风电和光伏发电量占全社会用电量的比重", "达到", "12.2%左右", None, 2022, "新目标", "非化石能源", "全社会经济",
          "风电、光伏发电发电量占全社会用电量的比重达到12.2%左右", "GO2203.pdf", "能源|电力", "能源消费"),
}

EN_ROWS = {
    "A": (2021, "proportion of coal in primary energy consumption", "reduce to", "lower than 56%", None, 2021, "n",
          "Fossil energy", "whole economy",
          "The share of coal in primary energy consumption will be reduced to below 56%",
          "GO2106.docx", "Energy/Power", "Energy consumption"),
    "B": (2021, "proportion of electricity in terminal energy consumption", "strive to reach", "about 28%", None, 2021,
          "n", "Electrification", "whole economy",
          "The proportion of electricity in terminal energy consumption will strive to reach about 28%",
          "GO2106.docx", "Energy/Power", "Energy consumption"),
    "C": (2021, "non-fossil power generation capacity", "strive to reach", "about 1.1 billion kilowatts", None, 2021,
          "n", "Non-fossil energy", "whole economy",
          "Non-fossil power generation capacity will strive to reach about 1.1 billion kilowatts",
          "GO2106.docx", "Energy/Power", "Power supply"),
    "D": (2021, "average utilization hours of inter-regional transmission channels", "increase to",
          "about 4,100 hours", None, 2021, "n", "Non-fossil energy", "unclear",
          "The average utilization hours of inter-regional transmission channels will be increased to about 4,100 hours",
          "GO2106.docx", "Energy/Power", "Power transmission/Energy transportation"),
    "E": (2021, "newly added electric energy substitution", "add", "about 200 billion kWh", None, 2021, "n",
          "Electrification", "unclear",
          "The newly added electric energy substitution will be about 200 billion kWh",
          "GO2106.docx", "Energy/Power", "Power supply"),
    "F": (2021, "proportion of wind and solar power generation of total electricity consumption", "increase to",
          "about 11%", None, 2021, "n", "Non-fossil energy", "whole economy",
          "Wind and solar power generation will account for about 11% of total electricity consumption in 2021",
          "GO2106.docx", "Energy/Power", "Energy consumption"),
    "G": (2022, "proportion of non-fossil energy in primary energy consumption", "increase to", "about 17.3%", None,
          2022, "n", "Non-fossil energy", "whole economy",
          "The share of non-fossil energy in total energy consumption will be raised to about 17.3%",
          "GO2203.pdf", "Energy/Power", "Energy consumption"),
    "H": (2022, "newly added electric energy substitution", "add", "about 180 billion kWh", None, 2022, "n",
          "Electrification", "unclear",
          "The newly added electric energy substitution will be about 180 billion kWh",
          "GO2203.pdf", "Energy/Power", "Power supply"),
    "I": (2022, "proportion of wind and solar power generation of total electricity consumption", "increase to",
          "about 12.2%", None, 2022, "n", "Non-fossil energy", "whole economy",
          "Wind and solar power generation will account for about 12.2% of total electricity consumption",
          "GO2203.pdf", "Energy/Power", "Energy consumption"),
}

# insertion plan for Energy|Power sheets: (insert after this row, [row keys])
PLAN = [(456, ["F", "I"]), (434, ["C"]), (426, ["G"]), (372, ["D"]), (324, ["E", "H"]),
        (322, ["B"]), (273, ["A"])]

CN_SRC_ROW = ("GO2106", 2021, "2021年能源工作指导意见", "Guiding Opinions on Energy-Related Work in 2021",
              "国家能源局", "指导意见", "经济规划（含气候）", "B.1", "2021", "含目标", "DOCX", "中文",
              "https://www.nea.gov.cn/2021-04/22/c_139898478.htm")
EN_SRC_ROW = ("GO2106", 2021, "2021年能源工作指导意见", "Guiding Opinions on Energy-Related Work in 2021",
              "National Energy Administration", "指导意见", "Economy planning incl. climate", "B.1", "2021",
              "TAR", "DOCX", "CN", "https://www.nea.gov.cn/2021-04/22/c_139898478.htm")


def copy_style(src_cell, dst_cell):
    dst_cell.font = copy(src_cell.font)
    dst_cell.border = copy(src_cell.border)
    if src_cell.fill is not None and src_cell.fill.patternType:
        dst_cell.fill = copy(src_cell.fill)
    dst_cell.alignment = copy(src_cell.alignment)
    dst_cell.number_format = src_cell.number_format


def edit_workbook(path, rows, plan, src_row, src_update, sheet_name, src_sheet,
                  n_data_cols, n_src_cols, row_height, last_update_marks):
    wb = openpyxl.load_workbook(path)
    ws = wb[sheet_name]
    if any(ws.cell(row=r, column=11).value == "GO2106.docx" for r in range(1, ws.max_row + 1)):
        print(f"{path.name}: GO2106 rows already present, skipping")
        return

    for after_row, keys in sorted(plan, key=lambda x: -x[0]):
        ref = after_row
        ws.insert_rows(ref + 1, len(keys))
        for j, key in enumerate(keys):
            r = ref + 1 + j
            for c, val in enumerate(rows[key], start=1):
                cell = ws.cell(row=r, column=c)
                copy_style(ws.cell(row=ref, column=c), cell)
                cell.value = val
            ws.row_dimensions[r].height = row_height

    wss = wb[src_sheet]
    for r in range(1, wss.max_row + 1):
        if wss.cell(row=r, column=2).value == "GO2107":
            wss.insert_rows(r, 1)
            ref = r - 1
            for c, val in enumerate(src_row, start=2):
                cell = wss.cell(row=r, column=c)
                copy_style(wss.cell(row=ref, column=c), cell)
                cell.value = val
            break
    for r in range(1, wss.max_row + 1):
        if wss.cell(row=r, column=2).value == "GO2203":
            wss.cell(row=r, column=11).value = src_update
            break

    for r in range(1, ws.max_row + 1):
        for c in range(1, ws.max_column + 1):
            v = ws.cell(row=r, column=c).value
            if isinstance(v, datetime.datetime):
                ws.cell(row=r, column=c).value = datetime.datetime(2026, 12, 21)
            elif isinstance(v, str) and any(m in v for m in last_update_marks):
                ws.cell(row=r, column=c).value = re.sub(r"\d{4}-\d{2}-\d{2}", "2026-12-21", v)

    wb.save(path)
    print(f"{path.name}: saved")


def main():
    for p in (CN, EN):
        shutil.copy(p, p.with_name(p.stem + f".{TAG}.bak.xlsx"))
        print(f"backup: {p.stem}.{TAG}.bak.xlsx")

    edit_workbook(CN, CN_ROWS, PLAN, CN_SRC_ROW, "含目标", "能源|电力", "来源",
                  13, 14, 18, ["最后更新"])
    edit_workbook(EN, EN_ROWS, PLAN, EN_SRC_ROW, "TAR", "Energy|Power", "Sources",
                  13, 14, 18, ["Last updated", "最后更新"])


if __name__ == "__main__":
    main()
