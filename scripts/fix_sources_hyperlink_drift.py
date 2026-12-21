# -*- coding: utf-8 -*-
"""Fix Sources-sheet hyperlink drift by rebuilding links from displayed values.

History: repeated openpyxl insert_rows edits moved cell values but left
hyperlink refs behind, so 440/515 links pointed at another row's URL. The
displayed value is authoritative (each row's URL matches its source ID/year),
so the fix is simple: every N-column cell holding an http(s) URL gets a
hyperlink to its own value; all stale/orphan/duplicate-position links are
dropped. Duplicate URLs across rows (e.g. CN/EN versions of one document)
each keep their own link.
"""
import re
import shutil
import sys
from pathlib import Path

import openpyxl
from openpyxl.worksheet.hyperlink import Hyperlink

sys.stdout.reconfigure(encoding="utf-8")

BASE = Path(__file__).resolve().parent.parent
TAG = "pre_hyperdriftfix"
URL_RE = re.compile(r"^https?://", re.I)


def fix(path, sheet):
    bak = path.with_name(path.stem + f".{TAG}.bak.xlsx")
    if not bak.exists():
        shutil.copy(path, bak)

    wb = openpyxl.load_workbook(path)
    ws = wb[sheet]

    old_links = sum(1 for c in ws._cells.values() if c.hyperlink)
    matched_before = sum(
        1 for c in ws._cells.values()
        if c.hyperlink and str(c.value).strip() == str(c.hyperlink.target).strip())

    for c in ws._cells.values():
        c.hyperlink = None
    ws._hyperlinks = []

    created, non_url = 0, []
    for r in range(1, ws.max_row + 1):
        cell = ws.cell(row=r, column=14)
        v = cell.value
        if isinstance(v, str) and URL_RE.match(v.strip()):
            cell.hyperlink = Hyperlink(ref=cell.coordinate, target=v.strip())
            created += 1
        elif v is not None and str(v).strip():
            non_url.append((r, v))

    wb.save(path)

    wb2 = openpyxl.load_workbook(path)
    ws2 = wb2[sheet]
    total = mismatches = 0
    for c in ws2._cells.values():
        if c.hyperlink:
            total += 1
            if str(c.value).strip() != str(c.hyperlink.target).strip():
                mismatches += 1
                print(f"  STILL MISMATCHED {c.coordinate}: {c.value!r} vs {c.hyperlink.target!r}")

    print(f"{path.name} [{sheet}]: links {old_links} (matched {matched_before}) "
          f"-> {total}, mismatches {mismatches}")
    if non_url:
        print(f"  non-URL col-14 values left unlinked ({len(non_url)}):")
        for r, v in non_url[:20]:
            print(f"    row {r}: {str(v)[:60]!r}")
    assert mismatches == 0, "verification failed"


def main():
    for name, sheet in [("China_Climate_Target_Tracker_cn.xlsx", "来源"),
                        ("China_Climate_Target_Tracker_en.xlsx", "Sources")]:
        fix(BASE / name, sheet)


if __name__ == "__main__":
    main()
