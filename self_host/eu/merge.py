# -*- coding: utf-8 -*-
"""Merge eu_raw.json (EU mirror stats) into webstats_raw.json (mainland).
Runs on the mainland VPS in webstats_update.sh between agg and build."""
import json
import os

raw = json.load(open("webstats_raw.json", encoding="utf-8"))
if not os.path.exists("eu_raw.json"):
    print("no eu_raw.json, mainland only")
    raise SystemExit(0)

eu = json.load(open("eu_raw.json", encoding="utf-8"))
for svc, days in eu.items():
    if svc not in raw:
        raw[svc] = {}
    for day, v in days.items():
        if day not in raw[svc]:
            raw[svc][day] = {"root": 0, "cn": 0, "en": 0, "def": 0,
                             "downloads": []}
        t = raw[svc][day]
        for k in ("root", "cn", "en", "def"):
            t[k] += v.get(k, 0)
        t["downloads"].extend(v.get("downloads", []))
json.dump(raw, open("webstats_raw.json", "w", encoding="utf-8"),
          ensure_ascii=False)
print("merged eu_raw.json into webstats_raw.json")
