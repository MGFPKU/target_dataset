# -*- coding: utf-8 -*-
"""EU mirror page-view / download aggregation (same logic as mainland agg.py).
SELF_IP comes from argv[1] (EU server public IP, health-check exclusion).
Server timezone must be Asia/Shanghai so day buckets match the mainland report."""
import datetime
import json
import re
import subprocess
import sys
from collections import defaultdict

SERVICES = ["climate-table", "climate-viz", "climate-goals"]
SINCE = "2026-11-10"
SELF_IP = sys.argv[1] if len(sys.argv) > 1 else ""

MONTHS = {"Jan": 1, "Feb": 2, "Mar": 3, "Apr": 4, "May": 5, "Jun": 6,
          "Jul": 7, "Aug": 8, "Sep": 9, "Oct": 10, "Nov": 11, "Dec": 12}

line_re = re.compile(r'^(\w{3})\s+(\d{1,2})\s+(\d{2}:\d{2}:\d{2})\s+(\S+)\s+(\S+?):\s+(.*)$')
req_re = re.compile(
    r'INFO:\s+([0-9a-fA-F.:]+):0\s+-\s+"(GET|HEAD|POST|WebSocket)\s+(\S+)\s+HTTP[^"]*"\s+(\d{3})')


def to_sec(t):
    h, m, s = t.split(":")
    return int(h) * 3600 + int(m) * 60 + int(s)


def assign_lang(pages, dl_t, dl_ip, dl_idx):
    dl_s = to_sec(dl_t)
    prior = [p for p in pages if p[1] == dl_ip and p[3] < dl_idx
             and 0 <= dl_s - to_sec(p[0]) <= 7200]
    if not prior:
        prior = [p for p in pages if p[1] == dl_ip and p[3] < dl_idx
                 and to_sec(p[0]) <= dl_s]
    if not prior:
        prior = [p for p in pages if p[1] == dl_ip]
    if not prior:
        return "unknown"
    return min(prior, key=lambda p: dl_s - to_sec(p[0]))[2]


now = datetime.datetime.now()
now_year, now_month = now.year, now.month

result = {}
for svc in SERVICES:
    out = subprocess.run(
        ["journalctl", "-u", svc, "--since", SINCE, "--no-pager"],
        capture_output=True, text=True,
    )
    days = defaultdict(lambda: {"root": 0, "cn": 0, "en": 0, "def": 0,
                                "pages": [], "downloads": []})
    line_no = 0
    for line in out.stdout.splitlines():
        line_no += 1
        m = line_re.match(line)
        if not m:
            continue
        mon, d, tm, _host, _proc, rest = m.groups()
        rm = req_re.match(rest)
        if not rm:
            continue
        ip, method, path, status = rm.groups()
        if ip in (SELF_IP, "127.0.0.1"):
            continue
        day = "%04d-%02d-%02d" % (now_year, MONTHS[mon], int(d))
        if method == "GET" and (path == "/" or path.startswith("/?")):
            days[day]["root"] += 1
            lm = re.search(r'lang=([a-zA-Z]+)', path)
            if lm:
                l = lm.group(1).lower()
                lang = l if l in ("cn", "en") else "cn"
                if lang == "cn":
                    days[day]["cn"] += 1
                else:
                    days[day]["en"] += 1
            else:
                lang = "cn"
                days[day]["def"] += 1
            days[day]["pages"].append((tm, ip, lang, line_no))
        elif method == "GET" and "/download/download_data" in path and status == "200":
            days[day]["downloads"].append({"t": tm, "ip": ip, "idx": line_no})

    clean = {}
    for day, v in sorted(days.items()):
        dmon = int(day[5:7])
        y = now_year if dmon <= now_month else now_year - 1
        nday = "%04d-%s" % (y, day[5:])
        dls = [{"t": e["t"], "ip": e["ip"],
                "lang": assign_lang(v["pages"], e["t"], e["ip"], e["idx"])}
               for e in v["downloads"]]
        clean[nday] = {"root": v["root"], "cn": v["cn"], "en": v["en"],
                       "def": v["def"], "downloads": dls}
    result[svc] = clean
    print(svc, "journal lines:", len(out.stdout.splitlines()), file=sys.stderr)

print(json.dumps(result))
