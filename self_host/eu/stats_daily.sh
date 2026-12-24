#!/bin/bash
# EU daily stats push to mainland VPS (cron 30 23 * * *, CST = 15:30 UTC).
# Mainland weekly webstats build (Mon 00:12 CST) picks up eu_raw.json.
set -u
DIR=/opt/climate-tracker/webstats
IP=$(curl -s -m 5 http://metadata.tencentyun.com/latest/meta-data/public-ipv4 2>/dev/null)
[ -z "$IP" ] && IP=$(hostname -I | awk '{print $1}')
python3 "$DIR/agg.py" "$IP" > "$DIR/eu_raw.json" || exit 1
scp -q -i /root/.ssh/id_eu -o StrictHostKeyChecking=accept-new \
  "$DIR/eu_raw.json" ubuntu@49.233.18.82:/tmp/eu_raw.json \
  && ssh -q -i /root/.ssh/id_eu ubuntu@49.233.18.82 \
  "sudo install -o root -g root -m 644 /tmp/eu_raw.json /opt/climate-tracker/webstats/eu_raw.json && rm -f /tmp/eu_raw.json"
