#!/usr/bin/env bash
# EU mirror auto-update: pull 4 climate repos, restart apps on change;
# then local health check (loopback, independent of DNS lines).
set -u
BASE=/opt/climate-tracker
CHANGED=0

for repo in target_dataset target_table target_visualization target_goals; do
  cd "$BASE/$repo" || { echo "[$(date -Is)] MISSING $repo" >> /var/log/climate-tracker-update.log; continue; }
  git fetch origin main -q
  LOCAL=$(git rev-parse HEAD)
  REMOTE=$(git rev-parse origin/main)
  if [ "$LOCAL" != "$REMOTE" ]; then
    if ! git pull --ff-only origin main -q 2>/dev/null; then
      git reset --hard "$REMOTE"
    fi
    echo "[$(date -Is)] $repo updated $LOCAL -> $REMOTE" >> /var/log/climate-tracker-update.log
    CHANGED=1
  fi
done

if [ "$CHANGED" = "1" ]; then
  systemctl restart climate-table climate-viz climate-goals
  echo "[$(date -Is)] services restarted" >> /var/log/climate-tracker-update.log
  exit 0
fi

if systemctl is-active --quiet nginx; then
  if ! curl -fsS -o /dev/null -m 15 http://127.0.0.1:8001/?lang=cn 2>/dev/null; then
    if systemctl is-active --quiet climate-table && systemctl is-active --quiet climate-viz && systemctl is-active --quiet climate-goals; then
      systemctl restart nginx
      echo "[$(date -Is)] app unresponsive (apps OK), nginx restarted" >> /var/log/climate-tracker-update.log
    else
      systemctl restart climate-table climate-viz climate-goals
      echo "[$(date -Is)] app unresponsive (app down), apps restarted" >> /var/log/climate-tracker-update.log
    fi
  fi
else
  systemctl restart nginx
  echo "[$(date -Is)] nginx not active, restarted" >> /var/log/climate-tracker-update.log
fi
