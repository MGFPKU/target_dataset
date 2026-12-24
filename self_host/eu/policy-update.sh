#!/usr/bin/env bash
# EU mirror policy tracker auto-update: pull app repo; check private dataset
# repo data/ commits via GitHub API; restart on change.
set -u
BASE=/opt/climate-tracker
LOG=/var/log/climate-tracker-update.log
CHANGED=0
source "$BASE/policy.env" 2>/dev/null || true

cd "$BASE/Policytracker_shiny" || { echo "[$(date -Is)] MISSING Policytracker_shiny" >> "$LOG"; exit 1; }
git fetch origin main -q
LOCAL=$(git rev-parse HEAD)
REMOTE=$(git rev-parse origin/main)
if [ "$LOCAL" != "$REMOTE" ]; then
  if ! git pull --ff-only origin main -q 2>/dev/null; then
    git reset --hard "$REMOTE"
  fi
  echo "[$(date -Is)] Policytracker_shiny updated $LOCAL -> $REMOTE" >> "$LOG"
  CHANGED=1
fi

if [ -n "${GITHUB_TOKEN:-}" ]; then
  SHA=$(curl -s -m 20 -H "Authorization: Bearer $GITHUB_TOKEN" \
    "https://api.github.com/repos/MGFPKU/Policytracker_dataset_scraping/commits?path=data&per_page=1" \
    | grep -o '"sha": *"[^"]*"' | head -1 | cut -d'"' -f4)
  if [ -n "$SHA" ] && [ "$SHA" != "$(cat "$BASE/.policy_data_sha" 2>/dev/null)" ]; then
    echo "$SHA" > "$BASE/.policy_data_sha"
    echo "[$(date -Is)] dataset data changed -> $SHA" >> "$LOG"
    CHANGED=1
  fi
fi

if [ "$CHANGED" = "1" ]; then
  systemctl restart policy-cn policy-en
  echo "[$(date -Is)] policy services restarted" >> "$LOG"
fi
