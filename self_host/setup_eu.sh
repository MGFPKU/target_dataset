#!/usr/bin/env bash
# EU mirror (Tencent lighthouse Frankfurt) one-shot init. Ubuntu 22.04, root.
# Serves overseas visitors directly (no Cloudflare tunnel): nginx + copied
# acme.sh wildcard cert. GitHub/PyPI accessed directly (no CN mirrors).
#
# Prereqs before running:
#   - /root/.acme.sh copied from mainland VPS (carries LE account + wildcard
#     cert + Tencent DNS API creds for renewal)
#   - /opt/climate-tracker/policy.env copied from mainland (GITHUB_TOKEN)
#
# Run: sudo bash /opt/climate-tracker/target_dataset/self_host/setup_eu.sh
set -euo pipefail

BASE=/opt/climate-tracker
SELF="$(cd "$(dirname "$0")" && pwd)"

echo "== 1/9 时区统一为 CST（统计日切与主站一致）"
timedatectl set-timezone Asia/Shanghai

echo "== 2/9 基础依赖"
apt-get update -qq
apt-get install -y -qq git curl ca-certificates nginx

echo "== 3/9 uv"
if [ ! -x /usr/local/bin/uv ]; then
  curl -fsSL --connect-timeout 15 https://astral.sh/uv/install.sh | env UV_INSTALL_DIR=/usr/local/bin sh
fi
uv --version

echo "== 4/9 tracker 用户 + 五个仓库（GitHub 直连）"
id tracker >/dev/null 2>&1 || useradd -m -s /bin/bash tracker
mkdir -p "$BASE"
chown tracker:tracker "$BASE"
for repo in target_dataset target_table target_visualization target_goals Policytracker_shiny; do
  if [ ! -d "$BASE/$repo/.git" ]; then
    git clone -q "https://github.com/MGFPKU/$repo.git" "$BASE/$repo"
  fi
  chown -R tracker:tracker "$BASE/$repo"
  git config --global --get-all safe.directory | grep -qx "$BASE/$repo" \
    || git config --global --add safe.directory "$BASE/$repo"
done

echo "== 5/9 预构建 uv 环境"
for app in target_table target_visualization target_goals Policytracker_shiny; do
  sudo -u tracker sh -c "cd $BASE/$app && uv sync -q"
done

echo "== 6/9 systemd 服务"
install -m 644 "$SELF/eu/climate-table.service" "$SELF/eu/climate-viz.service" \
  "$SELF/eu/climate-goals.service" "$SELF/eu/policy-cn.service" \
  "$SELF/eu/policy-en.service" /etc/systemd/system/
if [ -f "$BASE/policy.env" ]; then
  chown root:root "$BASE/policy.env" && chmod 600 "$BASE/policy.env"
else
  echo "WARN: $BASE/policy.env 缺失，policy 两个 app 无法启动；从主 VPS 拷贝后重启:"
  echo "  systemctl restart policy-cn policy-en"
fi
systemctl daemon-reload
systemctl enable --now climate-table climate-viz climate-goals policy-cn policy-en

echo "== 7/9 nginx"
install -m 644 "$SELF/nginx/climate.conf" /etc/nginx/sites-available/climate
install -m 644 "$SELF/nginx/policy.conf" /etc/nginx/sites-available/policy
ln -sf ../sites-available/climate /etc/nginx/sites-enabled/climate
ln -sf ../sites-available/policy /etc/nginx/sites-enabled/policy
rm -f /etc/nginx/sites-enabled/default
if [ ! -f /etc/nginx/certs/mgflab_fullchain.crt ]; then
  echo "WARN: /etc/nginx/certs 缺失，nginx 无法启动。安装证书:"
  echo "  /root/.acme.sh/acme.sh --install-cert -d '*.mgflab.org.cn' --ecc \\"
  echo "    --fullchain-file /etc/nginx/certs/mgflab_fullchain.crt \\"
  echo "    --key-file /etc/nginx/certs/mgflab.key \\"
  echo "    --reloadcmd 'systemctl reload nginx'"
fi
systemctl enable --now nginx

echo "== 8/9 自动更新 cron（5 分钟 git pull + 变更重启）"
install -m 755 "$SELF/eu/climate-update.sh" /usr/local/bin/climate-update.sh
install -m 755 "$SELF/eu/policy-update.sh" /usr/local/bin/policy-update.sh
( crontab -l 2>/dev/null | grep -v -E 'climate-update|policy-update' || true
  echo '*/5 * * * * flock -xn /tmp/climate-update.lock -c "/usr/local/bin/climate-update.sh >> /var/log/climate-tracker-update.log 2>&1"'
  echo '*/5 * * * * flock -xn /tmp/policy-update.lock -c "/usr/local/bin/policy-update.sh >> /var/log/climate-tracker-update.log 2>&1"'
) | crontab -

echo "== 9/9 统计：每天 23:30 CST 聚合并推送到主 VPS"
mkdir -p "$BASE/webstats"
install -m 644 "$SELF/eu/agg.py" "$BASE/webstats/agg.py"
install -m 755 "$SELF/eu/stats_daily.sh" "$BASE/webstats/stats_daily.sh"
( crontab -l 2>/dev/null | grep -v stats_daily.sh || true
  echo '30 23 * * * /opt/climate-tracker/webstats/stats_daily.sh >> /var/log/climate-tracker-update.log 2>&1'
) | crontab -

echo
echo "完成。状态检查: systemctl status climate-table climate-viz climate-goals policy-cn policy-en nginx"
echo "本地验证: curl http://127.0.0.1:8001/?lang=cn http://127.0.0.1:8002/?lang=cn http://127.0.0.1:8003/?lang=CN"
echo "后续步骤: 1) acme.sh --install-cert 装证书  2) 主 VPS 装 merge.py  3) DNSPod 境外线路切 A 记录"
