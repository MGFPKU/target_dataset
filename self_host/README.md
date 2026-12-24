# 中国气候目标追踪器 — 自托管部署（替代 Posit Connect Cloud）

三个 Shiny 网页 app（target_table 数据表格、target_visualization 可视化、target_goals 重点气候目标）脱离 Posit Connect Cloud，
部署到国内轻量 VPS。**2026-11-22 起（ICP 备案后）为分线路直连**：境内 DNS 默认线路直连 VPS nginx，境外走 Cloudflare Tunnel（见第六节）。

更新链路：本地推送 GitHub → VPS 每 5 分钟 `git pull` 四个仓库 → 有变更自动重启 app。
数据集（xlsx）在 target_dataset 仓库内，table/viz 以 LOCAL_DATA 模式直接读本地文件（goals 数据硬编码在源码中），不依赖 GitHub API。

## 一、VPS 选购清单

| 项 | 推荐 | 说明 |
|---|---|---|
| 厂商 | 腾讯云轻量应用服务器 或 阿里云轻量 | 二选一即可 |
| 配置 | **2 核 4G**（两个 app 在 Posit 上各配 4G 属严重超配，数据集仅 ~300KB） | 2C2G 也能跑，4G 更从容 |
| 地域 | 上海 / 广州 | 国内访问最优 |
| 镜像 | Ubuntu 22.04 或 24.04 LTS | 系统镜像直接选 |
| 磁盘 | 60GB SSD 默认即可 | 仓库总量 < 100MB |
| 带宽 | 4-5 Mbps 峰值即可 | 页面数据量很小 |
| 价格 | 新用户优惠约 ¥50-70/月（标准价 ¥100-112/月，包年更便宜） | 对比 Posit Enhanced $59/月 |
| 安全组 | **无需开放任何入站端口**（Tunnel 为出站连接） | 保持默认 |

域名（必需，用于 Tunnel 的 HTTPS 域名）：

- 已有域名 → 加入 Cloudflare（免费账号即可，NS 托管到 Cloudflare）
- 没有域名 → 腾讯云/阿里云注册 .com（~¥60-80/年，需实名认证），再托管到 Cloudflare
- Cloudflare 免费计划完全够用；**无需 ICP 备案**（访客经 Cloudflare 边缘访问）

## 二、部署步骤（约 15 分钟）

1. **Cloudflare 控制台建隧道**：
   登录 dash.cloudflare.com → Zero Trust → Networks → Tunnels → Create a tunnel
   （类型选 Cloudflared）→ 复制 **token** → 暂不配置 public hostname 也可以，稍后补。

2. **VPS 上运行初始化脚本**：
   ```bash
   git clone https://github.com/MGFPKU/target_dataset.git /tmp/td   # 若 github 直连慢：git clone https://ghfast.top/https://github.com/MGFPKU/target_dataset.git /tmp/td
   sudo bash /tmp/td/self_host/setup_vps.sh <TUNNEL_TOKEN>
   ```

3. **配置域名路由**（Zero Trust 控制台 → 你的隧道 → Public Hostname）：
   - `table.<你的域名>` → `http://localhost:8001`
   - `viz.<你的域名>` → `http://localhost:8002`
   - `goals.<你的域名>` → `http://localhost:8003`
   （保存后 Cloudflare 自动建 DNS 记录，1-2 分钟生效）

4. **验证**：
   ```bash
   curl http://127.0.0.1:8001/?lang=cn   # 200 即本地服务正常
   curl http://127.0.0.1:8002/?lang=en
   curl http://127.0.0.1:8003/?lang=CN
   ```
   然后浏览器访问 `https://table.<你的域名>/?lang=cn`、`https://viz.<你的域名>/` 和 `https://goals.<你的域名>/`。

## 三、日常更新流程（与以前相同，但更简单）

数据集或 app 代码更新后照常推送 GitHub，**不再需要 publish_and_sync.py**：
VPS 每 5 分钟自动拉取并重启（日志 `/var/log/climate-tracker-update.log`）。
想立即生效可在 VPS 上手动执行 `sudo /usr/local/bin/climate-update.sh`。

GitHub release 资产上传（`gh release upload 6 ... --clobber`）可保留作为开放数据分发渠道，
但发布脚本中 Posit 重部署/API 验证部分（第 3-5 步）不再需要。

## 四、运维速查

```bash
systemctl status climate-table climate-viz cloudflared   # 状态
systemctl restart climate-table                          # 手动重启
journalctl -u climate-table -n 50                        # app 日志
tail -f /var/log/climate-tracker-update.log              # 更新日志
```

- GitHub 直连不稳时，clone/pull 已默认走 `https://gh-proxy.com/` 镜像（origin 即镜像地址）；镜像失效时可临时换 `https://ghfast.top/` 或直连
- PyPI 依赖经清华镜像（已在 systemd 单元配置 UV_DEFAULT_INDEX），下载慢可换 `https://mirrors.aliyun.com/pypi/simple`
- 国内访客经 Cloudflare 海外边缘（100-300ms，可用）。若以后要求国内毫秒级访问，可加备案后增加境内直连线路（见下）

## 五、已知取舍

- ~~**国内访问速度**：Cloudflare 免费版无中国边缘节点，国内访客走海外边缘，速度一般但稳定可用。~~
  **已解决（2026-11-22）**：ICP 备案后启用分线路直连，境内毫秒级直达 VPS（见第六节）。境外仍走 Cloudflare。
- ~~**境外访问不稳定**：欧洲用户经 Cloudflare 边缘→隧道→北京 VPS，跨境链路拥塞导致 app 经常加载不出来。~~
  **已解决（2026-12-24）**：新增法兰克福镜像（见第七节），境外线路直连欧服，欧洲节点实测首字节 4-20ms。
- **VPS 单点**：境内/境外已双节点，但仍无多副本/自动扩缩容。此项目流量小、数据小，单机足够；轻量 VPS 支持快照备份。

## 六、分线路直连（2026-11-22 上线）

ICP 备案完成后，境内访客不再绕行 Cloudflare 国际出口：

- **DNS 分线路（DNSPod，NS 已从 Cloudflare 迁入）**：table/viz/goals（及 policy/policy-en、`@`）各两条记录——默认线路 A → 49.233.18.82；境外线路 2026-12-24 起 A → 43.165.7.140（法兰克福镜像，见第七节；原为 CNAME → `fb6c7783-9dfb-4f66-ad2f-70e15a9901cc.cfargotunnel.com`）。
- **VPS nginx**（/etc/nginx/sites-available/climate）：80→301 HTTPS，443 反代 127.0.0.1:8001/8002/8003（WebSocket 透传、3600s 超时），apex 301 → table，default 404。
- **HTTPS 证书**：acme.sh（/home/ubuntu/.acme.sh）签发 Let's Encrypt 通配符 `*.mgflab.org.cn`（DNS-01 经腾讯云 API，凭据在 account.conf 的 `SAVED_Tencent_SecretId/Key`），cron 自动续期；证书落 /home/ubuntu/acme-certs/，reloadcmd 经 sudo install 复制到 /etc/nginx/certs/ 并 reload nginx。
- **防火墙**：腾讯云轻量控制台防火墙需放行 TCP 80/443（原默认仅 22）。
- **健康检查**：climate-update.sh 每 5 分钟检测直连路径（curl https://table.mgflab.org.cn/），nginx/app 异常自动重启对应服务；cloudflared 由自身重连兜底，脚本仅在进程不在时重启。

## 七、欧洲镜像（2026-12-24 上线）

欧洲用户反映 app 频繁加载失败（欧洲→大陆跨境链路拥塞 + CF 隧道抖动），新增腾讯云法兰克福轻量镜像，境外流量不再经过大陆：

- **架构**：境内用户不变（DNSPod 默认线路 → 北京 VPS 49.233.18.82 直连）；境外线路（table/viz/goals/policy/policy-en 及 @）A 记录 → 法兰克福 43.165.7.140 直连 nginx（无 Cloudflare，少一层故障点）。CF 隧道保留作为回滚后路。
- **欧服部署**：`self_host/setup_eu.sh` 一键初始化（GitHub/PyPI 直连、无 cloudflared、时区 CST）；systemd 单元在 `eu/` 目录（无清华镜像环境变量），nginx 配置在 `nginx/` 目录（与北京一致）。证书 = 北京 acme.sh 目录整体拷贝（同 LE 账户通配符，各自独立续期，cron `36 5,11,17,23 * * *`）。
- **更新链路**：欧服同样 5 分钟 git pull 五仓库 + 变更重启；健康检查走 127.0.0.1 回环（不依赖 DNS 线路）。policy.env（GITHUB_TOKEN）从北京拷贝，root:root 600。
- **统计合并**：欧服每天 23:30 CST 跑 `webstats/stats_daily.sh`（SELF_IP 取 metadata 公网 IP，并排除 127.0.0.1 健康检查），经 SSH 密钥（/root/.ssh/id_eu → 北京 ubuntu authorized_keys）推到北京 `/opt/climate-tracker/webstats/eu_raw.json`；北京周报在 agg 与 build 之间跑 `merge.py` 合并。
- **运维**：
  - 欧服 SSH：ubuntu@43.165.7.140（轻量 ID lhins-a36hkssl）；防火墙 22/80/443（443 曾缺失，经 lighthouse API CreateFirewallRules 补上）。
  - 回滚：DNSPod 把境外线路 5 条记录改回 CNAME `fb6c7783-9dfb-4f66-ad2f-70e15a9901cc.cfargotunnel.com` 即可（记录 ID：table 2456198217 / viz 2456198425 / goals 2456199100 / policy 2456223313 / policy-en 2456223317）。
  - 验证：globalping（api.globalping.io）从 DE/GB/FR 探测，注意 query 参数要放 `query` 字段（放 path 会被编码成 %3F 导致 404 假象）。
