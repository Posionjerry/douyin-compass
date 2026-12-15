# 抖店罗盘 · 成交数据

本地运行的抖音罗盘数据抓取 / 汇总 / 退款分析 / 留存工具（Electron 桌面窗口 + 本地 Node 服务，数据全部保存在本机）。

## 功能

- 多店铺汇总（按店铺 / 按天明细 / 按天汇总，支持导出 Excel、按天存档、补抓历史）
- 单店明细（指标卡、三口径对比、每日明细、载体成交、指标配置）
- 商品数据 / 直播复盘（售卖类型、按天明细、搜索、导出）
- 退款分析（支付时间 / 退款时间双口径、阶段构成、售卖类型构成、整月退款明细）
- 留存（生成留存包、下载、重命名、冻结、删除）
- 竞品 / 飞瓜数据
- **在线更新**：设置 → 在线更新 → 检查更新，一键下载新版本并自动重启

## 在线更新怎么用

打开软件 → 右上角「更多 ▾」或设置入口 → 「设置」→ 顶部「在线更新」：

1. 点「检查更新」
2. 有新版本时出现「下载并更新 vX.Y.Z」，点击后自动下载、覆盖程序文件并重启
3. 更新只覆盖程序文件（`server.js` / `lib/` / `public/` / `shell/` 等），**不会动 `data/` 数据和 `config/` 登录状态**

默认更新清单地址：
`https://cdn.jsdelivr.net/gh/Posionjerry/douyin-compass@main/update.json`
（可在设置里改成自己的地址；清单里的文件源优先走 jsDelivr CDN，失败自动回退 GitHub raw）

## 发布新版本（维护者）

```bash
# 1. 修改 package.json 里的 version（例如 1.0.1 → 1.0.2）
# 2. 生成更新清单（会自动扫描需要更新的程序文件）
node scripts/make-update.js "这次更新了什么"
# 3. 提交并推送
git add -A
git commit -m "v1.0.2"
git push
```

推送后客户端在「设置 → 在线更新 → 检查更新」即可看到新版本。

## 本地运行（开发 / 调试）

```bash
# 依赖已随程序提供（node_modules / runtime）；如需重装：npm install
./runtime/node.exe server.js        # 启动本地服务，浏览器打开 http://127.0.0.1:5178
# 或直接双击 抖店罗盘.exe（Electron 桌面窗口）
```

## 目录

| 路径 | 说明 |
|---|---|
| `server.js` | 本地 Express 服务（所有接口） |
| `lib/` | 抓取、聚合、退款、导出、在线更新（`updater.js`）等模块 |
| `public/index.html` | 前端界面（单文件 HTML/CSS/JS） |
| `shell/` | Electron 主进程与 preload |
| `launcher.py` | 原版启动器（打包成 `抖店罗盘.exe`） |
| `scripts/make-update.js` | 生成 `update.json` 更新清单 |
| `update.json` | 在线更新清单（版本 / 说明 / 文件列表 / 下载源） |
| `data/`、`config/` | 本机数据、登录态与账号配置（**不要提交到仓库**） |

## 安全说明

- `data/`（抓取数据）、`config/`（含登录态、竞品账号）已加入 `.gitignore`，不会进入仓库
- 更新包只允许写入 `server.js`、`package.json`、`launcher.py`、`lib/`、`public/`、`shell/`，路径含 `..` 或指向 `data/`、`config/` 的条目一律跳过
