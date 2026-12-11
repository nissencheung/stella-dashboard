# Stella 看板（stella-dashboard）

Stella 广告变现数据看板的前端页面，以及后台数据同步、Taboola-CSE 导入和「看板业务汇报」Excel 生成脚本。

> 本仓库只保存代码。密码、API 密钥、真实业务数据（Excel / JSON / CSV）一律不入库，已由 `.gitignore` 排除。

## 目录结构

```
stella-dashboard/
├── dashboard/                 看板前端（静态页面）
│   ├── index.html             主看板（Taboola-CSE搜索 / Taboola-信息流 / Flymobi-CSE搜索 / AFS）
│   ├── api.html               数据接口说明页
│   ├── skyos-logo.svg         Logo
│   └── favicon.ico / favicon-32.png / apple-touch-icon.png
├── scripts/
│   ├── sve_feed/              Taboola-信息流 同步
│   │   ├── sync.sh            入口：有 .report_api.json 时走 sync_api.py，否则回退 sync.py
│   │   ├── sync_api.py        通过 backstage 报表 API 拉取日/国家数据
│   │   ├── sync.py            旧版：从后台导出的 day.xls 导入
│   │   └── routine_fire.py    工作日定时同步的编排脚本
│   ├── afs_api/               小米观星 AFS（API 拉取）
│   │   ├── sync_afs_api.py    拉取观星 AFS 数据并写入看板
│   │   └── stellar_afs.py     观星外部数据 API 客户端（签名请求）
│   ├── afs_feed/
│   │   └── import_afs.py      AFS CSV 导入 / 汇总（sync_afs_api.py 会调用）
│   ├── gofinds/               Flymobi-CSE搜索 同步
│   │   ├── sync.sh
│   │   └── sync.py            拉取 gofinds API，并把 dashboard 页面复制到部署目录
│   ├── cse_import/            Taboola-CSE搜索 导入（数据来自人工发送的 Excel）
│   │   ├── cse_update_1210.py 最新版导入脚本（SGD 收入按汇率换算为 USD）
│   │   └── cse_postprocess.sh / cse_enrich_metrics.py / cse_build_recent.py / cse_build_dash_slim.py
│   │                          导入后的指标计算、近 45 天数据和看板精简数据生成
│   └── stella_report/         看板业务汇报
│       ├── update_report.py   生成「看板业务汇报」Excel
│       └── run_daily.py       复制为按日期命名的汇报文件并输出摘要
├── .gitignore
└── README.md
```

## 运行环境与变量

- Python 3 + `openpyxl`（报表/导入）；部署使用 `surge` CLI。
- 脚本按原环境的绝对路径 `/workspace/...` 读写文件，换机器运行时需相应调整路径。

| 变量 / 文件 | 用途 | 说明 |
|---|---|---|
| `STELLAR_AFS_APP_KEY` | 观星 AFS 外部数据 API 签名 | 环境变量，只放名称，值不入库、不打印 |
| `GOFINDS_API_TOKEN` | Flymobi-CSE（gofinds）API 鉴权 | 环境变量，只放名称，值不入库、不打印 |
| `sve_feed/.report_api.json` | backstage 报表 API 的 `api_key` / `cid` | 私有配置文件（权限 600），已被 `.gitignore` 排除 |
| Surge 登录 | 部署看板 | 在运行机器上用 `surge login` 登录 |

## 看板登录密码

`dashboard/index.html` 中的登录校验值已替换为占位符：

```js
const H="__SET_SHA256_OF_DASHBOARD_PASSWORD__";
```

部署前需要把它替换为看板密码的 SHA-256 十六进制值，例如：

```bash
python3 -c "import hashlib,getpass;print(hashlib.sha256(getpass.getpass().encode()).hexdigest())"
```

注意：这是纯前端校验，只能防随手访问，不能当作真正的访问控制。

## 每日同步与汇报流程

工作日 09:00 和 21:00（北京时间）运行，跳过中国法定节假日；假期后的第一个工作日补齐漏掉的日期。

1. 从 backstage 导出三个产品的日报（`day.xls`）。
2. `scripts/sve_feed/`：`sync_api.py --import-xls-default --no-deploy`，再 `sync_api.py --no-deploy`，更新 Taboola-信息流。
3. `scripts/gofinds/sync.sh --no-deploy`：更新 Flymobi-CSE搜索。
4. `scripts/afs_api/sync_afs_api.py`：更新小米观星 AFS。
5. Taboola-CSE搜索：收到人工发送的 Excel 后，用 `scripts/cse_import/cse_update_1210.py` 导入（修改其中的输入文件和 `TODAY`），随后运行 `cse_postprocess.sh`。
6. 部署 `cse_deploy` 到 Surge。
7. `scripts/stella_report/update_report.py --end-date <昨日>` 生成看板业务汇报，`run_daily.py` 复制为 `Stella看板业务汇报-M.D.xlsx`。
8. 每个工作日只发送一次汇报，发送后记录状态文件，避免重复发送。

## 指标口径

- eCPM：千次曝光收益 = 收入 ÷ 曝光 × 1000
- RPM：千次请求收益 = 收入 ÷ 请求 × 1000
- AFS 请求数 = 展示 ÷ 广告覆盖率，按原始行（日期 × 域名 × 国家 × 渠道）计算后求和；AFS 合计只统计渠道行，词库行只在明细中展示。
