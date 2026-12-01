# A股日常分析（A-Share Daily Analysis）

一个可复用的 Agent 技能：把一个交易日的 A 股市场，变成**可复核的数据工作簿 + 有观点的分析报告**。

- 全市场扫描：约 5,500 只 A 股（沪主板 / 科创板 / 深主板 / 创业板 / 北交所）
- 行业板块对比：同花顺 90 个板块的涨跌幅、净流入、涨跌家数
- 指数复盘：7 大指数的均线、RSI、250 日区间位置、回撤
- 个股深度：代表个股的技术面 + 财务摘要（业绩与股价背离视角）
- 产出：14 个工作表的 `.xlsx` + 一份 Markdown 分析报告

> 仅供个人研究，不构成投资建议。

## 它解决什么问题

公开的行情接口大多按 IP 限流，一次性拉全市场很容易被断连；各家接口字段口径也不一致（成交量手/股、成交额万元/元）。这个技能把这些坑固化成了固定管线：多源自动切换、单位统一、抓完自查、出表逐格校验。

## 快速开始

需要 Python 3.10+（已在 3.12 + pandas 3.0.1 + akshare 1.20.70 验证）。

```powershell
# 1) 依赖
python -m pip install -r requirements.txt

# 2) 自检（Python / 依赖 / 腾讯行情 / 目录）
python scripts\doctor.py

# 3) 指定数据目录并跑管线（约 2 分钟）
$env:ASHARE_ROOT = "$env:USERPROFILE\ashare-data"
python scripts\build_universe.py
python scripts\snapshot_all.py
python scripts\fill_missing.py
python scripts\fetch_index.py
python scripts\analyze.py
python scripts\deep_dive.py
python scripts\build_excel.py

# 4) 校验
python scripts\verify_excel.py
```

macOS / Linux 把反斜杠换成 `/`、`python` 换成 `python3` 即可；`ASHARE_ROOT` 可用 `export ASHARE_ROOT=~/ashare-data`。

数据目录不需要预先创建，第一次运行会自动建好。产出的工作簿落在 `ASHARE_ROOT/reports`（可用 `ASHARE_REPORT_DIR` 或 `<ASHARE_ROOT>/report_dir.txt` 改到别处）。

## 作为 Agent 技能安装

这是标准的 `SKILL.md` 技能目录，任何按目录扫描 skills 的 agent 都能直接读：

```bash
# DSH：所有工作区都能用（推荐）
git clone <本仓库地址> ~/.dsh/skills/a-share-daily-analysis

# DSH：只给某个项目用
git clone <本仓库地址> <项目>/.dsh/skills/a-share-daily-analysis
```

放进去即可生效，不需要改任何配置、不需要重启（目录被监听）。文件夹名随意，技能名取自 `SKILL.md` 里的 `name`。

其他支持 `SKILL.md` 约定的框架，把它放到对方的 skills 目录即可；也可以直接把本目录交给 agent，让它按 `SKILL.md` 执行。

## 目录结构

```
a-share-daily-analysis/
├── SKILL.md            # 给 agent 读的操作说明（核心）
├── README.md           # 给人读的说明
├── requirements.txt
├── LICENSE
└── scripts/
    ├── doctor.py           # 环境自检
    ├── paths.py            # 路径/日期/报告目录解析
    ├── ashare_data.py      # 数据层：腾讯/新浪/东财，多源切换
    ├── build_universe.py   # 全 A 股名录（含科创板、北交所）
    ├── snapshot_all.py     # 全市场快照
    ├── fill_missing.py     # 补缺报价
    ├── backfill_bj.py      # 只补北交所
    ├── fetch_index.py      # 指数技术指标 + 同花顺板块
    ├── analyze.py          # 筛选与统计
    ├── deep_dive.py        # 个股技术面 + 财务
    ├── build_excel.py      # 14 表工作簿
    ├── verify_excel.py     # 逐格校验（不一致退出码 1）
    ├── audit_report.py     # 报告数字审计（不一致退出码 1）
    └── report_stats.py     # 终端速览
```

运行时产物（`data/`、`reports/`、`_run_logs/`）都在 `ASHARE_ROOT` 下，不会写进技能目录，也不应提交到仓库。

## 环境变量

| 变量 | 默认 | 说明 |
|---|---|---|
| `ASHARE_ROOT` | `<cwd>/ashare` | 数据根目录，自动创建 |
| `ASHARE_REPORT_DIR` | `<ASHARE_ROOT>/reports` | 报告输出目录 |
| `ASHARE_TRADE_DATE` | 今天 | 文件名日期戳，补跑历史时指定 `YYYYMMDD` |
| `ASHARE_INTRADAY` | 未设 | `1` = 盘中运行，工作簿与分析报告会加"盘中快照"警告 |
| `ASHARE_OUT_SUFFIX` | 空 | 输出文件名后缀，避免覆盖正被 Excel 打开的文件 |

## 数据源

| 用途 | 主源 | 兜底 |
|---|---|---|
| 实时快照 | 腾讯 `qt.gtimg.cn` | 新浪 `hq.sinajs.cn` |
| 日线 | 腾讯 `web.ifzq.gtimg.cn` | 东方财富 `push2his` |
| 名录 | 上交所/深交所/北交所（经 akshare） | — |
| 财务 | akshare `stock_financial_abstract` | — |
| 行业板块 | 同花顺 `stock_board_industry_summary_ths` | — |

**为什么不默认用东方财富 push2**：它按 IP 限流，短时间批量请求会断连，恢复要几分钟到几十分钟，且等待期内再请求会延长限流。详见 `SKILL.md` 第一节。

## 常见问题

**Q：跑完没有 `ashare` 文件夹？**
数据目录由 `paths.py` 自动创建，位置是 `ASHARE_ROOT`（默认当前工作目录下的 `ashare/`）。想固定位置就显式设 `ASHARE_ROOT`。

**Q：`[空] 北证50` 是报错吗？**
不是。部分数据源不提供北证50 日线，工作簿会标注"未纳入"，其余 6 个指数正常。

**Q：Excel 保存失败 `PermissionError`？**
文件正被 Excel/WPS 打开。不要关进程，用 `ASHARE_OUT_SUFFIX=_v2` 生成并行文件。

**Q：数据是盘中还是收盘？**
默认按收盘理解。盘中运行要设 `ASHARE_INTRADAY=1`，报告必须声明"盘中快照"。成交额是当日累计值，不能与历史全天数据直接比较。

**Q：akshare 报接口参数错误？**
akshare 迭代较快。跑 `python scripts/doctor.py --full` 确认 `stock_info_sh_name_code(symbol="科创板")` 与 `stock_board_industry_summary_ths()` 可用；必要时按 `requirements.txt` 回退版本。

**Q：周末/节假日跑会有数据吗？**
快照会返回上一交易日的收盘状态或空值，报告口径应按"非交易日"说明，不要当成当日行情。

## 已知限制

- 涨跌停为近似判定，不是交易所口径
- 腾讯失败回退新浪时没有 PE/PB/市值，低估值与市值分层会缺数据
- 单日横截面不具备预测能力
- 需要外网可访问腾讯行情/交易所名录/同花顺
- `audit_report.py` 用 `eval` 执行 `report_checks.json` 里的表达式：只应使用自己写的清单，不要执行来源不明的 json

## 许可

MIT，见 [LICENSE](LICENSE)。数据来自公开接口，版权归各数据源所有。
