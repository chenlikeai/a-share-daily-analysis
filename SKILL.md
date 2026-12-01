---
name: a-share-daily-analysis
description: A股日常分析 —— 抓取全 A 股行情/财务/行业数据，做全市场扫描、行业板块对比、指数复盘与个股深度，产出多表 Excel 工作簿 + Markdown 分析报告。当用户要 A股复盘、大盘分析、选股筛选、个股研究、整理 A 股资料或生成行情报告时使用。
metadata:
  version: 1.0.0
  author: shang-yang
  license: MIT
  requires: python>=3.10, pandas>=2.2, openpyxl>=3.1, akshare
---

# A股日常分析

把一个交易日的 A 股市场，变成一份可复核的数据工作簿 + 一份有观点的分析报告。

**产出**（全部写入 `REPORT_DIR`，与数据目录分离）：

- `REPORT_DIR/A股市场全景分析_<日期>.xlsx`（14 个工作表）
- `REPORT_DIR/A股市场分析报告_<日期>.md`

**不需要任何 DSH 插件**：内置 `web_search`/`web_fetch` + 普通 Python + `akshare` 足够；在 DSH 之外也能直接跑。

---

## 〇、快速开始

```powershell
# 1) 装依赖（只做一次）
& $py -m pip install -r requirements.txt

# 2) 自检：Python / 依赖 / 行情源 / 目录
& $py scripts\doctor.py

# 3) 跑管线（约 2 分钟）
$env:ASHARE_ROOT = "$env:USERPROFILE\ashare-data"   # 数据与报告都落在这里
& $py scripts\build_universe.py
& $py scripts\snapshot_all.py
& $py scripts\fill_missing.py
& $py scripts\fetch_index.py
& $py scripts\analyze.py
& $py scripts\deep_dive.py
& $py scripts\build_excel.py
```

`$py` 的取法见第二节。数据目录不需要预先创建——第一次运行会自动建好。

---

## 一、四条铁律（都是踩过的坑，务必先读）

### 1. 东方财富 push2 接口按 IP 限流——默认不用

短时间连续请求就断连。首次约 5 分钟恢复，反复触发后可能 40 分钟以上，且等待期再请求会**延长**限流。akshare 会抛 `Push2RateLimitError`。

- ❌ 禁用：`stock_zh_a_spot_em`、`stock_individual_info_em`、`stock_board_industry_name_em`、任何 `push2.eastmoney.com` / `push2his.eastmoney.com`
- ✅ 替代：腾讯 `qt.gtimg.cn`（快照）、腾讯 `web.ifzq.gtimg.cn`（K线）、新浪 `hq.sinajs.cn`（备用快照）、`ak.stock_zh_a_hist_sina`（日线）、`ak.stock_financial_abstract`（财务，不走东财）、`ak.stock_board_industry_summary_ths`（同花顺板块）

`scripts/ashare_data.py` 已把主力源设为腾讯，东财仅作兜底。

### 2. 科创板会整块漏掉

`ak.stock_info_sh_name_code()` **默认只返回沪主板**（约 1,700 只）。必须显式传 `symbol="科创板"` 再取一次（约 619 只）。漏了它，中芯国际、寒武纪、华虹全部不在表里，而且总数量看起来"自洽"，很难发现。

完整名录 = 沪主板 + 科创板 + 深主板 + 创业板 + 北交所 ≈ 5,500+ 只。**务必核对总数**。

### 3. 北交所新代码段是 `92xxxx`，别映射成上交所

北交所代码 `43x/83x/87x/92x`。若按"9 开头 → `sh`"映射，`92xxxx` 会全部抓空（表现为整块缺失约 357 只）。正确优先级：先判 `43/83/87/92` → `bj`，再判 `6/5/9` → `sh`。

### 4. 跳空异动先怀疑数据、但必须交叉验证再"修"

看到"开盘较前收跳空 10%+ 又收回原价"，很像前复权因子断裂。**不要直接改数据**——用新浪日线逐字段比对（开/高/低/收/量）。真实发生过：某算力龙头单日高开低走，事后逐字段核验确为真实成交，并非复权错误。

交叉验证通过就保留原值，并在报告里注明"已核验"。

---

## 二、环境

### 2.1 Python 与依赖

需要 Python 3.10+；依赖见 `requirements.txt`（akshare、pandas、numpy、openpyxl）。

在 DSH 里优先用捆绑运行时，不在 DSH 里就用本机 Python：

```powershell
# Windows PowerShell：按优先级找 $py
$py = if ($env:DSH_PRIMARY_RUNTIME) {
  Join-Path $env:DSH_PRIMARY_RUNTIME 'dependencies\python\python.exe'
} elseif (Test-Path "$env:USERPROFILE\.dsh\dsh-runtimes\dsh-primary-runtime\dependencies\python\python.exe") {
  "$env:USERPROFILE\.dsh\dsh-runtimes\dsh-primary-runtime\dependencies\python\python.exe"
} else {
  (Get-Command python).Source
}
$env:PYTHONIOENCODING = "utf-8"   # 不设中文输出可能乱码
```

```bash
# macOS / Linux
PY="${DSH_PRIMARY_RUNTIME:+$DSH_PRIMARY_RUNTIME/dependencies/python/bin/python3}"
[ -x "$PY" ] || PY="$(command -v python3)"
export PYTHONIOENCODING=utf-8
```

**注意**：`DSH_PRIMARY_RUNTIME` 指向运行时目录，不是 `python.exe` 本身。

### 2.2 路径约定

所有脚本从 `paths.py` 读取，不写死任何绝对路径：

| 变量 | 含义 | 默认 |
|---|---|---|
| `ASHARE_ROOT` | 数据目录（`data/` 与兜底报告目录都在它下面） | `<cwd>/ashare` |
| `ASHARE_TRADE_DATE` | 文件名日期戳（`YYYYMMDD`），用于补跑历史 | 今天 |
| `ASHARE_OUT_SUFFIX` | 输出文件名后缀，用于生成并行版本而不覆盖正被打开的文件 | 空 |
| `ASHARE_REPORT_DIR` | 报告输出目录，覆盖 `report_dir.txt` | 见下 |
| `ASHARE_INTRADAY` | 设 `1` 表示盘中运行，说明表与报告自动加"盘中快照"口径警告 | 未设（按收盘） |

数据目录不存在时由 `paths.py` 自动创建，**不需要手工准备**。想多项目共用一份数据就显式设 `ASHARE_ROOT`，否则它会跟着当前工作目录走。

### 2.3 报告输出目录

**报告和数据分开存**。解析优先级（`paths.py`）：

1. 环境变量 `ASHARE_REPORT_DIR`
2. `<ASHARE_ROOT>/report_dir.txt` 里的一行绝对路径
3. 兜底 `<ASHARE_ROOT>/reports`

`report_dir.txt` **不能带 BOM**（PowerShell 5.1 的 `Set-Content -Encoding UTF8` 会写 BOM；`paths.py` 已用 `utf-8-sig` 容错，但新建时建议）：

```powershell
$cfg = Join-Path $env:ASHARE_ROOT 'report_dir.txt'
[System.IO.File]::WriteAllText($cfg, $dir, (New-Object System.Text.UTF8Encoding($false)))
```

配置的目录不可达时，`paths.py` 会回退到 `<ASHARE_ROOT>/reports` 并打印警告，不会中断数据采集。

`build_excel.py` / `verify_excel.py` 都从 `paths.REPORT_DIR` 取目录；手写的 Markdown 报告也要写到同一目录。

### 2.4 盘中运行 vs 收盘运行

用户很可能在交易时段提要求。两者处理不同：

| | 收盘后 | 盘中 |
|---|---|---|
| `ASHARE_INTRADAY` | 不设 | `1` |
| 成交额 | 全天，可与历史比较 | **当日累计，禁止与历史全天数据比较** |
| 涨跌幅/涨停 | 终值 | 会变，涨停可能炸板 |
| 指数技术指标 | 含当日 | **基于已收盘日线，不含当日**（快照里的实时指数另列） |

盘中跑必须先明确告诉用户"这是盘中快照，不是收盘复盘"。工作簿的「说明」表会自动写入这条警告，报告正文开头也必须有。

**开盘前（09:30 前）特殊**：快照里成交额/成交量是 0，价格是上一交易日收盘价。此时产出的是"开盘前状态"，报告开头必须写明，不要把 0 成交额当成"地量"或当日结果。

**时点一致性**：盘中数据每几分钟就变。整个管线要放在一次连续运行里跑完（从 `snapshot_all.py` 到 `build_excel.py` 不超过几分钟），否则「市场总览」（快照时点）和「今日指数实时」（build 时点）会不一致。**不要漏跑 `fetch_index.py`**——它产出的行业板块表很容易被留在上一轮的旧时点上。

---

## 三、执行步骤

在技能目录下运行（`paths.py` 会把 `ASHARE_ROOT` 加进 `sys.path`，无需复制脚本；把 `scripts/` 整个复制到 `ASHARE_ROOT` 再跑也同样成立）。每步都打印自检信息，出错先查输出。

| # | 脚本 | 作用 | 产出 |
|---|---|---|---|
| 1 | `build_universe.py` | 交易所官网取全 A 股名录 | `data/universe.csv` |
| 2 | `snapshot_all.py` | 腾讯批量抓快照（60 只/批） | `data/snapshot.csv` |
| 3 | `fill_missing.py` | 补齐名录中缺报价的代码 | 更新 snapshot |
| 4 | `fetch_index.py` | 指数日线+技术指标、同花顺行业板块 | `data/index_summary.csv`、`data/industry_ths.csv`、`data/index_daily/` |
| 5 | `analyze.py` | 全市场筛选与统计 | `data/analysis/*.csv`、`data/summary.json` |
| 6 | `deep_dive.py` | 代表个股技术面 + 财务 | `data/deep/*` |
| 7 | `build_excel.py` | 生成多表工作簿 | `REPORT_DIR/*.xlsx` |
| 8 | `verify_excel.py` | 逐格比对工作簿与源数据 | 校验报告（不一致时退出码 1） |
| 9 | `audit_report.py` | 核对报告正文引用的数字（读 `data/report_checks.json`） | 审计结果（不一致时退出码 1） |

第 6 步的 `STOCKS` 字典在 `deep_dive.py` 里，默认按题材分层挑 8 只（AI算力/电池/白酒/半导体/新能源车/银行各留代表，既要有强势股也要有超跌股，才能做出对照）。换成自己的观察名单时，直接改这个字典即可。

第 5 步产出的关键表：涨跌榜、成交额榜、换手率榜、异动榜、低估值（PE≤15 & PB<1.5 & 流通市值≥100亿 & 非ST）、破净盈利（PB<1 & PE>0 & ≥50亿）、市值分层、板块宽度。

**可选脚本**：`backfill_bj.py` 只补北交所报价（快照里北交所整块缺失时用，会重写 snapshot）；`report_stats.py` 把关键表打到终端，写报告前快速看数；`doctor.py` 环境自检。

写完报告后**必须**跑第 8、9 步，两项都无差异才算完成。

---

## 四、报告怎么写（方法，不是模板）

按这个顺序组织，每节都要落到"所以对个人投资者意味着什么"：

1. **一页速览**：成交额、涨跌家数、涨跌幅中位数、涨跌停、PE/PB 中位数、破净占比、指数 RSI。中位数跌幅往往远大于指数——**指数跌 2% 而中位数跌 3.8%，说明痛感被权重股掩盖了**，这个对比必须点出来。
2. **市场全景**：按流通市值分层看抗跌性，按板块看宽度。小盘股中位跌幅常是大盘股数倍，配合两层各自的 PE 中位数，就能说明"高估值+小市值最脆弱"。
3. **指数位置**：不要只报涨跌幅。给「距离 250 日高点」「250 日区间位置」「是否站上 MA20/60/120/250」「RSI14」。区间位置 0% 意味着**收在近一年最低点**。
4. **资金流向**：用同花顺板块的净流入 + 涨跌家数，找出"跌幅最大且净流出最多"和"抗跌且净流入"两组，判断是否高低切换。只有少数板块红盘时，要指出这是**无处可去而非主动进攻**。
5. **估值**：PE 分位数 + 破净数量，但必须配"低 PE 陷阱"讨论——银行地产建筑的低 PE 反映的是资产质量担忧。**破净 + 高 PE 往往比破净 + 低 PE 更危险**。
6. **个股深度**：技术面 + 财务并排，重点找**业绩与股价背离**。这是最有信息量的视角：业绩最好的可能跌最惨（预期已透支→杀估值），业绩下滑的反而抗跌（防御属性）。可写"股价反映的是预期的变化率，不是已实现业绩的水平"。
7. **可执行清单**：每张清单都配 ⚠️ 风险标注，不能只给代码。
8. **风险提示 + 数据局限**：见下。

### 必须写进报告的判断纪律

- **超卖 ≠ 见底**。RSI 13–16 是极端读数，但趋势破坏后可在低位钝化数周。以"超卖"为唯一理由抄底是主要的亏损来源。
- **均线全空头排列 + 收在年内低点**，反弹先按"反抽"而非"反转"对待。
- **防御板块也会拥挤**。银行 RSI 70+ 时，它本身就是拥挤交易。
- **单日横截面不具备预测能力**，必须声明。

### 判断"反弹"还是"反转"（四问）

极端下跌后出现大涨时，最容易把反弹当反转。用这四条判定，全部满足才算反转：

1. **RSI 是否已回到中性区？** 从 13–16 修到 40–60，说明"超跌"这个理由已经用完，后续上涨需要新驱动。
2. **是否收复 MA60？** 只站上 MA20 不算。若所有指数仍在 MA60 之下，中期趋势没修复。
3. **250 日区间位置到哪了？** 仍在 10%–20%（贴近年内低位）说明只是从底部弹起，距高点可能还有 −30% 以上。
4. **上涨时的资金是进还是出？** 若板块普涨但合计净流入为负，是主力在热门赛道派发，不是增量资金进场。

配套的判断：**若小盘涨、大盘跌，这轮行情是"交易性"的（做弹性），不是"配置性"的（做价值）**，切换会很快。反之若大盘蓝筹领涨、小盘滞涨，才更像机构建仓。

### 报告必须包含的免责与局限

- 仅供个人研究参考，不构成投资建议
- 涨跌停为近似判定（主板 ±10%、创业板/科创板 ±20%、北交所 ±30%、主板 ST ±5%，容差 0.35pct）
- 财务为报告期累计值（如 Q3 即前三季度），未年化；**银行毛利率/净利率无经济含义，须留空**
- 「距 250 日高点」按**收盘价**计算，与盘中最高价口径有差异
- 单日快照，未考虑次日跳空、停复牌、流动性冲击、退市风险

---

## 五、制作 Excel 的注意事项

- 用 **openpyxl** 直接建表，不要用 pandas 一次性 dump（会丢样式）。
- 表头深蓝底白字、居中换行、冻结首行、加 `auto_filter`、**表头行高设 30**（加长后的表头会挤压换行）。
- **涨红跌绿**（A 股习惯，与欧美相反）。
- **列宽要按 CJK 算**：中文字符占约 2 个字符宽，`len()` 会算窄导致"AI算力/光模块"被截断。按 `ord(ch) > 0x2E80` 记 2。
- 数值单元格写 `number_format`，NaN 转 `None`，别留下 `"nan"` 字符串。
- 说明表写清数据来源、口径、已核验事项、风险提示。

### 表头命名规范（硬性要求）

**表头不得出现数据库字段名。** `code / name / pct_chg / amount_yi / circ_mv_yi` 这类一律不允许出现在最终工作簿。

做法：`build_excel.py` 里维护两个**单一来源**的映射，`write_df` 统一套用，新表自动继承：

- `COLUMN_LABELS`：原始英文列名 → 中文名
- `FIN_LABELS`：财务指标 → 中文名（带亿元/元/%）

| 类别 | 规范 | 示例 |
|---|---|---|
| 标识 | 股票代码 / 股票名称 / 上市板块 / 证监会行业 | 不要写 code / board |
| 价格 | 「最新价(元)」，收盘后可为「收盘价(元)」 | 不要写 price |
| 涨跌 | 「涨跌幅(%)」「涨跌额(元)」「当日涨跌(%)」 | 不要写 pct_chg |
| 量额 | 「成交量(万手)」「成交额(亿元)」 | 不要写 amount_yi |
| 比率 | 一律后缀 `(%)`，不写裸 `%` | 「换手率(%)」 |
| 估值 | 「市盈率(TTM)」「市净率」 | 不要写 PE / PB |
| 市值 | 「流通市值(亿元)」「总市值(亿元)」 | 不要写 circ_mv_yi |
| 技术指标 | MA20 / MA60 / MA120 / RSI(14)（英文缩写可保留） | — |
| 无单位量 | 上涨家数、下跌家数、涨停家数、股票数 | — |

**所有数值列都必须带单位**，读者不该去猜。

两个具体坑：

1. **报告期别被当成数字**。`20260930` 读进 pandas 是 int，直接写会变成 `20,260,930.00`。必须先 `.astype(str)` 再转 `2026-09-30` 文本，并把该列 `number_format` 设为 `"@"`。
2. **涨跌停限制列不要着色**。`is_rise_fall()` 已排除以「涨跌幅限制」开头的列，否则 10/20/30 会全被涂成红色。

### 覆盖被占用的输出文件

用户的 Excel/WPS 很可能正打开着上一次的产物，此时 `wb.save()` 会抛 `PermissionError`。**不要去关用户的进程**。用 `ASHARE_OUT_SUFFIX` 生成并行文件（如 `..._表头优化.xlsx`）让用户对比，确认后再以空后缀重建覆盖正式文件名。

---

## 六、交付前校验（不可跳过）

```powershell
$SCRIPTS = "<技能目录>\scripts"
& $py "$SCRIPTS\verify_excel.py"              # 表结构/行数/列数 + 逐行数值比对，不一致退出码 1
& $py "$SCRIPTS\audit_report.py" --dump       # 先看核心指标（写报告前）
& $py "$SCRIPTS\audit_report.py"              # 再核对报告里引用的每个数字，不一致退出码 1
```

`audit_report.py` 是**数据驱动**的：它读 `data/report_checks.json`，逐条重算并比对。写完报告后，把正文里引用的每个数字写成一条：

```json
[
  {"label": "上涨家数", "expr": "int((s.pct_chg > 0).sum())", "expected": 4223},
  {"label": "总成交额(亿)", "expr": "round(float(s.amount_yi.sum()), 1)", "expected": 12822.8, "tol": 0.2}
]
```

可用名字：`s`(快照) `t`(同花顺板块) `v`(低估值候选) `A`(全部 analysis 表，按文件名取) `deep`(个股技术面) `idx`(指数复盘) `summary`(总览) `ARCH`(归档历史数据集)。报告里的跨日对照数字也应该进清单，用 `ARCH` 校验。

跨日归档：`ARCH` 读 `<ASHARE_ROOT>/data_archive/<日期>/snapshot.csv` 与 `industry_ths.csv`，没有脚本会自动生成，需要手工保留（收盘跑完后把当天的 `data/snapshot.csv`、`data/industry_ths.csv` 复制到该目录）。不做归档时 `ARCH` 为空，跨日断言会失败，属预期。

两条都要到 0 项不一致。`verify_excel.py` 现在还**强制检查表头命名**：任何表头含下划线、或不含中文（MA20 / MA60 / MA120 / RSI(14) 等技术指标除外）直接判失败——这条专门防止 `pct_chg` 这类库字段名漏到交付物里。

同时肉眼确认：
- 名录总数 = 各板块之和（防止科创板/北交所整块缺失）
- 上涨 + 下跌 + 平盘 = 总数
- 成交额合计在合理量级（万亿元级）

校验代码本身也可能有 bug（表头探测、多表堆叠页的行数计算），报错时先确认是数据问题还是校验器问题，**不要为了让校验通过去改数据**。

---

## 七、脚本资源

`scripts/` 目录含全部可运行脚本：

- `doctor.py` — 环境/依赖/行情源自检
- `ashare_data.py` — 数据层（快照/K线/指数），多源自动切换，含重试
- `paths.py` — 路径与日期配置
- `build_universe.py` / `snapshot_all.py` / `fill_missing.py` — 名录与快照
- `backfill_bj.py` — 只补北交所报价
- `fetch_index.py` — 指数技术指标 + 行业板块
- `analyze.py` — 筛选与统计
- `deep_dive.py` — 个股技术面 + 财务摘要
- `build_excel.py` — 14 表工作簿
- `verify_excel.py` / `audit_report.py` — 校验
- `report_stats.py` — 关键表终端速览

`analyze.py` 里的涨跌停容差、市值分档边界、ST 判定可按需调整，但改完要重跑校验。

---

## 八、已知限制

- **北证50 日线**：部分数据源不提供，`fetch_index.py` 会打印 `[空] 北证50`，工作簿按"未纳入"标注；其余 6 个指数不受影响。
- **新浪兜底缺估值**：腾讯快照失败时回退新浪，只有价量，没有 PE/PB/市值，低估值与市值分层会缺数据；新浪的量额单位已在 `ashare_data.py` 归一化到腾讯口径。
- **涨跌停为近似判定**（见第四节免责），不是交易所口径。
- **单日横截面**：所有结论只描述当天，不具备预测能力。
- **依赖联网**：腾讯行情、交易所名录、同花顺板块都需要外网可达；被限流时按铁律 1 换源或等待。
- **akshare 迭代快**：升级前先跑 `doctor.py --full`，确认 `stock_info_sh_name_code(symbol="科创板")` 与 `stock_board_industry_summary_ths()` 仍可用。

## 九、许可

MIT，见 `LICENSE`。数据来自公开行情接口，仅供个人研究，不构成投资建议。
