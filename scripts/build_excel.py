"""Build the deliverable Excel workbook (openpyxl, styled, per-sheet).

Output: out/A股市场全景分析_20261125.xlsx
"""
from __future__ import annotations

import json
import pathlib

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from paths import DATA, REPORT_DIR, OUT_SUFFIX, TRADE_DATE  # noqa: E402
XLSX = REPORT_DIR / f"A股市场全景分析_{TRADE_DATE}{OUT_SUFFIX}.xlsx"

HEAD_FILL = PatternFill("solid", fgColor="1F3864")
HEAD_FONT = Font(bold=True, color="FFFFFF", size=10)
TITLE_FONT = Font(bold=True, size=13, color="1F3864")
RED = Font(color="C00000")      # 涨（A股习惯红涨）
GREEN = Font(color="008000")    # 跌
THIN = Side(style="thin", color="D9D9D9")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

# ---------------------------------------------------------------- 表头规范 ----
# 单一来源：所有原始（数据库）列名 -> 专业中文列名（含单位）。
# 各表在调用 write_df 前先做自己的中文重命名；这里兜底转换仍然漏网的英文列名。
COLUMN_LABELS: dict[str, str] = {
    # 标识
    "code": "股票代码",
    "name": "股票名称",
    "board": "上市板块",
    "industry": "证监会行业",
    "theme": "题材",
    # 行情
    "price": "最新价(元)",
    "prev_close": "昨收价(元)",
    "open": "开盘价(元)",
    "high": "最高价(元)",
    "low": "最低价(元)",
    "chg": "涨跌额(元)",
    "pct_chg": "涨跌幅(%)",
    "volume": "成交量(手)",
    "volume_wan_shou": "成交量(万手)",
    "amount": "成交额(万元)",
    "amount_yi": "成交额(亿元)",
    "turnover": "换手率(%)",
    "amplitude": "振幅(%)",
    "limit": "涨跌幅限制(%)",
    # 估值与市值
    "pe": "市盈率(TTM)",
    "pb": "市净率",
    "circ_mv_yi": "流通市值(亿元)",
    "total_mv_yi": "总市值(亿元)",
    # 板块宽度 / 市值分层
    "n": "股票数",
    "adv": "上涨家数",
    "dec": "下跌家数",
    "up_lim": "涨停家数",
    "down_lim": "跌停家数",
    "median_pct": "涨跌幅中位数(%)",
    "mean_pct": "涨跌幅均值(%)",
    "pe_median": "市盈率中位数",
    "size_bucket": "流通市值区间",
}

# 财务指标 -> 专业中文列名（含单位）；由 deep_dive.py 落盘的指标名
FIN_LABELS: dict[str, str] = {
    "归母净利润": "归母净利润(亿元)",
    "营业总收入": "营业总收入(亿元)",
    "商誉": "商誉(亿元)",
    "经营现金流量净额": "经营现金流净额(亿元)",
    "基本每股收益": "每股收益(元)",
    "净资产收益率(ROE)": "净资产收益率ROE(%)",
    "毛利率": "毛利率(%)",
    "销售净利率": "销售净利率(%)",
    "资产负债率": "资产负债率(%)",
    "营业总收入增长率": "营业总收入同比(%)",
    "归属母公司净利润增长率": "归母净利润同比(%)",
}


def is_rise_fall(col: str) -> bool:
    """该列是否按涨红跌绿着色（涨跌停限制是规则值，不着色）。"""
    s = str(col)
    if s.startswith("涨跌幅限制"):
        return False
    return ("涨跌" in s) or ("净流入" in s) or ("同比" in s)


def _clean(v):
    if v is None:
        return None
    if isinstance(v, float) and pd.isna(v):
        return None
    if isinstance(v, (pd.Timestamp,)):
        return str(v.date())
    return v


def write_df(ws, df: pd.DataFrame, title: str, note: str | None = None,
             pct_cols: tuple[str, ...] = (), start_row: int = 1):
    df = df.rename(columns=COLUMN_LABELS)
    pct_set = {COLUMN_LABELS.get(c, c) for c in pct_cols}
    r = start_row
    ws.cell(row=r, column=1, value=title).font = TITLE_FONT
    r += 1
    if note:
        c = ws.cell(row=r, column=1, value=note)
        c.font = Font(size=9, italic=True, color="7F7F7F")
        r += 1
    r += 1
    head_row = r
    ws.row_dimensions[head_row].height = 30

    for j, col in enumerate(df.columns, start=1):
        cell = ws.cell(row=head_row, column=j, value=str(col))
        cell.fill = HEAD_FILL
        cell.font = HEAD_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = BORDER

    for i, (_, row) in enumerate(df.iterrows(), start=head_row + 1):
        for j, col in enumerate(df.columns, start=1):
            v = _clean(row[col])
            cell = ws.cell(row=i, column=j, value=v)
            cell.border = BORDER
            cell.font = Font(size=9)
            if isinstance(v, (int, float)):
                if col in pct_set:
                    cell.number_format = "0.00"
                    if is_rise_fall(col):
                        if v > 0:
                            cell.font = Font(size=9, color="C00000")
                        elif v < 0:
                            cell.font = Font(size=9, color="008000")
                else:
                    cell.number_format = "#,##0.00"
            elif col in ("股票代码", "报告期"):
                cell.number_format = "@"

    # widths (CJK glyphs occupy ~2 columns)
    def disp_len(s) -> int:
        return sum(2 if ord(ch) > 0x2E80 else 1 for ch in str(s))

    for j, col in enumerate(df.columns, start=1):
        sample = [disp_len(col)] + [disp_len(_clean(x)) for x in df[col].head(60)]
        width = min(max(9, max(sample) + 3), 46)
        if col in ("股票名称", "上市板块", "证监会行业", "题材", "指数名称", "行业板块", "流通市值区间"):
            width = max(width, 16)
        ws.column_dimensions[get_column_letter(j)].width = width

    ws.freeze_panes = ws.cell(row=head_row + 1, column=1)
    ws.auto_filter.ref = (
        f"A{head_row}:{get_column_letter(len(df.columns))}{head_row + len(df)}"
    )
    return head_row + len(df)


wb = Workbook()

# ---------------------------------------------------------------- 说明 ----
ws = wb.active
ws.title = "说明"
ws.column_dimensions["A"].width = 22
ws.column_dimensions["B"].width = 95
s0 = json.loads((DATA / "summary.json").read_text(encoding="utf-8"))
_boards = pd.read_csv(DATA / "snapshot.csv", dtype={"code": str})["board"].value_counts()
board_desc = " / ".join(f"{k} {v}" for k, v in _boards.items())
intraday = bool(s0.get("intraday"))
td = s0.get("trade_date", TRADE_DATE)
mode_note = "盘中快照，非收盘" if intraday else "收盘数据"

meta = [
    ("A 股市场全景分析", ""),
    ("交易日", f"{td}（{mode_note}）"),
    ("样本范围", f"全部 A 股 {s0['n_stocks']:,} 只（{board_desc}）"),
    ("", ""),
    ("数据来源", "行情：腾讯财经（qt.gtimg.cn 实时快照、web.ifzq.gtimg.cn 前复权日线）"),
    ("", "股票名录：上交所 / 深交所 / 北交所官网"),
    ("", "财务：akshare 财务摘要（新浪源）"),
    ("", "行业板块：同花顺行业板块（90 个）"),
    ("", ""),
    ("数据口径", "成交额单位：亿元；市值单位：亿元；PE 为市盈率(TTM)，负值表示亏损"),
    ("", "涨跌停为近似判定：主板±10%、创业板/科创板±20%、北交所±30%、主板ST±5%，容差 0.35pct"),
    ("", "ROE / 毛利率 / 净利率 为最近报告期累计值，非年化；银行类毛利率无经济含义，勿横向比较"),
]
if intraday:
    meta += [
        ("盘中数据说明", "本工作簿为盘中快照：成交额为当日已累计成交额，不等于全天成交额，不可与历史全天数据直接比较"),
        ("", "盘中涨跌幅、涨跌停家数会随交易继续变化；指数与个股的技术指标基于已收盘日线计算，不受盘中波动影响"),
    ]
meta += [
    ("", ""),
    ("已核验事项", "腾讯与新浪日线逐字段交叉验证一致，行情数值可信"),
    ("", "东财 push2 接口按 IP 限流，已全面改用腾讯/新浪源，本工作簿不依赖东财"),
    ("", ""),
    ("风险提示", "本材料为基于公开数据的量化整理与分析，不构成任何投资建议。"),
    ("", "筛选用的是静态快照，未考虑次日开盘缺口、流动性冲击、停复牌与退市风险。"),
    ("", "历史业绩与估值不代表未来；低估值可能是价值陷阱，高增长可能已透支。"),
]
r = 1
for k, v in meta:
    a = ws.cell(row=r, column=1, value=k)
    b = ws.cell(row=r, column=2, value=v)
    if r == 1:
        a.font = Font(bold=True, size=15, color="1F3864")
    else:
        a.font = Font(bold=True, size=10)
        b.font = Font(size=10)
    b.alignment = Alignment(wrap_text=True, vertical="top")
    r += 1

# ------------------------------------------------------------ 市场总览 ----
s = json.loads((DATA / "summary.json").read_text(encoding="utf-8"))
overview = pd.DataFrame(
    [
        ("交易日", s["trade_date"]),
        ("样本股票数", s["n_stocks"]),
        ("总成交额(亿元)", s["total_amount_yi"]),
        ("上涨家数", s["advancers"]),
        ("下跌家数", s["decliners"]),
        ("平盘家数", s["unchanged"]),
        ("涨跌家数比", s["adv_dec_ratio"]),
        ("涨停家数(近似)", s["up_limit"]),
        ("跌停家数(近似)", s["down_limit"]),
        ("涨跌幅中位数(%)", s["median_pct"]),
        ("涨跌幅均值(%)", s["mean_pct"]),
        ("市盈率中位数", s["pe_median"]),
        ("市盈率25分位", s["pe_p25"]),
        ("市盈率75分位", s["pe_p75"]),
        ("市净率中位数", s["pb_median"]),
        ("破净股数量", s["n_below_book"]),
        ("破净股占比(%)", s["pct_below_book"]),
        ("低估值候选(PE≤15,PB<1.5,≥100亿)", s["n_value_candidates"]),
        ("破净且盈利(≥50亿)", s["n_below_book_profitable"]),
        ("高换手异动股", s["n_active_movers"]),
    ],
    columns=["指标", "数值"],
)
ws = wb.create_sheet("市场总览")
end = write_df(ws, overview, "一、市场总览",
               f"{td} {'盘中' if intraday else '收盘'}全市场统计", pct_cols=("数值",))

board = pd.read_csv(DATA / "analysis" / "breadth_by_board.csv")
write_df(ws, board, "二、板块宽度", "按上市板块拆分", pct_cols=("median_pct", "mean_pct"), start_row=end + 3)

size = pd.read_csv(DATA / "analysis" / "size_distribution.csv")
end3 = write_df(ws, size, "三、市值分层", "按流通市值分组，观察大小盘分化",
                pct_cols=("median_pct",), start_row=end + 3 + len(board) + 5)

# 今日实时指数（盘中才有意义；收盘后即为当日收盘）
try:
    from ashare_data import market_index  # noqa: E402

    _live = pd.DataFrame(market_index())
    live = pd.DataFrame(
        {
            "指数名称": _live["name"],
            "最新点位": _live["price"],
            "涨跌幅(%)": _live["pct_chg"],
            "昨日收盘": _live["prev_close"],
            "成交额(亿元)": (_live["amount"] / 10000).round(2),
        }
    )
    write_df(
        ws, live, "四、今日指数实时",
        f"实时快照（{td} 盘中）。成交额为当日已累计值，不等于全天成交额",
        pct_cols=("涨跌幅(%)",), start_row=end3 + 3,
    )
except Exception as _exc:  # noqa: BLE001
    print(f"[警告] 实时指数获取失败，已跳过该表: {type(_exc).__name__}")

# ------------------------------------------------------------ 指数复盘 ----
idx = pd.read_csv(DATA / "index_summary.csv")
idx = idx.rename(
    columns={
        "name": "指数名称", "bars": "样本数", "last_date": "数据截止日", "close": "收盘点位",
        "ret_d1": "日涨跌(%)", "ret_d5": "近5日涨跌(%)", "ret_d20": "近20日涨跌(%)",
        "ret_d60": "近60日涨跌(%)", "ret_d120": "近120日涨跌(%)", "ret_d250": "近250日涨跌(%)",
        "ma20": "MA20", "ma60": "MA60", "ma120": "MA120",
        "above_ma20": "站上MA20", "above_ma60": "站上MA60",
        "vol_60d_ann": "60日年化波动(%)", "dd_from_250d_high": "距250日高点(%)",
        "range_pos_250d": "250日区间位置(%)", "rsi14": "RSI(14)",
    }
)
keep = ["指数名称", "数据截止日", "收盘点位", "日涨跌(%)", "近5日涨跌(%)", "近20日涨跌(%)",
        "近60日涨跌(%)", "近120日涨跌(%)", "近250日涨跌(%)", "MA20", "MA60", "MA120",
        "站上MA20", "站上MA60", "60日年化波动(%)", "距250日高点(%)", "250日区间位置(%)", "RSI(14)"]
idx = idx[[c for c in keep if c in idx.columns]]
ws = wb.create_sheet("指数复盘")
_asof = idx["数据截止日"].iloc[0] if "数据截止日" in idx.columns and len(idx) else td
write_df(ws, idx, "七大指数技术与位置",
         f"技术指标基于已收盘日线，截至 {_asof}"
         f"{'（今日尚未收盘，故不含今日）' if intraday else ''}。"
         "MA 为简单移动均线；区间位置 0%=250日最低，100%=250日最高。北证50 日线源缺失，未纳入",
         pct_cols=("日涨跌(%)", "近5日涨跌(%)", "近20日涨跌(%)", "近60日涨跌(%)",
                   "近120日涨跌(%)", "近250日涨跌(%)", "距250日高点(%)"))

# ------------------------------------------------------------ 行业板块 ----
ths = pd.read_csv(DATA / "industry_ths.csv")
ths = ths.drop(columns=["序号"], errors="ignore")
ths = ths.sort_values("涨跌幅", ascending=False)
ths = ths.rename(
    columns={
        "板块": "行业板块", "涨跌幅": "涨跌幅(%)", "总成交量": "成交量(万手)",
        "总成交额": "成交额(亿元)", "净流入": "净流入(亿元)", "均价": "均价(元)",
        "领涨股-最新价": "领涨股最新价(元)", "领涨股-涨跌幅": "领涨股涨跌幅(%)",
    }
)
ws = wb.create_sheet("行业板块")
write_df(ws, ths, "同花顺行业板块（90个）",
         "按当日涨跌幅降序。板块内领涨股仅代表当日最强个股，不代表板块整体质地",
         pct_cols=("涨跌幅(%)", "净流入(亿元)", "领涨股涨跌幅(%)"))


def add_sheet(name, csv, title, note, **kw):
    df = pd.read_csv(DATA / "analysis" / f"{csv}.csv", dtype={"code": str})
    ws = wb.create_sheet(name)
    write_df(ws, df, title, note, **kw)
    return ws


add_sheet("涨幅榜", "top_gainers", "涨幅榜 Top 30（已剔除 ST）",
          "小市值题材股居多，追高风险大；请结合换手率与成交额判断资金真实性",
          pct_cols=("pct_chg", "turnover"))
add_sheet("跌幅榜", "top_losers", "跌幅榜 Top 30（含 ST）",
          "跌停或接近跌停，次日流动性风险高", pct_cols=("pct_chg", "turnover"))
add_sheet("成交额榜", "top_amount", "成交额榜 Top 40",
          "成交额反映资金关注度与分歧程度", pct_cols=("pct_chg", "turnover"))
add_sheet("换手率榜", "top_turnover", "换手率榜 Top 30",
          "换手率过高通常意味着短线博弈激烈、持仓不稳", pct_cols=("pct_chg", "turnover"))
add_sheet("异动榜", "active_movers", "量价异动（换手>8% 且 涨幅>5% 且 成交额>3亿）",
          "放量上攻品种，需验证是否有基本面或事件驱动", pct_cols=("pct_chg", "turnover"))
add_sheet("低估值", "value_candidates", "低估值候选：PE≤15、PB<1.5、流通市值≥100亿（已剔除ST）",
          "银行占比高。低 PE 常见于周期顶部或成长性缺失，不等于便宜",
          pct_cols=("pct_chg", "turnover"))
add_sheet("破净盈利", "below_book_profitable", "破净但盈利：PB<1、PE>0、流通市值≥50亿",
          "破净股需区分「资产质量真实」与「账面虚高」，重点看商誉与应收",
          pct_cols=("pct_chg", "turnover"))

# ------------------------------------------------------------ 个股深度 ----
tech = pd.read_csv(DATA / "deep" / "tech.csv", dtype={"code": str})
tech = tech.rename(
    columns={
        **COLUMN_LABELS,
        "theme": "题材", "close": "收盘价(元)", "last_date": "数据截止日",
        "pct_chg_today": "当日涨跌(%)",
        "ret_5d": "近5日涨跌(%)", "ret_20d": "近20日涨跌(%)", "ret_60d": "近60日涨跌(%)",
        "ret_120d": "近120日涨跌(%)", "ret_250d": "近250日涨跌(%)",
        "ma20": "MA20", "ma60": "MA60", "ma120": "MA120",
        "above_ma20": "站上MA20", "above_ma60": "站上MA60",
        "drawdown_from_250d_high": "距250日高点(%)",
        "range_pos_250d": "250日区间位置(%)", "vol_60d_ann": "60日年化波动(%)",
        "rsi14": "RSI(14)", "max_drawdown_250d": "250日最大回撤(%)",
    }
)
order = ["股票代码", "股票名称", "题材", "收盘价(元)", "当日涨跌(%)",
         "近5日涨跌(%)", "近20日涨跌(%)", "近60日涨跌(%)", "近120日涨跌(%)", "近250日涨跌(%)",
         "距250日高点(%)", "250日最大回撤(%)", "250日区间位置(%)",
         "MA20", "MA60", "MA120", "站上MA20", "站上MA60", "RSI(14)", "60日年化波动(%)",
         "市盈率(TTM)", "市净率", "流通市值(亿元)", "换手率(%)", "成交额(亿元)", "数据截止日"]
tech = tech[[c for c in order if c in tech.columns]]
ws = wb.create_sheet("个股技术面")
write_df(ws, tech, "八只代表个股：技术面位置",
         "按题材分层选取，覆盖 AI算力/电池/白酒/半导体/新能源车/银行。RSI<20 极度超卖，>80 极度超买",
         pct_cols=("当日涨跌(%)", "近5日涨跌(%)", "近20日涨跌(%)", "近60日涨跌(%)",
                   "近120日涨跌(%)", "近250日涨跌(%)", "距250日高点(%)",
                   "250日最大回撤(%)", "换手率(%)"))

FIN_PCT = ("净资产收益率ROE(%)", "毛利率(%)", "销售净利率(%)", "资产负债率(%)",
           "营业总收入同比(%)", "归母净利润同比(%)", "每股收益(元)")

fin_rows = []
for code in tech["股票代码"]:
    p = DATA / "deep" / f"fin_{code}.csv"
    if not p.exists():
        continue
    f = pd.read_csv(p)
    f.insert(0, "code", code)
    fin_rows.append(f)
fin = pd.concat(fin_rows, ignore_index=True)
fin = fin.rename(columns={**COLUMN_LABELS, **FIN_LABELS})
# 报告期是 YYYYMMDD，必须转成文本，否则会被当成数字套上千分位格式
fin["报告期"] = pd.to_datetime(
    fin["报告期"].astype(str), format="%Y%m%d", errors="coerce"
).dt.strftime("%Y-%m-%d").fillna(fin["报告期"].astype(str))
fin = fin.merge(tech[["股票代码", "股票名称"]], on="股票代码", how="left")
fin = fin[["股票代码", "股票名称", "报告期"]
          + [c for c in fin.columns if c not in ("股票代码", "股票名称", "报告期")]]
ws = wb.create_sheet("个股财务")
write_df(ws, fin, "八只代表个股：财务趋势（近6个报告期）",
         "金额单位：亿元；比率为 %。最近一期为年内累计值（如 Q3 指前三季度），不可与全年直接比较",
         pct_cols=FIN_PCT)

# ------------------------------------------------------------ 全市场明细 ----
snap = pd.read_csv(DATA / "snapshot.csv", dtype={"code": str})
det = snap.rename(columns=COLUMN_LABELS)
det = det[["股票代码", "股票名称", "上市板块", "证监会行业", "最新价(元)", "涨跌幅(%)",
           "成交额(亿元)", "成交量(万手)", "换手率(%)", "振幅(%)",
           "市盈率(TTM)", "市净率", "流通市值(亿元)", "总市值(亿元)"]]
det = det.sort_values("成交额(亿元)", ascending=False)
ws = wb.create_sheet("全市场明细")
write_df(ws, det, f"全市场明细（{len(det):,} 只，按成交额降序）",
         "可用于自行复核与二次筛选；市盈率为负表示亏损",
         pct_cols=("涨跌幅(%)", "换手率(%)", "振幅(%)"))

for sheet in wb.worksheets:
    sheet.sheet_view.showGridLines = False

wb.save(XLSX)
print(f"已保存 {XLSX}")
print("工作表:", wb.sheetnames)
