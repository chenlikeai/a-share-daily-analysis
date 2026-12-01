"""Strict verification: header naming, row counts, and cell-by-cell value checks."""
from __future__ import annotations

import json
import pathlib
import re
import sys

import pandas as pd
from openpyxl import load_workbook

from paths import DATA, REPORT_DIR, OUT_SUFFIX, TRADE_DATE  # noqa: E402

XLSX = REPORT_DIR / f"A股市场全景分析_{TRADE_DATE}{OUT_SUFFIX}.xlsx"
wb = load_workbook(XLSX, data_only=False)
problems: list[str] = []
checked = 0

CJK = re.compile(r"[\u4e00-\u9fff]")


def header_map(ws, header_row: int) -> dict[str, int]:
    return {
        ws.cell(row=header_row, column=c).value: c
        for c in range(1, ws.max_column + 1)
        if ws.cell(row=header_row, column=c).value is not None
    }


def find_row(ws, first_col_value: str) -> int | None:
    for r in range(1, ws.max_row + 1):
        if ws.cell(row=r, column=1).value == first_col_value:
            return r
    return None


def block_len(ws, hr: int) -> int:
    """Count contiguous non-empty rows starting right after the header row."""
    r = hr + 1
    while r <= ws.max_row and ws.cell(row=r, column=1).value not in (None, ""):
        r += 1
    return r - hr - 1


def compare(src: pd.DataFrame, ws, hr: int, pairs: list[tuple[str, str]], label: str):
    """pairs: (src_column, sheet_column)"""
    global checked
    hm = header_map(ws, hr)
    for src_col, sh_col in pairs:
        if sh_col not in hm:
            problems.append(f"{label}: 表头缺少 {sh_col}")
            continue
        c = hm[sh_col]
        for i in range(len(src)):
            got = ws.cell(row=hr + 1 + i, column=c).value
            want = src.iloc[i][src_col]
            if isinstance(want, float) and pd.isna(want):
                want = None
            elif hasattr(want, "item"):
                want = want.item()
            same = (got is None and want is None) or (
                isinstance(got, (int, float)) and isinstance(want, (int, float))
                and abs(got - want) < 1e-6
            ) or str(got) == str(want)
            if not same:
                problems.append(f"{label}[行{i+1}, {sh_col}]: {got!r} != {want!r}")
                break
            checked += 1


def check_headers(ws, hr: int, label: str):
    """No database-style column names: every header must be Chinese and underscore-free."""
    for c in range(1, ws.max_column + 1):
        v = ws.cell(row=hr, column=c).value
        if v is None:
            continue
        s = str(v)
        if "_" in s:
            problems.append(f"{label}: 表头含下划线「{s}」")
        if not CJK.search(s) and s not in ("MA20", "MA60", "MA120", "RSI(14)"):
            problems.append(f"{label}: 表头非中文「{s}」")


def check_sheet(sheet: str, src: pd.DataFrame, first_col_value: str,
                pairs: list[tuple[str, str]]):
    ws = wb[sheet]
    hr = find_row(ws, first_col_value)
    if hr is None:
        problems.append(f"{sheet}: 找不到表头首列 {first_col_value}")
        return
    n = block_len(ws, hr)
    ok = n == len(src)
    print(f"{sheet:<10} 表头行={hr:<2} 数据行={n:<5} 源={len(src):<5} {'OK' if ok else 'MISMATCH'}")
    if not ok:
        problems.append(f"{sheet}: 行数 {n} != {len(src)}")
    check_headers(ws, hr, sheet)
    compare(src, ws, hr, pairs, sheet)


s = json.loads((DATA / "summary.json").read_text(encoding="utf-8"))
overview = pd.DataFrame(
    [("交易日", s["trade_date"]), ("样本股票数", s["n_stocks"]),
     ("总成交额(亿元)", s["total_amount_yi"]), ("上涨家数", s["advancers"]),
     ("下跌家数", s["decliners"]), ("平盘家数", s["unchanged"]),
     ("涨跌家数比", s["adv_dec_ratio"]), ("涨停家数(近似)", s["up_limit"]),
     ("跌停家数(近似)", s["down_limit"]), ("涨跌幅中位数(%)", s["median_pct"]),
     ("涨跌幅均值(%)", s["mean_pct"]), ("市盈率中位数", s["pe_median"]),
     ("市盈率25分位", s["pe_p25"]), ("市盈率75分位", s["pe_p75"]),
     ("市净率中位数", s["pb_median"]), ("破净股数量", s["n_below_book"]),
     ("破净股占比(%)", s["pct_below_book"]),
     ("低估值候选(PE≤15,PB<1.5,≥100亿)", s["n_value_candidates"]),
     ("破净且盈利(≥50亿)", s["n_below_book_profitable"]),
     ("高换手异动股", s["n_active_movers"])],
    columns=["指标", "数值"],
)
check_sheet("市场总览", overview, "指标", [("指标", "指标"), ("数值", "数值")])

ws = wb["市场总览"]
for first, expect in [("上市板块", 5), ("流通市值区间", 6)]:
    hr = find_row(ws, first)
    if hr is None:
        problems.append(f"市场总览: 缺子表 {first}")
        continue
    n = block_len(ws, hr)
    print(f"市场总览/{first:<10} 数据行={n:<4} 期望={expect} {'OK' if n == expect else 'MISMATCH'}")
    if n != expect:
        problems.append(f"市场总览/{first}: {n} != {expect}")
    check_headers(ws, hr, f"市场总览/{first}")

idx = pd.read_csv(DATA / "index_summary.csv")
check_sheet("指数复盘", idx, "指数名称",
            [("name", "指数名称"), ("close", "收盘点位"), ("ret_d1", "日涨跌(%)"),
             ("ret_d20", "近20日涨跌(%)"), ("ret_d250", "近250日涨跌(%)"),
             ("rsi14", "RSI(14)")])

ths = (
    pd.read_csv(DATA / "industry_ths.csv")
    .drop(columns=["序号"], errors="ignore")
    # 与 build_excel.py 的排序保持一致，否则逐行比对会整体错位
    .sort_values("涨跌幅", ascending=False)
)
check_sheet("行业板块", ths, "行业板块",
            [("板块", "行业板块"), ("涨跌幅", "涨跌幅(%)"), ("总成交额", "成交额(亿元)"),
             ("净流入", "净流入(亿元)"), ("领涨股", "领涨股")])

LIST_PAIRS = [("code", "股票代码"), ("name", "股票名称"), ("price", "最新价(元)"),
              ("pct_chg", "涨跌幅(%)"), ("amount_yi", "成交额(亿元)"),
              ("turnover", "换手率(%)"), ("pe", "市盈率(TTM)"), ("pb", "市净率")]
for sheet, csv in [
    ("涨幅榜", "top_gainers"), ("跌幅榜", "top_losers"),
    ("成交额榜", "top_amount"), ("换手率榜", "top_turnover"),
    ("异动榜", "active_movers"), ("低估值", "value_candidates"),
    ("破净盈利", "below_book_profitable"),
]:
    src = pd.read_csv(DATA / "analysis" / f"{csv}.csv", dtype={"code": str})
    check_sheet(sheet, src, "股票代码", LIST_PAIRS)

tech = pd.read_csv(DATA / "deep" / "tech.csv", dtype={"code": str})
check_sheet("个股技术面", tech, "股票代码",
            [("code", "股票代码"), ("name", "股票名称"), ("close", "收盘价(元)"),
             ("pct_chg_today", "当日涨跌(%)"), ("ret_20d", "近20日涨跌(%)"),
             ("drawdown_from_250d_high", "距250日高点(%)"), ("rsi14", "RSI(14)"),
             ("pe", "市盈率(TTM)"), ("pb", "市净率")])

ws = wb["个股财务"]
hr = find_row(ws, "股票代码")
n = block_len(ws, hr)
hm = header_map(ws, hr)
print(f"{'个股财务':<10} 数据行={n:<5} 期望=48  {'OK' if n == 48 else 'MISMATCH'}")
if n != 48:
    problems.append(f"个股财务: {n} != 48")
check_headers(ws, hr, "个股财务")
for code in ["300308", "600519", "000001"]:
    f = pd.read_csv(DATA / "deep" / f"fin_{code}.csv")
    want = round(float(f.iloc[0]["归母净利润"]), 2)
    row = next((r for r in range(hr + 1, ws.max_row + 1)
                if ws.cell(row=r, column=1).value == code), None)
    got = ws.cell(row=row, column=hm["归母净利润(亿元)"]).value if row else None
    ok = got is not None and abs(got - want) < 0.02
    print(f"  财务 {code} 归母净利润(亿元) {got} == {want} -> {'OK' if ok else 'MISMATCH'}")
    if not ok:
        problems.append(f"个股财务 {code}: {got} != {want}")

det = pd.read_csv(DATA / "snapshot.csv", dtype={"code": str}).sort_values("amount_yi", ascending=False)
check_sheet("全市场明细", det, "股票代码",
            [("code", "股票代码"), ("name", "股票名称"), ("price", "最新价(元)"),
             ("pct_chg", "涨跌幅(%)"), ("amount_yi", "成交额(亿元)"),
             ("pe", "市盈率(TTM)"), ("pb", "市净率")])

print(f"\n逐格比对单元格数: {checked}")
print("\n=== 结果 ===")
if problems:
    for p in problems[:25]:
        print(" PROBLEM:", p)
    print(f" 共 {len(problems)} 项")
else:
    print(" 全部通过：表头命名（无数据库式列名）+ 结构/行数 + 逐行数值比对 均一致")

# 非零退出码让 CI / 自动化能判定失败，而不是只看打印。
sys.exit(1 if problems else 0)
