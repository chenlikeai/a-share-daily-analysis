"""Audit the figures quoted in the Markdown report against the source data.

Usage
    python audit_report.py            # 打印核心指标 + 执行 report_checks.json 里的断言
    python audit_report.py --dump     # 只打印核心指标（写报告前先看数）

`report_checks.json` 放在 data/ 下，格式：

    [
      {"label": "样本数", "expr": "len(s)", "expected": 5581},
      {"label": "总成交额", "expr": "round(s.amount_yi.sum())", "expected": 13926, "tol": 1}
    ]

expr 的可用名字：s(全市场快照)、t(同花顺板块)、v(低估值候选)、A(所有 analysis 表)、
deep(个股技术面)、idx(指数复盘)、summary(总览 dict)、round/len/int/float/abs/min/max/sorted
"""
from __future__ import annotations

import json
import pathlib
import sys

import pandas as pd

from paths import DATA, TRADE_DATE  # noqa: E402

s = pd.read_csv(DATA / "snapshot.csv", dtype={"code": str}).drop_duplicates("code")
t = pd.read_csv(DATA / "industry_ths.csv")
v = pd.read_csv(DATA / "analysis" / "value_candidates.csv", dtype={"code": str})
deep = pd.read_csv(DATA / "deep" / "tech.csv", dtype={"code": str})
idx = pd.read_csv(DATA / "index_summary.csv")
summary = json.loads((DATA / "summary.json").read_text(encoding="utf-8"))

A: dict[str, pd.DataFrame] = {}
for p in sorted((DATA / "analysis").glob("*.csv")):
    A[p.stem] = pd.read_csv(p, dtype={"code": str})

# 归档数据集（用于报告里的跨日对照，例如 11-25 基线）
ARCH: dict[str, pd.DataFrame] = {}
for p in sorted((DATA.parent / "data_archive").glob("*/snapshot.csv")):
    ARCH[f"a{p.parent.name}"] = pd.read_csv(p, dtype={"code": str})
for p in sorted((DATA.parent / "data_archive").glob("*/industry_ths.csv")):
    ARCH[f"t{p.parent.name}"] = pd.read_csv(p)

NS = dict(
    s=s, t=t, v=v, A=A, deep=deep, idx=idx, summary=summary, ARCH=ARCH,
    round=round, len=len, int=int, float=float, abs=abs, min=min, max=max,
    sorted=sorted, pd=pd,
)

print(f"=== 核心指标（{summary.get('trade_date', TRADE_DATE)}"
      f"{' 盘中' if summary.get('intraday') else ' 收盘'}）===")
core = {
    "样本数": "len(s)",
    "上涨": "int((s.pct_chg > 0).sum())",
    "下跌": "int((s.pct_chg < 0).sum())",
    "平盘": "int((s.pct_chg == 0).sum())",
    "涨跌幅中位数": "round(float(s.pct_chg.median()), 2)",
    "总成交额(亿)": "round(float(s.amount_yi.sum()), 1)",
    "涨停(近似)": "int(A['top_amount'].shape[0] and (s.pct_chg >= 9.65).sum())",
    "破净数": "int((s.pb < 1).sum())",
    "板块上涨": "int((t['涨跌幅'] > 0).sum())",
    "板块下跌": "int((t['涨跌幅'] < 0).sum())",
    "板块净流出(亿)": "round(float(t['净流入'].sum()), 1)",
    "低估候选": "len(v)",
}
for k, e in core.items():
    try:
        print(f"  {k:<14}{eval(e, NS)}")
    except Exception as exc:  # noqa: BLE001
        print(f"  {k:<14}<计算失败: {type(exc).__name__}>")

spec_path = DATA / "report_checks.json"
if "--dump" in sys.argv or not spec_path.exists():
    if not spec_path.exists():
        print("\n（未找到 data/report_checks.json，跳过断言）")
    sys.exit(0)

spec = json.loads(spec_path.read_text(encoding="utf-8"))
print(f"\n=== 报告断言核对（{len(spec)} 项）===")
print(f"{'检查项':<26}{'实际':>14}{'报告':>14}  结果")
bad = 0
for item in spec:
    label = item["label"]
    want = item["expected"]
    tol = item.get("tol", 0)
    try:
        got = eval(item["expr"], NS)
    except Exception as exc:  # noqa: BLE001
        print(f"{label:<26}{'<err>':>14}{str(want):>14}  FAIL({type(exc).__name__})")
        bad += 1
        continue
    if isinstance(want, (int, float)) and isinstance(got, (int, float)):
        ok = abs(got - want) <= tol + 1e-9
    else:
        ok = str(got) == str(want)
    print(f"{label:<26}{str(got):>14}{str(want):>14}  {'OK' if ok else 'MISMATCH'}")
    if not ok:
        bad += 1

print(f"\n共 {len(spec)} 项，{bad} 项不一致")
sys.exit(1 if bad else 0)
