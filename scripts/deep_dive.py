"""Deep-dive on representative stocks: technicals + fundamentals.

Outputs:
  data/deep/tech.csv
  data/deep/fin_<code>.csv
  data/deep/summary.csv
"""
from __future__ import annotations

import pathlib
import sys

import akshare as ak
import numpy as np
import pandas as pd

from paths import DATA  # noqa: E402
from ashare_data import kline  # noqa: E402

OUT = DATA / "deep"
OUT.mkdir(parents=True, exist_ok=True)

STOCKS = {
    "300308": ("中际旭创", "AI算力/光模块"),
    "300502": ("新易盛", "AI算力/光模块"),
    "300750": ("宁德时代", "动力电池"),
    "600519": ("贵州茅台", "白酒"),
    "688981": ("中芯国际", "半导体制造"),
    "002594": ("比亚迪", "新能源车"),
    "600015": ("华夏银行", "银行/红利"),
    "000001": ("平安银行", "银行/红利"),
}

KEY_ROWS = [
    "归母净利润",
    "营业总收入",
    "基本每股收益",
    "净资产收益率(ROE)",
    "毛利率",
    "销售净利率",
    "资产负债率",
    "经营现金流量净额",
    "归属母公司净利润增长率",
    "营业总收入增长率",
    "商誉",
]


def technicals(code: str) -> dict:
    bars = pd.DataFrame(kline(code, start="2024-01-01", adj="qfq"))
    bars.to_csv(OUT / f"kline_{code}.csv", index=False, encoding="utf-8-sig")
    c = bars["close"]
    last = float(c.iloc[-1])

    def ret(n):
        return round((last / c.iloc[-1 - n] - 1) * 100, 2) if len(c) > n else np.nan

    hi250 = float(c.tail(250).max())
    lo250 = float(c.tail(250).min())
    r = c.pct_change().dropna()

    d = c.diff()
    gain = d.clip(lower=0).rolling(14).mean()
    loss = (-d.clip(upper=0)).rolling(14).mean()
    rs = gain / loss.replace(0, np.nan)
    rsi = float((100 - 100 / (1 + rs)).iloc[-1])

    return {
        "code": code,
        "close": last,
        "last_date": bars["date"].iloc[-1],
        "ret_5d": ret(5),
        "ret_20d": ret(20),
        "ret_60d": ret(60),
        "ret_120d": ret(120),
        "ret_250d": ret(250),
        "ma20": round(float(c.rolling(20).mean().iloc[-1]), 2),
        "ma60": round(float(c.rolling(60).mean().iloc[-1]), 2),
        "ma120": round(float(c.rolling(120).mean().iloc[-1]), 2),
        "above_ma20": last > float(c.rolling(20).mean().iloc[-1]),
        "above_ma60": last > float(c.rolling(60).mean().iloc[-1]),
        "drawdown_from_250d_high": round((last / hi250 - 1) * 100, 2),
        "range_pos_250d": round((last - lo250) / (hi250 - lo250) * 100, 1) if hi250 > lo250 else np.nan,
        "vol_60d_ann": round(float(r.tail(60).std()) * (252 ** 0.5) * 100, 1),
        "rsi14": round(rsi, 1),
        "max_drawdown_250d": round(float((c.tail(250) / c.tail(250).cummax() - 1).min()) * 100, 2),
    }


def fundamentals(code: str) -> pd.DataFrame:
    raw = ak.stock_financial_abstract(symbol=code)
    date_cols = [c for c in raw.columns if str(c).isdigit() and len(str(c)) == 8]
    date_cols = sorted(date_cols, reverse=True)[:6]
    sub = raw[raw["指标"].isin(KEY_ROWS)][["指标"] + date_cols].drop_duplicates("指标")
    out = sub.set_index("指标").T
    out.index.name = "报告期"
    out = out.apply(pd.to_numeric, errors="coerce")
    # scale 元 -> 亿元 for the absolute magnitude items
    for col in ["归母净利润", "营业总收入", "经营现金流量净额", "商誉"]:
        if col in out.columns:
            out[col] = (out[col] / 1e8).round(2)
    out.to_csv(OUT / f"fin_{code}.csv", encoding="utf-8-sig")
    return out


snap = pd.read_csv(DATA / "snapshot.csv", dtype={"code": str}).drop_duplicates("code")
snap = snap.set_index("code")

tech_rows, fin_summary = [], []
for code, (name, theme) in STOCKS.items():
    try:
        t = technicals(code)
        s = snap.loc[code] if code in snap.index else None
        if s is not None:
            t.update(
                {
                    "name": name,
                    "theme": theme,
                    "pct_chg_today": s["pct_chg"],
                    "pe": s["pe"],
                    "pb": s["pb"],
                    "circ_mv_yi": s["circ_mv_yi"],
                    "turnover": s["turnover"],
                    "amount_yi": s["amount_yi"],
                }
            )
        tech_rows.append(t)
        print(f"[OK] {code} {name}")
    except Exception as e:
        print(f"[FAIL] {code} {name}: {type(e).__name__}: {str(e)[:90]}")
        continue

    try:
        f = fundamentals(code)
        fin_summary.append(
            {
                "code": code,
                "name": name,
                "latest_period": f.index[0],
                "归母净利润(亿)": f.iloc[0].get("归母净利润"),
                "营业总收入(亿)": f.iloc[0].get("营业总收入"),
                "ROE": f.iloc[0].get("净资产收益率(ROE)"),
                "毛利率": f.iloc[0].get("毛利率"),
                "销售净利率": f.iloc[0].get("销售净利率"),
                "资产负债率": f.iloc[0].get("资产负债率"),
                "净利润同比": f.iloc[0].get("归属母公司净利润增长率"),
                "营收同比": f.iloc[0].get("营业总收入增长率"),
                "经营现金流(亿)": f.iloc[0].get("经营现金流量净额"),
            }
        )
        print(f"     财务 {f.index[0]}: 净利 {fin_summary[-1]['归母净利润(亿)']}亿")
    except Exception as e:
        print(f"     财务 FAIL: {type(e).__name__}: {str(e)[:90]}")

pd.DataFrame(tech_rows).to_csv(OUT / "tech.csv", index=False, encoding="utf-8-sig")
pd.DataFrame(fin_summary).to_csv(OUT / "summary.csv", index=False, encoding="utf-8-sig")

print("\n=== 技术面 ===")
print(
    pd.DataFrame(tech_rows)[
        ["code", "name", "close", "pct_chg_today", "ret_20d", "ret_250d",
         "drawdown_from_250d_high", "rsi14", "pe", "pb"]
    ].to_string(index=False)
)
print("\n=== 基本面 ===")
print(pd.DataFrame(fin_summary).to_string(index=False))
