"""Fetch index history + THS industry board snapshot -> data/

Outputs:
  data/index_daily/<name>.csv
  data/index_summary.csv
  data/industry_ths.csv
"""
from __future__ import annotations

import pathlib
import sys

import pandas as pd

from paths import DATA  # noqa: E402
from ashare_data import INDEXES, kline  # noqa: E402

(DATA / "index_daily").mkdir(parents=True, exist_ok=True)


def tech(bars: pd.DataFrame) -> dict:
    c = bars["close"]
    out = {"bars": len(bars), "last_date": bars["date"].iloc[-1], "close": c.iloc[-1]}

    def ret(n):
        return round((c.iloc[-1] / c.iloc[-1 - n] - 1) * 100, 2) if len(c) > n else None

    for n, label in [(1, "d1"), (5, "d5"), (20, "d20"), (60, "d60"), (120, "d120"), (250, "d250")]:
        out[f"ret_{label}"] = ret(n)

    for n in (5, 10, 20, 60, 120, 250):
        out[f"ma{n}"] = round(c.rolling(n).mean().iloc[-1], 2) if len(c) >= n else None

    out["above_ma20"] = bool(out["ma20"] and c.iloc[-1] > out["ma20"])
    out["above_ma60"] = bool(out["ma60"] and c.iloc[-1] > out["ma60"])

    # annualised volatility over last 60 bars
    r = c.pct_change().dropna()
    out["vol_60d_ann"] = round(r.tail(60).std() * (252 ** 0.5) * 100, 1) if len(r) >= 60 else None

    # drawdown from 250-day high
    hi = c.tail(250).max()
    out["dd_from_250d_high"] = round((c.iloc[-1] / hi - 1) * 100, 2)

    # where does today's close sit within the 250-day range (0=low,100=high)
    lo = c.tail(250).min()
    out["range_pos_250d"] = round((c.iloc[-1] - lo) / (hi - lo) * 100, 1) if hi > lo else None

    # RSI14
    d = c.diff()
    gain = d.clip(lower=0).rolling(14).mean()
    loss = (-d.clip(upper=0)).rolling(14).mean()
    rs = gain / loss.replace(0, pd.NA)
    out["rsi14"] = round(float((100 - 100 / (1 + rs)).iloc[-1]), 1)
    return out


summary = []
for name, sym in INDEXES.items():
    try:
        bars = pd.DataFrame(kline(sym, start="2024-01-01", adj="none"))
        if bars.empty:
            print(f"[空] {name}")
            continue
        bars.to_csv(DATA / "index_daily" / f"{name}.csv", index=False, encoding="utf-8-sig")
        row = {"name": name, **tech(bars)}
        summary.append(row)
        print(f"[OK] {name}: {len(bars)} 根, 收 {row['close']}, 20日 {row['ret_d20']}%")
    except Exception as e:
        print(f"[FAIL] {name}: {type(e).__name__}: {str(e)[:100]}")

pd.DataFrame(summary).to_csv(DATA / "index_summary.csv", index=False, encoding="utf-8-sig")

# ---- THS industry boards --------------------------------------------------
import akshare as ak  # noqa: E402

try:
    ths = ak.stock_board_industry_summary_ths()
    ths.to_csv(DATA / "industry_ths.csv", index=False, encoding="utf-8-sig")
    print(f"\n[OK] 同花顺行业板块 {len(ths)} 个")
    print(ths.head(3).to_string())
except Exception as e:
    print(f"[FAIL] THS 行业: {type(e).__name__}: {str(e)[:150]}")
