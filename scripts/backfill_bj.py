"""Backfill Beijing Stock Exchange quotes into data/snapshot.csv"""
from __future__ import annotations

import pathlib
import sys
import time

import pandas as pd

from paths import DATA  # noqa: E402
import ashare_data as ad  # noqa: E402

uni = pd.read_csv(DATA / "universe.csv", dtype={"code": str})
snap = pd.read_csv(DATA / "snapshot.csv", dtype={"code": str})

bj = uni[uni["exchange"] == "北交所"]["code"].tolist()
print(f"北交所 {len(bj)} 只, 补抓 ...")

rows = []
for i in range(0, len(bj), 60):
    part = bj[i : i + 60]
    try:
        rows.extend(ad.snapshot(part))
    except Exception as e:
        print(f"  batch {i} 失败 {type(e).__name__}")
    time.sleep(0.2)

new = pd.DataFrame(rows)
print(f"补到 {len(new)} 条")

if not new.empty:
    new = new.merge(
        uni[["code", "exchange", "board", "industry"]], on="code", how="left"
    ).drop_duplicates(subset="code")
    new["amount_yi"] = (new["amount"] / 10000).round(2)
    new["volume_wan_shou"] = (new["volume"] / 10000).round(2)
    new["circ_mv_yi"] = new["float_mktcap"]
    new["total_mv_yi"] = new["total_mktcap"]

    combined = pd.concat(
        [snap[~snap["code"].isin(new["code"])], new], ignore_index=True
    ).sort_values("amount_yi", ascending=False)
    combined.to_csv(DATA / "snapshot.csv", index=False, encoding="utf-8-sig")
    print(f"合并后 {len(combined)} 只")
    print(f"总成交额 {combined['amount_yi'].sum():.0f} 亿元")
    print(
        f"上涨 {(combined['pct_chg'] > 0).sum()} / "
        f"下跌 {(combined['pct_chg'] < 0).sum()} / 平 {(combined['pct_chg'] == 0).sum()}"
    )
