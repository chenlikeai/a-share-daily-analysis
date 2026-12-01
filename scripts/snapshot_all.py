"""Fetch a full-market realtime snapshot via Tencent batch quotes -> data/snapshot.csv"""
from __future__ import annotations

import pathlib
import sys
import time

import pandas as pd

from paths import DATA  # noqa: E402
from ashare_data import snapshot  # noqa: E402

DATA.mkdir(parents=True, exist_ok=True)

uni = pd.read_csv(DATA / "universe.csv", dtype={"code": str})
codes = uni["code"].tolist()
print(f"universe {len(codes)} 只, 分批抓取 ...")

rows: list[dict] = []
BATCH = 60
for i in range(0, len(codes), BATCH):
    part = codes[i : i + BATCH]
    try:
        rows.extend(snapshot(part))
    except Exception as e:
        print(f"  batch {i} 失败: {type(e).__name__}")
    if i % 600 == 0:
        print(f"  {i}/{len(codes)} -> {len(rows)} 条")
    time.sleep(0.25)

snap = pd.DataFrame(rows)
print(f"\n抓取 {len(snap)} 条")

snap = snap.merge(
    uni[["code", "exchange", "board", "industry"]], on="code", how="left"
).drop_duplicates(subset="code")

# derive useful columns
snap["amount_yi"] = (snap["amount"] / 10000).round(2)      # 成交额: 万元 -> 亿元
snap["volume_wan_shou"] = (snap["volume"] / 10000).round(2)  # 手 -> 万手
snap["circ_mv_yi"] = snap["float_mktcap"]
snap["total_mv_yi"] = snap["total_mktcap"]

snap = snap.sort_values("amount_yi", ascending=False)
snap.to_csv(DATA / "snapshot.csv", index=False, encoding="utf-8-sig")

print(f"有效报价 {len(snap)} 只, 保存 data/snapshot.csv")
print(f"总成交额 {snap['amount_yi'].sum():.0f} 亿元")
print(f"上涨 {(snap['pct_chg'] > 0).sum()} / 下跌 {(snap['pct_chg'] < 0).sum()} / 平 {(snap['pct_chg'] == 0).sum()}")
print("\n成交额 Top 5:")
print(snap.head(5)[["code", "name", "price", "pct_chg", "amount_yi", "pe"]].to_string())
