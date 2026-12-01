"""Fill any universe codes missing from snapshot.csv (generic top-up)."""
from __future__ import annotations

import pathlib
import sys
import time

import pandas as pd

from paths import DATA  # noqa: E402
import ashare_data as ad  # noqa: E402

uni = pd.read_csv(DATA / "universe.csv", dtype={"code": str})
snap = pd.read_csv(DATA / "snapshot.csv", dtype={"code": str})

missing = [c for c in uni["code"] if c not in set(snap["code"])]
print(f"universe {len(uni)}, snapshot {len(snap)}, 缺 {len(missing)} 只")

rows = []
for i in range(0, len(missing), 60):
    part = missing[i : i + 60]
    try:
        rows.extend(ad.snapshot(part))
    except Exception as e:
        print(f"  batch {i} 失败 {type(e).__name__}")
    time.sleep(0.2)

new = pd.DataFrame(rows)
print(f"补到 {len(new)} 条")
if new.empty:
    raise SystemExit(0)

new = new.merge(
    uni[["code", "exchange", "board", "industry"]], on="code", how="left"
).drop_duplicates("code")
new["amount_yi"] = (new["amount"] / 10000).round(2)
new["volume_wan_shou"] = (new["volume"] / 10000).round(2)
new["circ_mv_yi"] = new["float_mktcap"]
new["total_mv_yi"] = new["total_mktcap"]

# align columns with existing snapshot
for col in snap.columns:
    if col not in new.columns:
        new[col] = None
new = new[snap.columns]

combined = pd.concat([snap, new], ignore_index=True).drop_duplicates("code")
combined = combined.sort_values("amount_yi", ascending=False)
combined.to_csv(DATA / "snapshot.csv", index=False, encoding="utf-8-sig")

print(f"合并后 {len(combined)} 只 (universe {len(uni)})")
print(f"总成交额 {combined['amount_yi'].sum():.0f} 亿元")
print(
    f"上涨 {(combined['pct_chg'] > 0).sum()} / "
    f"下跌 {(combined['pct_chg'] < 0).sum()} / 平 {(combined['pct_chg'] == 0).sum()}"
)
print("\n板块分布:")
print(combined.groupby("board").size().to_string())
