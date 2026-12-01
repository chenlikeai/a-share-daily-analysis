"""Screening + statistics over the full-market snapshot.

Outputs to data/analysis/*.csv and data/summary.json
"""
from __future__ import annotations

import json
import pathlib

import numpy as np
import pandas as pd

import os  # noqa: E402

from paths import DATA, TRADE_DATE  # noqa: E402
OUT = DATA / "analysis"
OUT.mkdir(parents=True, exist_ok=True)

snap = pd.read_csv(DATA / "snapshot.csv", dtype={"code": str})
uni = pd.read_csv(DATA / "universe.csv", dtype={"code": str})
snap = snap.drop_duplicates(subset="code")

# ---- data hygiene --------------------------------------------------------
snap["is_st"] = snap["name"].str.contains("ST", na=False)
snap["pct_chg"] = pd.to_numeric(snap["pct_chg"], errors="coerce")
snap = snap[snap["price"].notna() & (snap["price"] > 0)]
snap["pe"] = pd.to_numeric(snap["pe"], errors="coerce")
snap["pb"] = pd.to_numeric(snap["pb"], errors="coerce")
snap["turnover"] = pd.to_numeric(snap["turnover"], errors="coerce")

# 涨跌停判定（近似）：主板10%，创业板/科创板20%，北交所30%；主板ST 5%
LIMIT = {"沪主板": 10, "主板": 10, "创业板": 20, "科创板": 20, "北交所": 30}
snap["limit"] = snap["board"].map(LIMIT).fillna(10)
snap.loc[snap["is_st"] & snap["board"].isin(["沪主板", "主板"]), "limit"] = 5
snap["up_limit"] = snap["pct_chg"] >= snap["limit"] - 0.35
snap["down_limit"] = snap["pct_chg"] <= -(snap["limit"] - 0.35)


def save(df: pd.DataFrame, name: str):
    df.to_csv(OUT / f"{name}.csv", index=False, encoding="utf-8-sig")
    return df


summary: dict = {}
summary["trade_date"] = f"{TRADE_DATE[:4]}-{TRADE_DATE[4:6]}-{TRADE_DATE[6:]}"
summary["intraday"] = os.environ.get("ASHARE_INTRADAY") == "1"
summary["n_stocks"] = int(len(snap))
summary["total_amount_yi"] = round(float(snap["amount_yi"].sum()), 1)
summary["advancers"] = int((snap["pct_chg"] > 0).sum())
summary["decliners"] = int((snap["pct_chg"] < 0).sum())
summary["unchanged"] = int((snap["pct_chg"] == 0).sum())
summary["up_limit"] = int(snap["up_limit"].sum())
summary["down_limit"] = int(snap["down_limit"].sum())
summary["median_pct"] = round(float(snap["pct_chg"].median()), 2)
summary["mean_pct"] = round(float(snap["pct_chg"].mean()), 2)
summary["pct_above_ma_like"] = None

# 涨跌家数比
summary["adv_dec_ratio"] = round(summary["advancers"] / max(summary["decliners"], 1), 3)

# ---- breadth by board ----------------------------------------------------
board = (
    snap.groupby("board")
    .agg(
        n=("code", "size"),
        amount_yi=("amount_yi", "sum"),
        adv=("pct_chg", lambda s: int((s > 0).sum())),
        dec=("pct_chg", lambda s: int((s < 0).sum())),
        up_lim=("up_limit", "sum"),
        down_lim=("down_limit", "sum"),
        median_pct=("pct_chg", "median"),
        mean_pct=("pct_chg", "mean"),
    )
    .round(2)
    .reset_index()
    .sort_values("amount_yi", ascending=False)
)
save(board, "breadth_by_board")

# ---- gainers / losers ----------------------------------------------------
cols = ["code", "name", "board", "price", "pct_chg", "amount_yi", "turnover", "pe", "pb", "circ_mv_yi"]
tradable = snap[~snap["is_st"]]
save(
    tradable.nlargest(30, "pct_chg")[cols].round(2),
    "top_gainers",
)
save(
    snap.nsmallest(30, "pct_chg")[cols].round(2),
    "top_losers",
)

# ---- turnover leaders ----------------------------------------------------
save(
    snap.nlargest(40, "amount_yi")[cols + ["limit"]].round(2),
    "top_amount",
)
save(
    snap.nlargest(30, "turnover")[cols].round(2),
    "top_turnover",
)

# ---- valuation ----------------------------------------------------------
pe_valid = snap[(snap["pe"] > 0) & (snap["pe"] < 300)]
summary["pe_median"] = round(float(pe_valid["pe"].median()), 2)
summary["pb_median"] = round(float(snap.loc[snap["pb"] > 0, "pb"].median()), 2)
summary["pe_p25"] = round(float(pe_valid["pe"].quantile(0.25)), 2)
summary["pe_p75"] = round(float(pe_valid["pe"].quantile(0.75)), 2)
summary["n_below_book"] = int((snap["pb"] < 1).sum())
summary["pct_below_book"] = round(float((snap["pb"] < 1).mean() * 100), 1)

# 低估值：PE 0-15、PB<1.5、市值>=100亿、非ST、非银行地产也可保留
value = snap[
    (~snap["is_st"])
    & (snap["pe"] > 0)
    & (snap["pe"] <= 15)
    & (snap["pb"] > 0)
    & (snap["pb"] < 1.5)
    & (snap["circ_mv_yi"] >= 100)
].copy()
value = value.sort_values("pe")
save(value[cols + ["limit"]].round(2), "value_candidates")
summary["n_value_candidates"] = int(len(value))

# 破净且盈利
net_net = snap[(snap["pb"] < 1) & (snap["pe"] > 0) & (~snap["is_st"]) & (snap["circ_mv_yi"] >= 50)]
save(net_net.sort_values("pb")[cols].round(2), "below_book_profitable")
summary["n_below_book_profitable"] = int(len(net_net))

# ---- momentum / 异动 ----------------------------------------------------
movers = snap[
    (~snap["is_st"]) & (snap["turnover"] > 8) & (snap["pct_chg"] > 5) & (snap["amount_yi"] > 3)
]
save(movers.sort_values("pct_chg", ascending=False)[cols].round(2), "active_movers")
summary["n_active_movers"] = int(len(movers))

# ---- size distribution ---------------------------------------------------
bins = [0, 30, 50, 100, 300, 1000, 1e9]
labels = ["<30亿", "30-50亿", "50-100亿", "100-300亿", "300-1000亿", ">1000亿"]
snap["size_bucket"] = pd.cut(snap["circ_mv_yi"], bins=bins, labels=labels)
size = (
    snap.groupby("size_bucket", observed=False)
    .agg(
        n=("code", "size"),
        amount_yi=("amount_yi", "sum"),
        median_pct=("pct_chg", "median"),
        pe_median=("pe", lambda s: float(s[(s > 0) & (s < 300)].median())),
    )
    .round(2)
    .reset_index()
)
save(size, "size_distribution")

# ---- 行业（交易所口径，仅深/北提供） -------------------------------------
ind = snap[snap["industry"].notna()].copy()
ind["industry"] = ind["industry"].str.replace(r"^[A-Z]\s*", "", regex=True)
ind_stat = (
    ind.groupby("industry")
    .agg(n=("code", "size"), amount_yi=("amount_yi", "sum"), median_pct=("pct_chg", "median"))
    .round(2)
    .reset_index()
    .sort_values("amount_yi", ascending=False)
)
save(ind_stat.head(30), "industry_csrc")

summary["industries_csrc"] = int(ind_stat.shape[0])

with open(DATA / "summary.json", "w", encoding="utf-8") as f:
    json.dump(summary, f, ensure_ascii=False, indent=2)

print(json.dumps(summary, ensure_ascii=False, indent=2))
print("\n--- 板块宽度 ---")
print(board.to_string(index=False))
print("\n--- 市值分层 ---")
print(size.to_string(index=False))
print(f"\n低估值候选 {len(value)} 只, 破净 {summary['n_below_book']} 只")
print("\n低估值前 10:")
print(value.head(10)[["code", "name", "price", "pe", "pb", "circ_mv_yi"]].to_string(index=False))
