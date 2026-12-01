import pathlib

import pandas as pd

from paths import DATA as D  # noqa: E402

print("=== 指数复盘全字段 ===")
idx = pd.read_csv(D / "index_summary.csv")
pd.set_option("display.width", 250)
print(idx.drop(columns=["bars"]).to_string(index=False))

print("\n=== 同花顺板块聚合 ===")
t = pd.read_csv(D / "industry_ths.csv")
print("板块数", len(t))
print("上涨板块", (t["涨跌幅"] > 0).sum(), "下跌板块", (t["涨跌幅"] < 0).sum())
print("净流入合计(亿)", round(t["净流入"].sum(), 2))
print("成交额合计(亿)", round(t["总成交额"].sum(), 2))
print("\n净流出前 8:")
print(t.nsmallest(8, "净流入")[["板块", "涨跌幅", "净流入", "总成交额", "上涨家数", "下跌家数"]].to_string(index=False))
print("\n成交额前 8 板块:")
print(t.nlargest(8, "总成交额")[["板块", "涨跌幅", "总成交额", "净流入", "上涨家数", "下跌家数"]].to_string(index=False))

print("\n=== 低估候选行业分布（按板块） ===")
v = pd.read_csv(D / "analysis" / "value_candidates.csv", dtype={"code": str})
print(v["board"].value_counts().to_string())
print("\nPE 分布:", v["pe"].describe()[["min", "50%", "max"]].to_dict())
print("PB 分布:", v["pb"].describe()[["min", "50%", "max"]].to_dict())

print("\n=== 异动榜 Top 10 ===")
m = pd.read_csv(D / "analysis" / "active_movers.csv", dtype={"code": str})
print(m.head(10)[["code", "name", "price", "pct_chg", "turnover", "amount_yi", "pe", "circ_mv_yi"]].to_string(index=False))

print("\n=== 成交额榜 Top 12 ===")
a = pd.read_csv(D / "analysis" / "top_amount.csv", dtype={"code": str})
print(a.head(12)[["code", "name", "price", "pct_chg", "amount_yi", "turnover", "pe", "circ_mv_yi"]].to_string(index=False))

print("\n=== 破净盈利 Top 10 ===")
b = pd.read_csv(D / "analysis" / "below_book_profitable.csv", dtype={"code": str})
print(b.head(10)[["code", "name", "price", "pb", "pe", "circ_mv_yi"]].to_string(index=False))

print("\n=== 涨跌幅分布 ===")
s = pd.read_csv(D / "snapshot.csv", dtype={"code": str})
print(s["pct_chg"].describe().round(2).to_string())
print("跌幅超过9%:", (s["pct_chg"] <= -9).sum(), " 跌幅超过5%:", (s["pct_chg"] <= -5).sum())
print("涨幅超过5%:", (s["pct_chg"] >= 5).sum())
