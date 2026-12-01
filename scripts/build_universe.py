"""Build the full A-share universe -> data/universe.csv

Sources (all exchange official / non-Eastmoney):
  上交所 stock_info_sh_name_code
  深交所 stock_info_sz_name_code
  北交所 stock_info_bj_name_code
"""
from __future__ import annotations

import pathlib
import re

import akshare as ak
import pandas as pd

from paths import DATA as OUT  # noqa: E402
OUT.mkdir(parents=True, exist_ok=True)


def clean_code(s) -> str | None:
    s = str(s).strip()
    s = re.sub(r"\D", "", s)
    return s.zfill(6) if len(s) == 6 else None


def clean_name(s) -> str:
    return str(s).replace("\u3000", "").replace(" ", "").strip()


def shares(v) -> float | None:
    try:
        return float(str(v).replace(",", ""))
    except (TypeError, ValueError):
        return None


rows: list[dict] = []

# ---- Shanghai (main board + STAR market) ----------------------------------
for sym, board in [("主板A股", "沪主板"), ("科创板", "科创板")]:
    sh = ak.stock_info_sh_name_code(symbol=sym)
    for _, r in sh.iterrows():
        code = clean_code(r["证券代码"])
        if not code:
            continue
        rows.append(
            {
                "code": code,
                "name": clean_name(r["证券简称"]),
                "exchange": "上交所",
                "board": board,
                "industry": None,
                "total_shares": None,
                "float_shares": None,
                "list_date": str(r.get("上市日期", "")),
            }
        )

# ---- Shenzhen -------------------------------------------------------------
sz = ak.stock_info_sz_name_code()
for _, r in sz.iterrows():
    code = clean_code(r["A股代码"])
    if not code:
        continue
    board = str(r.get("板块", ""))
    if not board or board == "nan":
        board = "创业板" if code.startswith("30") else "深主板"
    rows.append(
        {
            "code": code,
            "name": clean_name(r["A股简称"]),
            "exchange": "深交所",
            "board": board,
            "industry": str(r.get("所属行业", "")) or None,
            "total_shares": shares(r.get("A股总股本")),
            "float_shares": shares(r.get("A股流通股本")),
            "list_date": str(r.get("A股上市日期", "")),
        }
    )

# ---- Beijing --------------------------------------------------------------
bj = ak.stock_info_bj_name_code()
for _, r in bj.iterrows():
    code = clean_code(r["证券代码"])
    if not code:
        continue
    rows.append(
        {
            "code": code,
            "name": clean_name(r["证券简称"]),
            "exchange": "北交所",
            "board": "北交所",
            "industry": str(r.get("所属行业", "")) or None,
            "total_shares": shares(r.get("总股本")),
            "float_shares": shares(r.get("流通股本")),
            "list_date": str(r.get("上市日期", "")),
        }
    )

df = pd.DataFrame(rows).drop_duplicates(subset="code", keep="first")
df = df[df["name"].str.len() > 0]
# drop B-shares / delisted oddities
df = df[~df["name"].str.startswith(("退市",))]

df.to_csv(OUT / "universe.csv", index=False, encoding="utf-8-sig")
print(f"universe: {len(df)} 只")
print(df.groupby(["exchange", "board"]).size().to_string())
print("\n行业字段非空:", df["industry"].notna().sum())
print(df.head(3).to_string())
