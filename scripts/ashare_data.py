"""A-share data access layer — no API key, no plugin required.

Design goal: stay off any single vendor's rate limiter.
  - realtime snapshot : Tencent qt.gtimg.cn   (batch, fast, stable)
                        fallback: Sina hq.sinajs.cn
  - daily/weekly bars : Tencent web.ifzq.gtimg.cn (qfq/hfq)
                        fallback: Eastmoney push2his (may be IP-limited)
  - rich fundamentals : akshare (installed), for financials / holders / flows

Public API
    snapshot(codes)                      -> list[dict]
    kline(code, start, end, freq, adj)    -> list[dict]
    market_index()                       -> list[dict]
"""

from __future__ import annotations

import json
import time
import urllib.request
from typing import Iterable, Sequence

UA = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64)"}


# --------------------------------------------------------------------------
# helpers
# --------------------------------------------------------------------------
def _get(url: str, ref: str | None = None, tries: int = 4, enc: str = "gbk") -> str:
    h = dict(UA)
    if ref:
        h["Referer"] = ref
    last = None
    for i in range(tries):
        try:
            req = urllib.request.Request(url, headers=h)
            with urllib.request.urlopen(req, timeout=20) as r:
                return r.read().decode(enc, "ignore")
        except Exception as e:
            last = e
            time.sleep(1.0 * (i + 1))
    raise RuntimeError(f"GET failed ({tries} tries): {url[:80]} -> {last}") from last


def to_tx(code: str) -> str:
    """600519 -> sh600519 ; 000001 -> sz000001 ; 899050 -> bj899050"""
    code = code.strip().lower()
    for p in ("sh", "sz", "bj"):
        if code.startswith(p):
            return code
    # Beijing exchange uses 43x / 83x / 87x / 92x — must be checked before SH
    if code.startswith(("43", "83", "87", "92")):
        return "bj" + code
    if code.startswith(("6", "5", "9")):
        return "sh" + code
    return "sz" + code


def to_secid(code: str) -> str:
    """Eastmoney secid form: 600519 -> 1.600519 ; 920xxx -> 0.920xxx."""
    c = code.strip()
    if "." in c:
        return c
    # 北交所 43x/83x/87x/92x 用 0. 前缀；沪市 6/5/9 用 1.
    if c.startswith(("43", "83", "87", "92")):
        return f"0.{c}"
    return f"1.{c}" if c.startswith(("6", "5", "9")) else f"0.{c}"


def _f(v, default=None):
    try:
        return float(v)
    except (TypeError, ValueError):
        return default


# --------------------------------------------------------------------------
# realtime snapshot
# --------------------------------------------------------------------------
def _snapshot_tencent(codes: Sequence[str]) -> list[dict]:
    q = ",".join(to_tx(c) for c in codes)
    txt = _get(f"https://qt.gtimg.cn/q={q}")
    out = []
    for line in txt.split(";"):
        if "~" not in line:
            continue
        p = line.split("~")
        if len(p) < 45:
            continue
        out.append(
            {
                "code": p[2],
                "name": p[1],
                "price": _f(p[3]),
                "prev_close": _f(p[4]),
                "open": _f(p[5]),
                "volume": _f(p[6]),          # 手
                "amount": _f(p[37]),         # 万元
                "high": _f(p[33]),
                "low": _f(p[34]),
                "chg": _f(p[31]),
                "pct_chg": _f(p[32]),
                "turnover": _f(p[38]),
                "pe": _f(p[39]),
                "amplitude": _f(p[43]),
                "float_mktcap": _f(p[44]),   # 亿
                "total_mktcap": _f(p[45]) if len(p) > 45 else None,
                "pb": _f(p[46]) if len(p) > 46 else None,
                "source": "tencent",
            }
        )
    return out


def _snapshot_sina(codes: Sequence[str]) -> list[dict]:
    q = ",".join(to_tx(c) for c in codes)
    txt = _get(f"https://hq.sinajs.cn/list={q}", ref="https://finance.sina.com.cn/")
    out = []
    for line in txt.split("\n"):
        if '="' not in line or len(line.split('="')[1]) < 5:
            continue
        ticker = line.split("=")[0].replace("var hq_str_", "").strip()
        f = line.split('="')[1].rstrip('";').split(",")
        price, prev = _f(f[3]), _f(f[2])
        pct = round((price / prev - 1) * 100, 2) if price and prev else None
        high, low = _f(f[4]), _f(f[5])
        vol_raw, amt_raw = _f(f[8]), _f(f[9])  # 股 / 元
        out.append(
            {
                "code": ticker[2:],
                "name": f[0],
                "price": price,
                "prev_close": prev,
                "open": _f(f[1]),
                "high": high,
                "low": low,
                # 归一化到腾讯口径：volume=手、amount=万元，下游统一 /1e4
                "volume": round(vol_raw / 100, 2) if vol_raw is not None else None,
                "amount": round(amt_raw / 1e4, 4) if amt_raw is not None else None,
                "pct_chg": pct,
                "chg": round(price - prev, 2) if price and prev else None,
                "amplitude": round((high - low) / prev * 100, 2)
                if prev and high is not None and low is not None
                else None,
                # 新浪快照不含估值/市值，保持列存在以便下游合并
                "turnover": None,
                "pe": None,
                "pb": None,
                "float_mktcap": None,
                "total_mktcap": None,
                "source": "sina",
            }
        )
    return out


def snapshot(codes: Iterable[str], chunk: int = 60) -> list[dict]:
    codes = list(codes)
    rows: list[dict] = []
    for i in range(0, len(codes), chunk):
        part = codes[i : i + chunk]
        try:
            rows.extend(_snapshot_tencent(part))
        except Exception:
            rows.extend(_snapshot_sina(part))
    return rows


# --------------------------------------------------------------------------
# historical bars
# --------------------------------------------------------------------------
def _kline_tencent(code: str, start: str, end: str, period: str, adj: str) -> list[dict]:
    sym = to_tx(code)
    adj_key = {"qfq": "qfq", "hfq": "hfq", "none": ""}[adj]
    url = (
        "https://web.ifzq.gtimg.cn/appstock/app/fqkline/get"
        f"?param={sym},{period},{start},{end},320,{adj_key}"
    )
    d = json.loads(_get(url, enc="utf-8"))
    node = d.get("data", {}).get(sym, {})
    bars = node.get(f"{adj_key}{period}") or node.get(period) or []
    out = []
    prev = None
    for b in bars:
        o, c, h, l, v = (_f(b[1]), _f(b[2]), _f(b[3]), _f(b[4]), _f(b[5]))
        rec = {
            "date": b[0],
            "open": o,
            "close": c,
            "high": h,
            "low": l,
            "volume": v,
            "pct_chg": round((c / prev - 1) * 100, 2) if prev else None,
            "amplitude": round((h - l) / prev * 100, 2) if prev and h and l else None,
        }
        out.append(rec)
        prev = c
    return out


def _kline_eastmoney(code: str, start: str, end: str, klt: int, fqt: int) -> list[dict]:
    url = (
        "https://push2his.eastmoney.com/api/qt/stock/kline/get?"
        f"secid={to_secid(code)}&fields1=f1,f2,f3,f4,f5,f6"
        "&fields2=f51,f52,f53,f54,f55,f56,f57,f58,f59,f60,f61"
        f"&klt={klt}&fqt={fqt}&beg={start}&end={end}&lmt=10000"
    )
    d = json.loads(_get(url, ref="https://quote.eastmoney.com/", enc="utf-8"))
    out = []
    for line in (d.get("data") or {}).get("klines", []):
        p = line.split(",")
        out.append(
            {
                "date": p[0],
                "open": float(p[1]),
                "close": float(p[2]),
                "high": float(p[3]),
                "low": float(p[4]),
                "volume": float(p[5]),
                "amount": float(p[6]),
                "amplitude": float(p[7]),
                "pct_chg": float(p[8]),
                "turnover": float(p[10]),
            }
        )
    return out


def kline(
    code: str,
    start: str = "2020-01-01",
    end: str = "2050-01-01",
    period: str = "day",
    adj: str = "qfq",
) -> list[dict]:
    """period: day | week | month.  adj: qfq | hfq | none."""
    try:
        return _kline_tencent(code, start, end, period, adj)
    except Exception:
        klt = {"day": 101, "week": 102, "month": 103}[period]
        fqt = {"none": 0, "qfq": 1, "hfq": 2}[adj]
        return _kline_eastmoney(
            code, start.replace("-", ""), end.replace("-", ""), klt, fqt
        )


# --------------------------------------------------------------------------
# indexes
# --------------------------------------------------------------------------
INDEXES = {
    "上证指数": "sh000001",
    "深证成指": "sz399001",
    "创业板指": "sz399006",
    "科创50": "sh000688",
    "沪深300": "sh000300",
    "中证500": "sh000905",
    "北证50": "bj899050",
}


def market_index() -> list[dict]:
    return snapshot(INDEXES.values())


if __name__ == "__main__":
    print("=== 主要指数 ===")
    for r in market_index():
        print(f"{r['name']:<8}{r['price']:>12}{r['pct_chg']:>8}%   [{r['source']}]")

    print("\n=== 个股快照 ===")
    for r in snapshot(["600519", "000001", "300750", "688981", "002594"]):
        print(
            f"{r['code']} {r['name']:<6}{r['price']:>9}"
            f"{r['pct_chg']:>7}%  PE={r.get('pe')}  PB={r.get('pb')}"
        )

    print("\n=== 日线 ===")
    bars = kline("600519", start="2026-01-01")
    print(f"茅台 {len(bars)} 根，最新: {bars[-1]}")
