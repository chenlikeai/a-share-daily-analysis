"""自检脚本：环境、依赖、数据源。

用法：
    python doctor.py           # 只查 Python / 依赖 / 腾讯行情（快）
    python doctor.py --full    # 额外验证 akshare 的上交所名录与同花顺板块（慢，会发 2 次请求）

退出码 0 表示可以跑管线；1 表示核心项未就绪（缺依赖或行情源不可达）。
akshare 的联网子项失败只记为 WARN，因为它可能被地区网络限制。
"""
from __future__ import annotations

import os
import sys
import traceback

MIN_PYTHON = (3, 10)
results: list[tuple[str, str, str]] = []  # (level, name, detail)


def ok(name: str, detail: str = "") -> None:
    results.append(("OK", name, detail))


def warn(name: str, detail: str) -> None:
    results.append(("WARN", name, detail))


def fail(name: str, detail: str) -> None:
    results.append(("FAIL", name, detail))


# ---- Python ---------------------------------------------------------------
ver = sys.version_info
detail = f"{ver.major}.{ver.minor}.{ver.micro} ({sys.executable})"
if ver >= MIN_PYTHON:
    ok("Python", detail)
else:
    fail("Python", f"{detail}；需要 >= {MIN_PYTHON[0]}.{MIN_PYTHON[1]}")

# ---- dependencies ---------------------------------------------------------
for mod in ("pandas", "numpy", "openpyxl", "akshare"):
    try:
        m = __import__(mod)
        ok(f"依赖 {mod}", getattr(m, "__version__", "?"))
    except Exception as exc:  # noqa: BLE001
        if mod == "akshare":
            fail(f"依赖 {mod}", f"{type(exc).__name__}: {exc}（pip install -r requirements.txt）")
        else:
            fail(f"依赖 {mod}", f"{type(exc).__name__}: {exc}")

if any(lv == "FAIL" for lv, _, _ in results):
    for level, name, text in results:
        print(f"[{level:4}] {name:<14}{text}")
    print("\n核心依赖缺失，先装 requirements.txt 再运行。")
    sys.exit(1)

# ---- paths ----------------------------------------------------------------
try:
    from paths import DATA, REPORT_DIR, ROOT, TRADE_DATE  # noqa: E402

    ok("ASHARE_ROOT", str(ROOT))
    ok("数据目录", str(DATA))
    ok("报告目录", f"{REPORT_DIR}（可由 ASHARE_REPORT_DIR 或 report_dir.txt 覆盖）")
    ok("日期戳", TRADE_DATE)
    probe = DATA / ".write_probe"
    probe.write_text("ok", encoding="utf-8")
    probe.unlink()
    ok("数据目录可写", "是")
except Exception:  # noqa: BLE001
    fail("路径配置", traceback.format_exc(limit=1).strip().splitlines()[-1])

# ---- live data sources ----------------------------------------------------
try:
    from ashare_data import INDEXES, kline, snapshot  # noqa: E402

    rows = snapshot(["600519", "000001"])
    if rows:
        r = rows[0]
        ok("腾讯快照", f"{r['name']} {r['price']} ({r['pct_chg']}%)，来源={r['source']}")
    else:
        fail("腾讯快照", "返回空结果，检查网络或接口变更")

    bars = kline("600519", start="2024-01-01", adj="none")
    ok("日线", f"{len(bars)} 根，最新 {bars[-1]['date']}" if bars else "空")
    ok("指数名单", ", ".join(INDEXES))
except Exception:  # noqa: BLE001
    fail("行情接口", traceback.format_exc(limit=1).strip().splitlines()[-1])

# ---- optional akshare endpoints -------------------------------------------
if "--full" in sys.argv:
    try:
        import akshare as ak

        sh = ak.stock_info_sh_name_code(symbol="科创板")
        ok("akshare 科创板名录", f"{len(sh)} 只")
        ths = ak.stock_board_industry_summary_ths()
        ok("akshare 同花顺板块", f"{len(ths)} 个")
    except Exception as exc:  # noqa: BLE001
        warn("akshare 联网", f"{type(exc).__name__}: {str(exc)[:120]}")

# ---- report ---------------------------------------------------------------
print(f"{'级别':<6}{'项目':<16}说明")
for level, name, text in results:
    print(f"[{level:4}] {name:<14}{text}")

hard = [r for r in results if r[0] == "FAIL"]
soft = [r for r in results if r[0] == "WARN"]
print(f"\n结论：{len(results)} 项检查，{len(hard)} 项失败，{len(soft)} 项警告。")
if not hard:
    print("可以运行管线：build_universe.py → ... → build_excel.py")
print(f"环境变量：ASHARE_ROOT={os.environ.get('ASHARE_ROOT', '(未设，用 <cwd>/ashare)')}")
sys.exit(1 if hard else 0)
