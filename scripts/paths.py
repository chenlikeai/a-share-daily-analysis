"""Workspace paths shared by the A-share pipeline.

Every pipeline script imports ROOT / DATA / OUT from here instead of
hard-coding a directory, so the whole thing can be relocated:

    ASHARE_ROOT=/srv/ashare          # data + out live under this root
    ASHARE_TRADE_DATE=20261125         # file-name stamp, defaults to today

Importing this module also puts ROOT on sys.path, so `import ashare_data`
works from any script in the pipeline.
"""
from __future__ import annotations

import datetime as _dt
import os
import pathlib
import sys

ROOT = pathlib.Path(
    os.environ.get("ASHARE_ROOT") or (pathlib.Path.cwd() / "ashare")
).resolve()
DATA = ROOT / "data"
ANALYSIS = DATA / "analysis"
DEEP = DATA / "deep"
INDEX_DAILY = DATA / "index_daily"

# 注意：这里只创建数据目录。报告输出目录见下方 REPORT_DIR。
for _d in (DATA, ANALYSIS, DEEP, INDEX_DAILY):
    _d.mkdir(parents=True, exist_ok=True)

if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

TRADE_DATE = (
    os.environ.get("ASHARE_TRADE_DATE") or _dt.date.today().strftime("%Y%m%d")
)

# 文件名后缀，用于生成并行版本（如 _表头优化）而不覆盖正在被打开的文件
OUT_SUFFIX = os.environ.get("ASHARE_OUT_SUFFIX", "")

# ---- 报告输出目录 -----------------------------------------------------------
# 所有投资类报告（xlsx / md / ppt / docx）统一输出到这里，与数据目录分离。
# 优先级：ASHARE_REPORT_DIR 环境变量 > <ROOT>/report_dir.txt > <ROOT>/out
_REPORT_CFG = ROOT / "report_dir.txt"


def _resolve_report_dir() -> pathlib.Path:
    env = os.environ.get("ASHARE_REPORT_DIR")
    if env:
        return pathlib.Path(env)
    if _REPORT_CFG.exists():
        # utf-8-sig 兼容带 BOM 的配置（记事本 / PowerShell 5.1 常见）
        v = _REPORT_CFG.read_text(encoding="utf-8-sig").strip()
        if v:
            return pathlib.Path(v)
    return ROOT / "reports"


def _ensure_report_dir(path: pathlib.Path) -> pathlib.Path:
    """Create the report directory, falling back to <ROOT>/reports.

    A stale or unreachable configured path must not abort data collection, so the
    failure degrades to the default instead of raising at import time.
    """
    try:
        path.mkdir(parents=True, exist_ok=True)
        return path
    except OSError as exc:  # noqa: BLE001 - any mkdir failure degrades the same way
        fallback = ROOT / "reports"
        print(f"[warn] 报告目录不可用 {path}（{exc}）；回退到 {fallback}")
        fallback.mkdir(parents=True, exist_ok=True)
        return fallback


REPORT_DIR = _ensure_report_dir(_resolve_report_dir().resolve())
