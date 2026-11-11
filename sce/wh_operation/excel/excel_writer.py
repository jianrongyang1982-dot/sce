"""工作簿落盘与归档清理。"""
from __future__ import annotations

import logging
from datetime import date, datetime, timedelta
from pathlib import Path

from openpyxl import Workbook

log = logging.getLogger(__name__)

#: 本系统产物的文件名前缀白名单——清理时只删自己生成的文件，绝不碰目录里别的 xlsx。
#: 前两个是当前使用的前缀；「仓库运营日报」「作业效率报表」「Work Efficiency Report」
#: 「WMST」为历史前缀（含效率报表源文件名），保留以便历史文件仍能被回收。
KNOWN_PREFIXES = (
    "Daily_WH_Ops_Report",
    "WH_Efficiency_Report",
    "仓库运营日报",
    "作业效率报表",
    "Work Efficiency Report",
    "WMST",
)


def save_workbook(wb: Workbook, output_dir: Path, biz_date: date,
                  prefix: str = "Daily_WH_Ops_Report") -> Path:
    output_dir.mkdir(parents=True, exist_ok=True)
    path = output_dir / f"{prefix}-{biz_date.strftime('%Y%m%d')}.xlsx"
    wb.active = 0
    wb.save(path)
    log.info("workbook saved: %s (%d sheets)", path, len(wb.sheetnames))
    return path


def cleanup_old(output_dir: Path, retain_days: int) -> int:
    """删除超过保留期的日报文件（仅匹配本系统的文件名前缀）。"""
    if retain_days <= 0 or not output_dir.exists():
        return 0
    deadline = datetime.now() - timedelta(days=retain_days)
    removed = 0
    for p in output_dir.glob("*.xlsx"):
        if not p.name.startswith(KNOWN_PREFIXES):
            continue
        if datetime.fromtimestamp(p.stat().st_mtime) < deadline:
            p.unlink(missing_ok=True)
            removed += 1
    if removed:
        log.info("cleanup removed %d expired report(s)", removed)
    return removed
