"""运行上下文：一次执行内共享的日期、引擎、开关。"""
from __future__ import annotations

from dataclasses import dataclass
from datetime import date, datetime, timedelta

from sce.wh_operation.db import Engine

from sce.timezone import ZoneInfo      # 全项目统一时区入口


@dataclass
class RunContext:
    now: datetime
    biz_date: date              # 业务日（默认当日）
    engine: Engine | None = None
    dry_run: bool = False

    @property
    def order_date(self) -> date:
        """拣货报表的 Order Date 恒为拣货日 −1 天（已确认）。"""
        return self.biz_date - timedelta(days=1)

    @property
    def start_date(self) -> date:
        """效率报表统计区间起点（MTD 由调用方覆盖）。"""
        return self.biz_date.replace(day=1)

    @property
    def end_date(self) -> date:
        return self.biz_date

    def date_str(self, d: date | None = None) -> str:
        return (d or self.biz_date).strftime("%Y-%m-%d")


def build_context(tz: str, mode: str = "CURRENT_DAY", engine: Engine | None = None,
                  dry_run: bool = False) -> RunContext:
    now = datetime.now(ZoneInfo(tz))
    biz = now.date()
    if mode == "PREVIOUS_DAY":
        biz = biz - timedelta(days=1)
    return RunContext(now=now, biz_date=biz, engine=engine, dry_run=dry_run)
