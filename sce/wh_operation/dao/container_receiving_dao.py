"""集装箱收货 DAO（设计文档附录 A）。"""
from __future__ import annotations

from typing import Any

from sce.wh_operation.db import Engine

from sce.wh_operation.dao.base import query

SQL = "container_receiving.sql"


def fetch(engine: Engine) -> list[dict[str, Any]]:
    """无日期参数：按业务要求全量输出已完成的单据（2026-10-29）。"""
    return query(engine, SQL)
