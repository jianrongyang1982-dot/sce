"""每日拣货数据 DAO（设计文档附录 C）。仅取当天（:pickDate）。"""
from __future__ import annotations

from datetime import date
from typing import Any

from sce.wh_operation.db import Engine

from sce.wh_operation.dao.base import query

SQL = "picking_data.sql"


def fetch(engine: Engine, pick_date: date) -> list[dict[str, Any]]:
    return query(engine, SQL, {"pickDate": pick_date})
