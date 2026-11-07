"""有订单无拣货位 DAO（设计文档附录 E）。未完成 PO 快照，无日期参数。"""
from __future__ import annotations

from typing import Any

from sce.wh_operation.db import Engine

from sce.wh_operation.dao.base import query

SQL = "po_no_picking_location.sql"


def fetch(engine: Engine) -> list[dict[str, Any]]:
    return query(engine, SQL)
