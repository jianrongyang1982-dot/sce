"""每日拣货数据 DAO（设计文档附录 C）。仅取当天（:pickDate）。"""
from __future__ import annotations

from datetime import date
from typing import Any

from sce.wh_operation.db import Engine

from sce.wh_operation.dao.base import query

SQL = "picking_data.sql"
SQL_W02 = "picking_data_w02.sql"


def fetch(engine: Engine, pick_date: date) -> list[dict[str, Any]]:
    return query(engine, SQL, {"pickDate": pick_date})


def fetch_w02(engine: Engine, pick_date: date) -> list[dict[str, Any]]:
    """W02（DZL）按门店 × 品类拆分，供 Daily Picking 页透视成三列。

    SQL 本身按全部货主返回（保持与需求给出的结果集一致），这里只保留 W02，
    避免把 W01/W03 的明细行混进 W02 区块。
    """
    rows = query(engine, SQL_W02, {"pickDate": pick_date})
    return [r for r in rows if r.get("Owner_ID") == "W02"]
