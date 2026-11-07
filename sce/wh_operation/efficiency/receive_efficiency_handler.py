"""Receive Efficiency（收货效率）。数据源见设计文档附录 G。"""
from __future__ import annotations

from typing import Any, Sequence

from sce.wh_operation.common.context import RunContext
from sce.wh_operation.dao.base import query
from sce.wh_operation.efficiency.base import EColumn, EfficiencyHandler


class ReceiveEfficiencyHandler(EfficiencyHandler):
    key = "receive_efficiency"
    sheet_name = "Receive Efficiency"
    sheet_name_cn = "收货效率"

    ALIASES = {
        "brand": "Brand",
        "date": "Receive_Date",
        "operator_count": "Operator_Count",
        "line": "Receive_Line",
        "qty": "Receive_Qty",
        "minutes": "Work_Minutes",
        "hours": "Work_Hours",
        "avg_rows_per_minute": "Avg_Rows_Per_Minute",
        "avg_pcs_per_minute": "Avg_Pcs_Per_Minute",
        "avg_rows_per_hour": "Avg_Rows_Per_Hour",
        "avg_pcs_per_hour": "Avg_Pcs_Per_Hour",
    }

    @property
    def columns(self) -> Sequence[EColumn]:
        return [
            EColumn("brand", "Brand"),
            EColumn("date", "Date", "date"),
            EColumn("operator_count", "Operator_Count", "int"),
            EColumn("line", "Line", "int"),
            EColumn("qty", "Qty", "int"),
            EColumn("minutes", "Work_Minutes", "minutes"),
            EColumn("hours", "Work_Hours", "hours"),
            EColumn("avg_rows_per_minute", "Avg_Rows_Per_Minute", "rate"),
            EColumn("avg_pcs_per_minute", "Avg_Pcs_Per_Minute", "rate"),
            EColumn("avg_rows_per_hour", "Avg_Rows_Per_Hour", "rate"),
            EColumn("avg_pcs_per_hour", "Avg_Pcs_Per_Hour", "rate"),
        ]

    def fetch(self, ctx: RunContext, start, end) -> list[dict[str, Any]]:
        if ctx.engine is None:
            raise RuntimeError("缺少数据库连接")
        return query(ctx.engine, "receive_efficiency.sql",
                     {"startDate": start, "endDate": end}, log_sql=True)
