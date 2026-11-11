"""Return Receive Efficiency（退货收货效率）。

与 Receive Efficiency 的区别只在数据源：那边是入库验收 ``imchecksum``，
这边是**退货**验收 ``umchecksum``（sheettype 9112000/9112001/9112003）。
列结构与口径完全一致，因此复用同一套 EfficiencyHandler 渲染。
"""
from __future__ import annotations

from typing import Any, Sequence

from sce.wh_operation.common.context import RunContext
from sce.wh_operation.dao.base import query
from sce.wh_operation.efficiency.base import EColumn, EfficiencyHandler


class ReturnReceiveEfficiencyHandler(EfficiencyHandler):
    key = "return_receive_efficiency"
    sheet_name = "Return Receive Efficiency"
    sheet_name_cn = "退货收货效率"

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
        return query(ctx.engine, "return_receive_efficiency.sql",
                     {"startDate": start, "endDate": end}, log_sql=True)
