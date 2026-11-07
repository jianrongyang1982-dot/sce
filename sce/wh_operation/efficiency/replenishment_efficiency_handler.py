"""Replenishment Efficiency（补货效率）。数据源见设计文档附录 I。

注意：源 Excel 该 Sheet 无标题行，且日期/行数/件数列名沿用 Pick_*（与源文件一致，见 Q22）。
"""
from __future__ import annotations

from typing import Any, Sequence

from sce.wh_operation.common.context import RunContext
from sce.wh_operation.dao.base import query
from sce.wh_operation.efficiency.base import EColumn, EfficiencyHandler


class ReplenishmentEfficiencyHandler(EfficiencyHandler):
    key = "replenishment_efficiency"
    sheet_name = "Replenishment Efficiency"
    sheet_name_cn = "补货效率"
    has_title = False

    ALIASES = {
        "brand": "Brand",
        "date": "Pick_Date",
        "operator_count": "Operator_Count",
        "line": "Pick_Line",
        "qty": "Pick_Qty",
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
            EColumn("date", "Pick_Date", "date"),
            EColumn("operator_count", "Operator_Count", "int"),
            EColumn("line", "Pick_Line", "int"),
            EColumn("qty", "Pick_Qty", "int"),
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
        return query(ctx.engine, "replenishment_efficiency.sql",
                     {"startDate": start, "endDate": end}, log_sql=True)
