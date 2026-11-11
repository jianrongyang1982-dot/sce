"""Scan Efficiency（扫描打包效率）。

数据源 ``omscanpackitem`` / ``omscanpack``（出库扫描打包作业），
按 货主 × 作业日期 聚合，指标口径与前几张效率页一致：
行数 / 件数 / 工时 求和，速率 = 总量 ÷ 总工时（不是各单据速率的平均）。
"""
from __future__ import annotations

from typing import Any, Sequence

from sce.wh_operation.common.context import RunContext
from sce.wh_operation.dao.base import query
from sce.wh_operation.efficiency.base import EColumn, EfficiencyHandler


class ScanEfficiencyHandler(EfficiencyHandler):
    key = "scan_efficiency"
    sheet_name = "Scan Efficiency"
    sheet_name_cn = "扫描打包效率"

    ALIASES = {
        "brand": "Brand",
        "date": "Scan_Date",
        "operator_count": "Operator_Count",
        "line": "Scan_Line",
        "qty": "Scan_Qty",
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
        return query(ctx.engine, "scan_efficiency.sql",
                     {"startDate": start, "endDate": end}, log_sql=True)
