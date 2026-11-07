"""Pick Efficiency（拣货效率）。数据源见设计文档 6.8 / 附录，SQL 见 sce/wh_operation/sql/pick_efficiency.sql。

口径要点（Q19）：
- 表：omoutstocksitem + omoutstock，sheettype IN ('9123000','9123002') 为拣货单；
- flag='13'（已完成）、realqty > 0；
- 工时按 operator + 日期 + 上下午 + sheetid + NVL(str1,0) 分组取 MIN/MAX(operatedate) 差，
  再按 ownerid + 日期汇总，因此同一人同一天跨单作业的间隔时间不计入工时。

注意：源 Excel 中 Pick 列顺序与其余 3 张不同，columns 按源顺序声明（见 Q22）。
"""
from __future__ import annotations

from typing import Any, Sequence

from sce.wh_operation.common.context import RunContext
from sce.wh_operation.dao.base import query
from sce.wh_operation.efficiency.base import EColumn, EfficiencyHandler


class PickEfficiencyHandler(EfficiencyHandler):
    key = "pick_efficiency"
    sheet_name = "Pick Efficiency"
    sheet_name_cn = "拣货效率"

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
        """源 Excel 中 Pick 列顺序与其余 3 张不同，此处按源顺序声明。"""
        return [
            EColumn("brand", "Brand"),
            EColumn("date", "Pick_Date", "date"),
            EColumn("line", "Pick_Line", "int"),
            EColumn("hours", "Work_Hours", "hours"),
            EColumn("operator_count", "Operator_Count", "int"),
            EColumn("avg_rows_per_hour", "Avg_Rows_Per_Hour", "rate"),
            EColumn("qty", "Pick_Qty", "int"),
            EColumn("avg_pcs_per_hour", "Avg_Pcs_Per_Hour", "rate"),
            EColumn("minutes", "Work_Minutes", "minutes"),
            EColumn("avg_rows_per_minute", "Avg_Rows_Per_Minute", "rate"),
            EColumn("avg_pcs_per_minute", "Avg_Pcs_Per_Minute", "rate"),
        ]

    def fetch(self, ctx: RunContext, start, end) -> list[dict[str, Any]]:
        if ctx.engine is None:
            raise RuntimeError("缺少数据库连接")
        return query(ctx.engine, "pick_efficiency.sql",
                     {"startDate": start, "endDate": end}, log_sql=True)
