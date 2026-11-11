"""报表一：集装箱收货报表。"""
from __future__ import annotations

from datetime import date, datetime
from typing import Any, Sequence

from sce.wh_operation.common.context import RunContext
from sce.wh_operation.dao import container_receiving_dao
from sce.wh_operation.excel import styles as st
from sce.wh_operation.excel.base_handler import Column, TableHandler


def _as_date(value: Any) -> date | None:
    """Receiving_Date 归一为 date：pymysql 可能返回 date/datetime，也可能是字符串。"""
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    if isinstance(value, str):
        try:
            return date.fromisoformat(value.strip()[:10])
        except ValueError:
            return None
    return None


class ContainerReceivingHandler(TableHandler):
    key = "container_receiving"
    sheet_name = "集装箱收货"
    sheet_name_en = "Container Receiving"
    title_tpl = "集装箱收货报表"
    title_en_tpl = "Container Receiving Report"
    subtitle_tpl = ("全量（不限日期） · 货主 W01 · 仅已完成单据"
                    " · 浅红行 = 验收日期距报表日超过 5 天（滞留预警） · 生成时间 {now}")
    subtitle_en = ("All dates · Owner W01 · completed documents only"
                   " · red rows = acceptance date > 5 days before report date · Generated {now}")
    empty_hint = "检查当日是否存在已过账的收货单（receivingdate=统计日、receivingstatus=0）。"

    @property
    def columns(self) -> Sequence[Column]:
        return [
            Column("Owner_ID", "货主编码"),
            Column("Owner_Name", "货主名称"),
            Column("Receiving_Date", "收货日期"),
            Column("Container_No", "集装箱号"),
            Column("Logistics_Mode", "物流方式"),
            Column("Sheet_ID", "单据ID"),
            Column("PO_No", "PO号"),
            Column("Receiving_SNo", "收货汇总单号"),
            Column("Receiving_No", "收货单号"),
            Column("Receiving_Status", "收货状态"),
            Column("Putaway_Status", "上架状态", zero="warn"),
            Column("Vender_ID", "供应商编码"),
            Column("Vender_Name", "供应商名称"),
            Column("PO_Qty", "订单数量", total=True),
            Column("Receive_Qty", "收货数量", total=True),
            Column("Diff_Qty", "差异数量", total=True, zero="gray"),
            Column("Receive_Box", "收货箱数", total=True),
            Column("Putaway_Qty", "上架数量", total=True),
            Column("Not_Putaway_Qty", "未上架数量", total=True),
            Column("Not_Putaway_Box", "未上架箱数", total=True),
            Column("Putway_Line", "已上架行数", total=True),
            Column("Not_Putway_Line", "未上架行数", total=True),
            # SQL 为 MAX/MIN(t2.operatedate)，是 DATETIME：必须显式覆盖
            # styles 按列名含 "date" 自动推断的 yyyy-mm-dd，否则时分秒会被显示格式截掉。
            Column("Max_Putaway_Date", "最晚上架时间", fmt=st.DATETIME_FORMAT),
            Column("Min_Putaway_Date", "最早上架时间", fmt=st.DATETIME_FORMAT),
        ]

    def fetch(self, ctx: RunContext) -> list[dict[str, Any]]:
        if ctx.engine is None:
            raise RuntimeError("缺少数据库连接")
        return container_receiving_dao.fetch(ctx.engine)

    def row_alert(self, row: dict[str, Any], ctx: RunContext) -> bool:
        """验收日期（Receiving_Date，取自 imchecksum.sheetdate）距业务日超过 5 天 → 整行标红。

        该页只输出未完成（flag=0）的收货单，命中的都是「验收后长期未完成」的滞留行。
        口径与集装箱跟踪页一致：严格 > 5 天（第 6 天起）。
        """
        d = _as_date(row.get("Receiving_Date"))
        return d is not None and (ctx.biz_date - d).days > 5
