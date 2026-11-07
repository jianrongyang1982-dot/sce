"""报表二：门店退货验收报表。"""
from __future__ import annotations

from typing import Any, Sequence

from sce.wh_operation.common.context import RunContext
from sce.wh_operation.dao import store_return_dao
from sce.wh_operation.excel.base_handler import Column, TableHandler


class StoreReturnHandler(TableHandler):
    key = "store_return"
    sheet_name = "门店退货验收"
    sheet_name_en = "Store Return"
    title_tpl = "门店退货验收报表"
    title_en_tpl = "Store Return Receiving Report"
    subtitle_tpl = "全量（不限日期） · 仅已完成退货验收单 · 生成时间 {now}"
    subtitle_en = "All dates · completed return documents only · Generated {now}"
    empty_hint = "检查当日是否存在门店退货单（flag=1）且已进入验收环节。"

    @property
    def columns(self) -> Sequence[Column]:
        return [
            Column("Document_Type", "单据类型"),
            Column("Receive_Date", "收货日期"),
            Column("Owner_ID", "货主编码"),
            Column("Owner_Name", "货主名称"),
            Column("Store_ID", "门店编码"),
            Column("Store_Name", "门店名称"),
            Column("Department", "部门"),
            Column("Store_Return_No", "门店退货单号"),
            Column("Return_Type", "退货类型"),
            Column("Store_Receive_No", "门店验收单号"),
            Column("Receive_No", "收货单号"),
            Column("Note", "备注"),
            Column("Receive_Flag", "收货标志"),
            Column("Putaway_Flag", "上架标志", zero="warn"),
            Column("Back_Qty", "退货数量", total=True),
            Column("Receive_Qty", "验收数量", total=True),
            Column("Not_Receive_Qty", "未验收数量", total=True),
            Column("Putaway_Qty", "上架数量", total=True),
            Column("Not_Putaway_Qty", "未上架数量", total=True),
            Column("Receive_Worker", "收货作业人"),
            Column("Begin_Receive_Date", "开始收货时间"),
            Column("End_Receive_Date", "结束收货时间"),
        ]

    def fetch(self, ctx: RunContext) -> list[dict[str, Any]]:
        if ctx.engine is None:
            raise RuntimeError("缺少数据库连接")
        return store_return_dao.fetch(ctx.engine)
