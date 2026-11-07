"""报表五：有订单无拣货位（PO Detail Not Pick Location，未完成 PO 快照）。"""
from __future__ import annotations

from typing import Any, Sequence

from sce.wh_operation.common.context import RunContext
from sce.wh_operation.dao import po_no_picking_location_dao
from sce.wh_operation.excel import styles as st
from sce.wh_operation.excel.base_handler import Column, TableHandler


class PoNoPickingLocationHandler(TableHandler):
    key = "po_no_picking_location"
    sheet_name = "有订单无拣货位"
    sheet_name_en = "PO No Pick Loc"
    title_tpl = "有订单无拣货位"
    title_en_tpl = "PO Detail Not Pick Location"
    subtitle_tpl = "未完成 PO 快照 · importtype=IS 且 flag=0 · 商品未配置拣货位 · 生成时间 {now}"
    subtitle_en = ("Open PO snapshot · importtype=IS and flag=0 · "
                   "item has no pick location · Generated {now}")
    empty_hint = "检查是否存在未完成 PO（importtype=IS、flag=0）且其商品未在 cmcellgoods 配置拣货位。"
    empty_note = "未发现「有未完成订单但商品未配置拣货位」的记录。"
    empty_note_en = "No open PO line refers to an item without a pick location."
    zebra = False
    accent = st.P.alert_bg      # 差异类 Sheet：整行浅橙底，提示待补配拣货位

    @property
    def columns(self) -> Sequence[Column]:
        return [
            Column("PO_No", "PO号"),
            Column("PO_Date", "PO日期"),
            Column("Owner_ID", "货主编码"),
            Column("Owner_Name", "货主名称"),
            Column("Vender_ID", "供应商编码"),
            Column("Vender_Name", "供应商名称"),
            Column("Container_No", "集装箱号"),
            Column("Category_No", "品类编码"),
            Column("Category_Name", "品类名称"),
            Column("Group_No", "组编码"),
            Column("Group_Name", "组名称"),
            Column("Sub_Group_No", "子组编码"),
            Column("Sub_Group_Name", "子组名称"),
            Column("Item_No", "商品编码"),
            Column("Item_Name", "商品名称"),
            Column("Barcode", "条码"),
            Column("Unit", "单位"),
            Column("Packing_Qty", "包装数量"),
            Column("PO_Qty", "PO数量", total=True),
        ]

    def fetch(self, ctx: RunContext) -> list[dict[str, Any]]:
        if ctx.engine is None:
            raise RuntimeError("缺少数据库连接")
        return po_no_picking_location_dao.fetch(ctx.engine)
