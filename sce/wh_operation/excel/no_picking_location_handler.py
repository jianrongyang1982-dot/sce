"""报表四：有库存无拣货位（库存快照）。"""
from __future__ import annotations

from typing import Any, Sequence

from sce.wh_operation.common.context import RunContext
from sce.wh_operation.dao import no_picking_location_dao
from sce.wh_operation.excel.base_handler import Column, TableHandler


class NoPickingLocationHandler(TableHandler):
    key = "no_picking_location"
    sheet_name = "有库存无拣货位"
    sheet_name_en = "Stock No Pick Loc"
    title_tpl = "有库存无拣货位"
    title_en_tpl = "Stock Without Pick Location"
    subtitle_tpl = "库存快照 · 商品未在 cmcellgoods 配置拣货位 · 需人工补配 · 生成 {now}"
    subtitle_en = ("Snapshot · item not configured in cmcellgoods · "
                   "manual setup required · Generated {now}")
    empty_hint = "检查 invcellqty 是否有 qty>0 的记录、以及 cmcellgoods 是否已覆盖这些库位。"
    empty_note = "未发现「有库存但未配置拣货位」的商品。"
    empty_note_en = "No stocked item is missing a pick location."

    @property
    def columns(self) -> Sequence[Column]:
        return [
            Column("Owner_ID", "货主编码"),
            Column("Owner_Name", "货主名称"),
            Column("Area_No", "库区"),
            Column("AisleNo", "巷道"),
            Column("Location", "库位"),
            Column("Item_No", "商品编码"),
            Column("Item_Name", "商品名称"),
            Column("Barcode", "条码"),
            Column("Packing_Qty", "包装数量"),
            Column("Inventory_Qty", "库存数量", total=True),
            Column("Avaiable_Qty", "可用数量", total=True, zero="warn"),
        ]

    def fetch(self, ctx: RunContext) -> list[dict[str, Any]]:
        if ctx.engine is None:
            raise RuntimeError("缺少数据库连接")
        return no_picking_location_dao.fetch(ctx.engine)
