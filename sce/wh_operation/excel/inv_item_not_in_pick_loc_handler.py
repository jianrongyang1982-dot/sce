"""报表六：库存商品不在拣货位（库存快照）。"""
from __future__ import annotations

from typing import Any, Sequence

from sce.wh_operation.common.context import RunContext
from sce.wh_operation.dao import inv_item_not_in_pick_loc_dao
from sce.wh_operation.excel import styles as st
from sce.wh_operation.excel.base_handler import Column, TableHandler


class InvItemNotInPickLocHandler(TableHandler):
    key = "inv_item_not_in_pick_loc"
    sheet_name = "库存商品不在拣货位"
    sheet_name_en = "Item Not In Pick Loc"
    title_tpl = "库存商品不在拣货位"
    title_en_tpl = "Stock Item Not In Pick Location"
    subtitle_tpl = "库存快照 · 库位实存商品 ≠ 该库位配置的拣货商品 · 需核查移库/改配 · 生成 {now}"
    subtitle_en = ("Snapshot · cell item ≠ configured pick item · "
                   "check transfer / mapping · Generated {now}")
    empty_hint = (
        "该表为差异表，为空表示「未发现不一致」。若确信应有数据，请运行 "
        "`python tools/diagnose_inv.py` 查看逐级计数漏斗：重点核对 "
        "cmcell.buffertype='0' 与 cmcell.cellhabitude='1' 的实际取值分布，"
        "以及 invcellqty.qty 是否大于 0。"
    )
    empty_note = "未发现不一致：库位实存商品与配置的拣货商品一致（本表为差异表，空属正常结果）。"
    empty_note_en = ("No mismatch found: the item in each cell matches its configured pick item "
                     "(this is an exception report, empty is normal).")
    zebra = False
    accent = st.P.accent_row    # 差异类 Sheet：整行浅玫紫底

    @property
    def columns(self) -> Sequence[Column]:
        return [
            Column("Location", "库位"),
            Column("Owner_ID", "货主编码"),
            Column("Owner_Name", "货主名称"),
            Column("Inv_Item_No", "库存商品编码"),
            Column("InvItem_Name", "库存商品名称"),
            Column("Pick_Item_No", "拣货位商品编码"),
            # SQL 别名为 Pick_Item_Name（与 Pick_Item_No 成对）；base_handler 按
            # row.get(col.key) 取值，key 少一个下划线会整列写空，务必与 SQL 一致。
            Column("Pick_Item_Name", "拣货位商品名称"),
        ]

    def fetch(self, ctx: RunContext) -> list[dict[str, Any]]:
        if ctx.engine is None:
            raise RuntimeError("缺少数据库连接")
        return inv_item_not_in_pick_loc_dao.fetch(ctx.engine)
