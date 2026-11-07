"""报表三：每日拣货数据。同一 Sheet 内按货主分块，不新增 Sheet。"""
from __future__ import annotations

from itertools import groupby
from typing import Any, Sequence

from openpyxl import Workbook
from openpyxl.worksheet.worksheet import Worksheet

from sce.wh_operation.common.context import RunContext
from sce.wh_operation.dao import picking_data_dao
from sce.wh_operation.excel import i18n
from sce.wh_operation.excel import styles as st
from sce.wh_operation.excel.base_handler import Column, TableHandler


class PickingDataHandler(TableHandler):
    key = "picking_data"
    sheet_name = "每日拣货数据"
    sheet_name_en = "Daily Picking"
    enable_filter = False          # 多区块，自动筛选会串行
    empty_hint = "检查 t1.importtype='IS' 且当日是否有拣货单。"

    FEEDBACK_TIME = "3. Picking"   # 已确认固定

    @property
    def columns(self) -> Sequence[Column]:
        return [
            Column("No.", "序号"),
            Column("Feedback_Time", "反馈时间"),
            Column("Store_Name", "门店名称"),
            Column("Store_ID", "门店编码"),
            Column("Total_Skus", "SKU 总数", total=True),
            Column("Order_Qty", "订单件数", total=True),
            Column("Order_Qty_With_Shopping_Bag", "含购物袋订单件数", total=True),
            Column("Remarks", "备注"),
        ]

    def fetch(self, ctx: RunContext) -> list[dict[str, Any]]:
        if ctx.engine is None:
            raise RuntimeError("缺少数据库连接")
        return picking_data_dao.fetch(ctx.engine, ctx.biz_date)

    # ---------------------------------------------------------------- 渲染
    def build(self, wb: Workbook, rows: Sequence[dict[str, Any]], ctx: RunContext) -> Worksheet:
        cols = list(self.columns)
        headers = [st.bilingual(c.header, i18n.en_of(c.key)) for c in cols]
        n = len(cols)

        ws = wb.create_sheet(st.tab_name(self.sheet_name, self.sheet_name_en))
        ordered = sorted(rows, key=lambda r: (r.get("Owner_ID") or "", r.get("Store_ID") or ""))

        row = 1
        for (owner_id, owner_name), group in groupby(ordered, key=lambda r: (r.get("Owner_ID"), r.get("Owner_Name"))):
            data = list(group)
            st.apply_block_title(
                ws, row, n,
                st.heading(f"{owner_name or owner_id} Picking for Today {ctx.date_str()}",
                           f"{owner_name or owner_id} 今日拣货 {ctx.date_str()}"),
                right_text=f"Order Date: {ctx.order_date.strftime('%d-%m-%Y')}",
            )
            row += 1

            total_sku = sum(int(d.get("Total_Skus") or 0) for d in data)
            total_qty = sum(int(d.get("Order_Qty") or 0) for d in data)
            total_bag = sum(int(d.get("Order_Qty_With_Shopping_Bag") or 0) for d in data)
            st.apply_subtitle(
                ws, row, n,
                f"Order Qty = {total_qty:,}    ·    Total SKUS = {total_sku:,}    ·    "
                f"Order Qty With Shopping Bag = {total_bag:,}    ·    Owner {owner_id}",
            )
            row += 1

            st.apply_header(ws, row, headers)
            row += 1
            first = row
            for idx, d in enumerate(data, start=1):
                values = [
                    idx,
                    self.FEEDBACK_TIME,
                    d.get("Store_Name"),
                    d.get("Store_ID"),
                    int(d.get("Total_Skus") or 0),
                    int(d.get("Order_Qty") or 0),
                    int(d.get("Order_Qty_With_Shopping_Bag") or 0),
                    d.get("Remarks") or "",
                ]
                for c, v in enumerate(values, start=1):
                    ws.cell(row=row, column=c, value=v)
                row += 1
            last = row - 1
            st.apply_data_rows(ws, first, last, n, [c.key for c in cols])
            st.add_zero_warn(ws, f"F{first}:F{last}")      # 零订单门店

            ws.cell(row=row, column=1, value=st.heading("Total", "合计"))
            ws.cell(row=row, column=5, value=total_sku)
            ws.cell(row=row, column=6, value=total_qty)
            ws.cell(row=row, column=7, value=total_bag)
            st.apply_total(ws, row, n, [c.key for c in cols])
            row += 2                                       # 区块间空 1 行

        if not rows:
            ws.cell(row=1, column=1, value=st.bilingual("（当日无拣货数据）", "(no picking data today)"))

        st.finish_sheet(ws, n, self.key, header_row=None)
        return ws
