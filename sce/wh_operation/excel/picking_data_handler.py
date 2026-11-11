"""报表三：每日拣货数据。同一 Sheet 内按货主分块，不新增 Sheet。

- W01 / W03：按门店聚合（picking_data.sql），原版式。
- W02（DZL）：按门店 × 品类拆分（picking_data_w02.sql），把品类透视成
  SHOES / ACCESSORIES-GWP / SHOPPING BAGS 三列，对齐 DZL 传统版式。
"""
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

# W02 品类（ownercateid 前三码）→ 列
GROUP_SHOES = "200"        # Shoes
GROUP_ACCESSORIES = "201"  # Accessories / GWP
GROUP_SHOPPING_BAG = "202" # Material（购物袋口径）

# 按用户要求排除的门店：DZL AMC，其 Material 505 与 D36 重复，图2 未列。
W02_EXCLUDED_STORES = {"D31"}

# W02 区块标题沿用图2 的品牌名（DB 里 owner_name 是 "TS Warehouse"）。
W02_DISPLAY_NAME = "DZL"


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
        rows = picking_data_dao.fetch(ctx.engine, ctx.biz_date)
        # W02 用「门店 × 品类」明细替换其聚合行，其余货主保持原口径
        w02 = picking_data_dao.fetch_w02(ctx.engine, ctx.biz_date)
        return [r for r in rows if r.get("Owner_ID") != "W02"] + w02

    # ---------------------------------------------------------------- 渲染
    def build(self, wb: Workbook, rows: Sequence[dict[str, Any]], ctx: RunContext) -> Worksheet:
        std_cols = list(self.columns)
        std_headers = [st.bilingual(c.header, i18n.en_of(c.key)) for c in std_cols]
        w02_headers = self._w02_headers()
        n_std = len(std_cols)
        n_w02 = len(w02_headers)
        n = max(n_std, n_w02)

        ws = wb.create_sheet(st.tab_name(self.sheet_name, self.sheet_name_en))
        ordered = sorted(rows, key=lambda r: (r.get("Owner_ID") or "", r.get("Store_ID") or ""))

        row = 1
        for (owner_id, owner_name), group in groupby(
                ordered, key=lambda r: (r.get("Owner_ID"), r.get("Owner_Name"))):
            data = list(group)
            if owner_id == "W02":
                row = self._render_w02_block(ws, row, data, ctx, n_w02, w02_headers)
            else:
                row = self._render_std_block(ws, row, owner_id, owner_name, data, ctx,
                                             n_std, std_headers, std_cols)

        if not rows:
            ws.cell(row=1, column=1, value=st.bilingual("（当日无拣货数据）", "(no picking data today)"))

        st.finish_sheet(ws, n, self.key, header_row=None)
        return ws

    # ---------------------------------------------------------------- 标准块
    def _render_std_block(self, ws: Worksheet, row: int, owner_id: str, owner_name: str,
                          data: list[dict[str, Any]], ctx: RunContext, n: int,
                          headers: Sequence[str], cols: Sequence[Column]) -> int:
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
        return row + 2                                 # 区块间空 1 行

    # ---------------------------------------------------------------- W02 块
    def _w02_headers(self) -> list[str]:
        return [
            st.bilingual("序号", "No."),
            st.bilingual("反馈时间", "Feedback Time"),
            st.bilingual("门店名称", "Store Name"),
            st.bilingual("门店编码", "Store Code"),
            st.bilingual("SKU 总数", "Total SKUS"),
            st.bilingual("订单件数", "TOTAL ORDER QTY (ITEMS)"),
            st.bilingual("鞋类件数", "TOTAL SHOES ORDER QTY"),
            st.bilingual("配件/GWP 件数", "TOTAL ACCESSORIES/GWP ORDER QTY"),
            st.bilingual("购物袋件数", "TOTAL SHOPPING BAGS ORDER QTY"),
            st.bilingual("备注", "Remarks"),
        ]

    @staticmethod
    def _pivot_w02(data: Sequence[dict[str, Any]]) -> dict[tuple, dict[str, int]]:
        """把「门店 × 品类」明细透视成每店一行：sku / total / shoes / acc / bag。

        total 取全部品类合计（= 图2 每行各列相加）；三列仅按 200/201/202 归集。
        """
        stores: dict[tuple, dict[str, int]] = {}
        for r in data:
            sid = str(r.get("Store_ID") or "").strip()
            if sid.upper() in W02_EXCLUDED_STORES:
                continue
            d = stores.setdefault((r.get("Store_ID"), r.get("Store_Name")),
                                  {"sku": 0, "total": 0, "shoes": 0, "acc": 0, "bag": 0})
            d["sku"] += int(r.get("Total_Skus") or 0)
            qty = int(r.get("Order_Qty_With_Shopping_Bag") or 0)
            d["total"] += qty
            g = str(r.get("Group_No") or "")
            if g == GROUP_SHOES:
                d["shoes"] += qty
            elif g == GROUP_ACCESSORIES:
                d["acc"] += qty
            elif g == GROUP_SHOPPING_BAG:
                d["bag"] += qty
        return stores

    def _render_w02_block(self, ws: Worksheet, row: int,
                          data: list[dict[str, Any]], ctx: RunContext, n: int,
                          headers: Sequence[str]) -> int:
        stores = self._pivot_w02(data)
        total_sku = sum(d["sku"] for d in stores.values())
        total_qty = sum(d["total"] for d in stores.values())
        total_shoes = sum(d["shoes"] for d in stores.values())
        total_acc = sum(d["acc"] for d in stores.values())
        total_bag = sum(d["bag"] for d in stores.values())

        st.apply_block_title(
            ws, row, n,
            st.heading(f"{W02_DISPLAY_NAME} Picking for Today {ctx.date_str()}",
                       f"{W02_DISPLAY_NAME} 今日拣货 {ctx.date_str()}"),
            right_text=f"Order Date: {ctx.order_date.strftime('%d-%m-%Y')}",
        )
        row += 1

        st.apply_subtitle(
            ws, row, n,
            f"Order Qty = {total_qty:,}    ·    Total SKUS = {total_sku:,}    ·    "
            f"Shoes = {total_shoes:,}    ·    Accessories/GWP = {total_acc:,}    ·    "
            f"Shopping Bags = {total_bag:,}    ·    Owner W02",
        )
        row += 1

        st.apply_header(ws, row, headers)
        row += 1
        first = row
        for idx, ((sid, name), d) in enumerate(sorted(stores.items()), start=1):
            values = [idx, self.FEEDBACK_TIME, name, sid,
                      d["sku"], d["total"], d["shoes"], d["acc"], d["bag"], ""]
            for c, v in enumerate(values, start=1):
                ws.cell(row=row, column=c, value=v)
            row += 1
        last = row - 1

        fmt_keys = ["No.", "Feedback_Time", "Store_Name", "Store_ID",
                    "Total_Skus", "Total_Order_Qty", "Shoes_Qty",
                    "Accessories_Qty", "Shopping_Bag_Qty", "Remarks"]
        st.apply_data_rows(ws, first, last, n, fmt_keys)

        ws.cell(row=row, column=1, value=st.heading("Total", "合计"))
        for col, val in ((5, total_sku), (6, total_qty), (7, total_shoes),
                         (8, total_acc), (9, total_bag)):
            ws.cell(row=row, column=col, value=val)
        st.apply_total(ws, row, n, fmt_keys)
        return row + 2
