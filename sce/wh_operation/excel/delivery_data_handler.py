"""配送数据 Delivery Data（派车单 × 车牌 明细）。

与前几张效率页不同，这是一张**明细表**而非「货主 × 日期」聚合表，
因此走 TableHandler（标题 → 口径说明 → 表头 → 数据 → 合计），
而不是 EfficiencyHandler。

口径：
    一行 = 一张派车单（omdispatch.sheetid）× 一个车牌（carno）
    箱数 = 该派车单下已装载 LPN 明细条数（omloadlpnitem.lpnname）
    状态 = flag 0 -> dispatched（已派车） / flag 100 -> loaded（已装车）
    期间按计划日期 plandate 归集，由 :startDate / :endDate 控制（含边界）

注意：SQL 返回的 Box_Count 是 Decimal，而 TableHandler 的合计行只累加
int / float，因此这里统一转成 int，否则合计列会静默为空。
"""
from __future__ import annotations

from typing import Any, Sequence

from sce.wh_operation.common.context import RunContext
from sce.wh_operation.dao.base import query
from sce.wh_operation.excel import styles as st
from sce.wh_operation.excel.base_handler import Column, TableHandler


class DeliveryDataHandler(TableHandler):
    key = "delivery_data"
    sheet_name = "配送数据"
    sheet_name_en = "Delivery Data"
    empty_hint = "检查该期间是否存在派车单（omdispatch.flag in (0, 100)）且 plandate 落在统计区间内。"
    empty_note = "该期间无派车单，或计划日期不在统计区间内。"
    empty_note_en = "No dispatch sheets in this period (plandate outside the range)."

    def __init__(self, start=None, end=None):
        # 期间由 efficiency_service 传入（与其它效率页同一窗口），
        # TableHandler 的 fetch(ctx) 签名不含起止日期，故在此挂载。
        self.start = start
        self.end = end

    def _period(self, ctx: RunContext) -> str:
        if self.start and self.end:
            return f"{self.start:%Y-%m-%d} ~ {self.end:%Y-%m-%d}"
        return ctx.date_str()

    def title(self, ctx: RunContext) -> str:
        return f"{st.heading(self.sheet_name_en, self.sheet_name)}  {self._period(ctx)}"

    def subtitle(self, ctx: RunContext) -> str:
        now = ctx.now.strftime("%Y-%m-%d %H:%M")
        return st.note(
            "One row per dispatch sheet x car plate; Box Count = loaded LPN lines "
            f"(flag 0 = dispatched, 100 = loaded); generated {now}",
            "一行 = 一张派车单 × 一个车牌；箱数 = 已装载 LPN 明细条数"
            f"（flag 0 = 已派车，100 = 已装车）；生成时间 {now}",
        )

    @property
    def columns(self) -> Sequence[Column]:
        return [
            Column("Dispatch_No", "配送单号"),
            Column("Car_No", "车牌号"),
            Column("Car_Name", "车型"),
            Column("Driver_No", "司机编码"),
            Column("Driver_Name", "司机姓名"),
            Column("Store_Name", "门店"),
            Column("Plan_Date", "计划日期"),
            Column("Dispatch_Status", "状态"),
            Column("Box_Count", "箱数", total=True),
        ]

    def fetch(self, ctx: RunContext) -> list[dict[str, Any]]:
        if ctx.engine is None:
            raise RuntimeError("缺少数据库连接")
        rows = query(ctx.engine, "delivery_data.sql",
                     {"startDate": self.start, "endDate": self.end}, log_sql=True)
        out: list[dict[str, Any]] = []
        for r in rows:
            item = dict(r)
            v = item.get("Box_Count")
            item["Box_Count"] = int(v) if v is not None else 0
            out.append(item)
        return out
