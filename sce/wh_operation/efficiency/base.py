"""效率报表基类：4 个 Sheet 结构一致，仅取数 SQL 与日期列名不同。

各 handler 通过 ALIASES 把 SQL 别名映射到统一键名（brand/date/line/qty/...），
渲染层只认统一键名，从而 4 个 Sheet 共用同一套渲染逻辑。

合计行口径（设计文档 6.8）：只对 行数 / 件数 / 工时 求和，
速率按 总量 ÷ 总工时 重算，不对速率列求和。
"""
from __future__ import annotations

import logging
from abc import ABC, abstractmethod
from dataclasses import dataclass
from typing import Any, Sequence

from openpyxl import Workbook
from openpyxl.worksheet.worksheet import Worksheet

from sce.wh_operation.common.context import RunContext
from sce.wh_operation.excel import i18n
from sce.wh_operation.excel import styles as st

log = logging.getLogger(__name__)

# 统一键名 → 中文/表头含义（仅用于注释，实际表头由 EColumn 提供）
CANON_KEYS = (
    "brand", "date", "operator_count", "line", "qty", "minutes", "hours",
    "avg_rows_per_minute", "avg_pcs_per_minute", "avg_rows_per_hour", "avg_pcs_per_hour",
)


@dataclass(frozen=True)
class EColumn:
    key: str
    header: str
    kind: str = "text"     # text | date | int | hours | minutes | rate
    total: bool = False


class EfficiencyHandler(ABC):
    key: str = ""
    sheet_name: str = ""            # 英文名（源报表即英文，作为 Sheet 标签与英文标题）
    sheet_name_cn: str = ""         # 中文名（双语标题/标签用）
    has_title: bool = True          # Replenishment 无标题行
    available: bool = True          # 数据源未就绪时置 False，服务层跳过该 Sheet
    unavailable_reason: str = ""    # available=False 时的原因（写日志与邮件备注）
    rate_threshold: float | None = None

    #: 统一键名 → SQL 别名
    ALIASES: dict[str, str] = {}

    @property
    @abstractmethod
    def columns(self) -> Sequence[EColumn]:
        ...

    @abstractmethod
    def fetch(self, ctx: RunContext, start, end) -> list[dict[str, Any]]:
        ...

    def title(self, ctx: RunContext, start, end) -> str:
        period = f"{start:%Y-%m-%d} ~ {end:%Y-%m-%d}"
        return f"{st.heading(self.sheet_name, self.sheet_name_cn or self.sheet_name)}  {period}"

    # ---------------------------------------------------------------- 归一化
    def normalize(self, rows: Sequence[dict[str, Any]]) -> list[dict[str, Any]]:
        out: list[dict[str, Any]] = []
        for r in rows:
            item = {canon: r.get(alias) for canon, alias in self.ALIASES.items()}
            # 速率缺失时按 量 ÷ 工时 兜底（工时为 0 则留空，避免除零与误读）
            mins, hours = item.get("minutes") or 0, item.get("hours") or 0
            line, qty = item.get("line") or 0, item.get("qty") or 0
            fallback = {
                "avg_rows_per_minute": round(line / mins, 2) if mins else None,
                "avg_pcs_per_minute": round(qty / mins, 2) if mins else None,
                "avg_rows_per_hour": round(line / hours, 2) if hours else None,
                "avg_pcs_per_hour": round(qty / hours, 2) if hours else None,
            }
            for k, v in fallback.items():
                if item.get(k) is None:
                    item[k] = v
            out.append(item)
        return out

    # ---------------------------------------------------------------- 渲染
    def build(self, wb: Workbook, rows: Sequence[dict[str, Any]], ctx: RunContext,
              start=None, end=None) -> Worksheet:
        cols = list(self.columns)
        # 表头：英文来自 EColumn.header（与源报表一致），中文由 i18n.cn_of 提供
        headers = [st.bilingual(i18n.cn_of(c.key), c.header) for c in cols]
        fmt_keys = [c.key for c in cols]
        n = len(cols)
        start = start or ctx.start_date
        end = end or ctx.end_date
        data = self.normalize(rows)

        ws = wb.create_sheet(st.tab_name(self.sheet_name_cn or self.sheet_name, self.sheet_name))
        if self.has_title:
            st.apply_title(ws, 1, n, self.title(ctx, start, end))
            header_row = 2
        else:
            header_row = 1
        st.apply_header(ws, header_row, headers)

        first = header_row + 1
        for i, row in enumerate(data):
            for c, col in enumerate(cols, start=1):
                ws.cell(row=first + i, column=c, value=row.get(col.key))
        last = first + len(data) - 1

        if data:
            st.apply_data_rows(ws, first, last, n, fmt_keys)
            self._formats(ws, cols, first, last)
            self._total(ws, cols, data, last + 1, fmt_keys)
            self._highlights(ws, cols, first, last)
        else:
            cell = ws.cell(row=first, column=1,
                           value=st.bilingual("（区间内无数据）", "(no data in period)"))
            cell.font = st.Font(name=st.FONT_NAME, size=10, italic=True,
                                color=st.Color(rgb=f"FF{st.P.text_muted}"))

        st.finish_sheet(ws, n, "efficiency", header_row=header_row)
        return ws

    @staticmethod
    def _formats(ws: Worksheet, cols: Sequence[EColumn], first: int, last: int) -> None:
        fmt_map = {"date": "yyyy-mm-dd", "int": "#,##0", "hours": "0.00",
                   "minutes": "#,##0", "rate": "0.00"}
        for c, col in enumerate(cols, start=1):
            fmt = fmt_map.get(col.kind)
            if not fmt:
                continue
            for r in range(first, last + 1):
                cell = ws.cell(row=r, column=c)
                if cell.value is not None:
                    cell.number_format = fmt

    @staticmethod
    def _total(ws: Worksheet, cols: Sequence[EColumn], data: Sequence[dict[str, Any]],
               row: int, headers: Sequence[str]) -> None:
        def s(key: str) -> float:
            return sum(float(r.get(key) or 0) for r in data)

        line, qty, minutes, hours = s("line"), s("qty"), s("minutes"), s("hours")
        derived = {
            "avg_rows_per_minute": round(line / minutes, 2) if minutes else None,
            "avg_pcs_per_minute": round(qty / minutes, 2) if minutes else None,
            "avg_rows_per_hour": round(line / hours, 2) if hours else None,
            "avg_pcs_per_hour": round(qty / hours, 2) if hours else None,
        }
        totals = {"line": line, "qty": qty, "minutes": minutes, "hours": round(hours, 2)}

        ws.cell(row=row, column=1, value=st.heading("Total", "合计"))
        for c, col in enumerate(cols, start=1):
            if c == 1:
                continue
            if col.key in totals:
                ws.cell(row=row, column=c, value=totals[col.key])
            elif col.key in derived:
                ws.cell(row=row, column=c, value=derived[col.key])
        st.apply_total(ws, row, len(cols), headers)

    def _highlights(self, ws: Worksheet, cols: Sequence[EColumn], first: int, last: int) -> None:
        """工时=0 但有量 → 整行红底（数据异常）；可选速率阈值标红。"""
        min_idx = next((i for i, c in enumerate(cols, start=1) if c.key == "minutes"), None)
        qty_idx = next((i for i, c in enumerate(cols, start=1) if c.key == "qty"), None)
        if min_idx and qty_idx:
            rng = f"A{first}:{st.get_column_letter(len(cols))}{last}"
            st.add_formula_warn(
                ws, rng,
                f"AND(${st.get_column_letter(min_idx)}{first}=0,${st.get_column_letter(qty_idx)}{first}>0)",
            )

        if self.rate_threshold:
            for i, c in enumerate(cols, start=1):
                if c.kind != "rate":
                    continue
                letter = st.get_column_letter(i)
                ws.conditional_formatting.add(
                    f"{letter}{first}:{letter}{last}",
                    st.CellIsRule(
                        operator="lessThan", formula=[str(self.rate_threshold)],
                        font=st.Font(name=st.FONT_NAME, size=10, color=st.Color(rgb=f"FF{st.P.warn}")),
                    ),
                )
