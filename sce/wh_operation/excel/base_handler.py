"""报表 handler 基类：子类只声明列与取数，样式统一由 styles.py 施加。"""
from __future__ import annotations

import logging
from abc import ABC, abstractmethod
from dataclasses import dataclass
from decimal import Decimal
from typing import Any, Sequence

from openpyxl import Workbook
from openpyxl.worksheet.worksheet import Worksheet

from sce.wh_operation.common.context import RunContext
from sce.wh_operation.excel import i18n
from sce.wh_operation.excel import styles as st

log = logging.getLogger(__name__)


@dataclass(frozen=True)
class Column:
    key: str
    header: str
    fmt: str | None = None       # 覆盖按表头自动推断的数字格式
    total: bool = False          # 是否参与合计
    zero: str | None = None      # 'gray' | 'warn' | None：零值条件格式


class TableHandler(ABC):
    """标准明细表：标题 → 口径说明 → 表头 → 数据 → 合计。"""

    key: str = ""
    sheet_name: str = ""            # 中文名（标题行使用）
    sheet_name_en: str = ""         # 英文名（Sheet 标签与英文标题使用）
    title_tpl: str = "{sheet}"                        # 中文标题模板（日期由基类统一追加）
    title_en_tpl: str = "{sheet_en}"                  # 英文标题模板
    subtitle_tpl: str = "统计区间 {date} · 生成时间 {now}"
    subtitle_en: str = "Period {date} · Generated {now}"
    empty_hint: str = ""            # 无数据时的排查提示（写日志）
    empty_note: str = ""            # 无数据时写在表内的中文说明
    empty_note_en: str = ""         # 无数据时写在表内的英文说明
    enable_filter: bool = True
    zebra: bool = True              # 差异类 Sheet 可关掉斑马纹，改用整行浅底
    accent: str | None = None       # 整行浅底色值（如 P.alert_bg）

    @property
    @abstractmethod
    def columns(self) -> Sequence[Column]:
        ...

    @abstractmethod
    def fetch(self, ctx: RunContext) -> list[dict[str, Any]]:
        ...

    def row_alert(self, row: dict[str, Any], ctx: RunContext) -> bool:
        """子类覆盖：返回 True 时整行浅红填充 + 深红字（业务预警，始终生效）。

        典型用法：集装箱收货页「验收日期距业务日超过 5 天」的滞留行。
        默认不预警；标红不受配色开关（enabled / highlight_rules）影响。
        """
        return False

    # ---------------------------------------------------------------- 文本
    def title(self, ctx: RunContext) -> str:
        """标题 = 英文名 中文名 · 日期（日期只出现一次）。"""
        args = {
            "sheet": self.sheet_name,
            "sheet_en": self.sheet_name_en or self.sheet_name,
            "date": ctx.date_str(),
        }
        cn = (self.title_tpl or "{sheet}").format(**args)
        en = (self.title_en_tpl or "{sheet_en}").format(**args)
        return f"{st.heading(en, cn)} · {ctx.date_str()}"

    def subtitle(self, ctx: RunContext) -> str:
        args = {"date": ctx.date_str(), "now": ctx.now.strftime("%Y-%m-%d %H:%M")}
        return st.note(self.subtitle_en.format(**args) if self.subtitle_en else "",
                       self.subtitle_tpl.format(**args))

    # ---------------------------------------------------------------- 渲染
    def build(self, wb: Workbook, rows: Sequence[dict[str, Any]], ctx: RunContext) -> Worksheet:
        cols = list(self.columns)
        headers = [st.bilingual(c.header, i18n.en_of(c.key)) for c in cols]
        n = len(cols)

        ws = wb.create_sheet(st.tab_name(self.sheet_name, self.sheet_name_en or self.sheet_name))
        st.apply_title(ws, 1, n, self.title(ctx))
        sub = self.subtitle(ctx)
        st.apply_subtitle(ws, 2, n, sub, height=st.note_height(sub, n))
        st.apply_header(ws, 3, headers)

        first = 4
        for i, row in enumerate(rows):
            for c, col in enumerate(cols, start=1):
                ws.cell(row=first + i, column=c, value=row.get(col.key))
        last = first + len(rows) - 1

        if rows:
            # 数字格式与对齐按「列 key」推断：双语表头（"Owner ID\n货主编码"）无法做关键字匹配
            fmt_keys = [c.key for c in cols]
            st.apply_data_rows(ws, first, last, n, fmt_keys, zebra=self.zebra)
            if self.accent:
                st.add_accent_rows(ws, f"A{first}:{st.get_column_letter(n)}{last}", self.accent)
            self._apply_formats(ws, cols, first, last)
            self._apply_highlights(ws, cols, first, last)
            self._apply_row_alerts(ws, rows, first, n, ctx)
            if any(c.total for c in cols):
                self._write_total(ws, cols, rows, last + 1)
                st.apply_total(ws, last + 1, n, fmt_keys)
        else:
            cell = ws.cell(row=first, column=1, value=st.bilingual("（无数据）", "(no data)"))
            cell.font = st.Font(name=st.FONT_NAME, size=10, italic=True,
                                color=st.Color(rgb=f"FF{st.P.text_muted}"))
            if self.empty_note or self.empty_note_en:
                # 差异表为空容易被误读为「漏数」，在表内直接说明口径
                ws.merge_cells(start_row=first + 1, start_column=1,
                               end_row=first + 1, end_column=n)
                note = ws.cell(row=first + 1, column=1,
                               value=st.bilingual(self.empty_note, self.empty_note_en))
                note.font = st.Font(name=st.FONT_NAME, size=9, italic=True,
                                    color=st.Color(rgb=f"FF{st.P.text_muted}"))
                note.alignment = st.Alignment(horizontal="left", vertical="center",
                                              wrap_text=True)
                ws.row_dimensions[first + 1].height = 30
            if self.empty_hint:
                log.warning("%s 无数据。%s", self.sheet_name, self.empty_hint)

        header_row = 3 if self.enable_filter else None
        st.finish_sheet(ws, n, self.key, header_row=header_row)
        st.fit_note_row(ws, 2, n, sub)      # 列宽确定后再撑高说明行
        return ws

    # ---------------------------------------------------------------- 内部
    @staticmethod
    def _apply_formats(ws: Worksheet, cols: Sequence[Column], first: int, last: int) -> None:
        for c, col in enumerate(cols, start=1):
            if not col.fmt:
                continue
            for r in range(first, last + 1):
                cell = ws.cell(row=r, column=c)
                if cell.value is not None:
                    cell.number_format = col.fmt

    @staticmethod
    def _apply_highlights(ws: Worksheet, cols: Sequence[Column], first: int, last: int) -> None:
        for idx, col in enumerate(cols, start=1):
            if not col.zero:
                continue
            letter = st.get_column_letter(idx)
            rng = f"{letter}{first}:{letter}{last}"
            (st.add_zero_gray if col.zero == "gray" else st.add_zero_warn)(ws, rng)

    def _apply_row_alerts(self, ws: Worksheet, rows: Sequence[dict[str, Any]],
                          first: int, ncols: int, ctx: RunContext) -> None:
        """逐行判定业务预警，命中则整行标红（无条件，不受配色开关影响）。"""
        for i, row in enumerate(rows):
            if self.row_alert(row, ctx):
                st.apply_alert_row(ws, first + i, ncols)

    @staticmethod
    def _write_total(ws: Worksheet, cols: Sequence[Column], rows: Sequence[dict[str, Any]], row: int) -> None:
        ws.cell(row=row, column=1, value=st.heading("Total", "合计"))
        for c, col in enumerate(cols, start=1):
            if not col.total:
                continue
            total: Any = 0
            for r in rows:
                v = r.get(col.key)
                # OceanBase/MySQL 的 SUM() 返回 Decimal，只认 int/float 会把整列合计算成 0
                # （集装箱收货 / 门店退货验收两页曾因此恒显示 0）。
                if isinstance(v, (int, float, Decimal)) and not isinstance(v, bool):
                    total += v
            ws.cell(row=row, column=c, value=round(total, 2) if isinstance(total, float) else total)
