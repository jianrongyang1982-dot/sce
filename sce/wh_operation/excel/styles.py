"""Excel 视觉与样式（双档：朴素 / 配色主题）。

默认 **朴素档**（ENABLED=False）：
    无底色、无斑马纹、无条件格式；仅保留加粗表头、细边框、
    数字格式、冻结窗格、自动筛选、列宽自适应与打印设置。

`configure(enabled=True, zebra=True, highlights=True)` 切到 **配色主题档**
（设计文档 6.9 的 warehouse theme）：深蓝标题/表头、浅蓝合计、斑马纹、
语义色条件格式、Sheet Tab 色。

落地位置：warehouse_daily_report/sce/wh_operation/excel/styles.py
"""
from __future__ import annotations

from dataclasses import dataclass
from typing import Iterable, Sequence

from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.styles import Alignment, Border, Color, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.properties import PageSetupProperties
from openpyxl.worksheet.worksheet import Worksheet


# --------------------------------------------------------------------------- 调色板
@dataclass(frozen=True)
class Palette:
    """配色主题档使用的调色板（朴素档不使用）。"""

    primary: str = "1F3864"
    secondary: str = "2F5597"
    tint: str = "D9E2F3"
    tint_soft: str = "EEF2F8"
    block: str = "E7ECF6"
    zebra: str = "F2F5FA"

    border: str = "B4C0D3"
    border_strong: str = "1F3864"
    text: str = "1A1A1A"
    text_muted: str = "5A6472"
    text_zero: str = "8C96A3"
    white: str = "FFFFFF"

    warn: str = "C00000"
    warn_bg: str = "FCE4E4"
    alert: str = "BF6000"
    alert_bg: str = "FFF0DC"
    ok: str = "2E7D32"
    ok_bg: str = "E8F5E9"

    accent_row: str = "FBF0F5"


P = Palette()

SHEET_TAB_COLORS: dict[str, str] = {
    "container_receiving": "1F4E79",
    "store_return": "1F6F6B",
    "picking_data": "3C4E8C",
    "no_picking_location": "B45F06",
    "po_no_picking_location": "A6431F",
    "inv_item_not_in_pick_loc": "8E3B5E",
    "efficiency": "2F5597",
    "delivery_data": "C55A11",
}

# --------------------------------------------------------------------------- 全局开关
FONT_NAME = "Microsoft YaHei"
FONT_NAME_FALLBACK = "SimSun"

ENABLED = False        # 配色主题总开关；False = 朴素档
ZEBRA = False          # 斑马纹（仅配色档生效）
HIGHLIGHTS = False     # 条件格式（仅配色档生效）

# 表头/标题语言：en_cn（英文在上、中文在下，默认）| cn_en | en | zh
LANGS = ("en_cn", "cn_en", "en", "zh")
LANG = "en_cn"

# 数字格式：按列 key / 表头关键字匹配（忽略大小写，先命中先生效）
# 注意：规则里只有日期、没有时间。SQL 取出的 operatedate / editdate 是 DATETIME，
# 含时分秒，若被 "yyyy-mm-dd" 截断就只剩日期。需要完整时间戳的列应在 handler 里
# 用 Column(fmt=DATETIME_FORMAT) 显式覆盖（base_handler._apply_formats 后执行，优先级更高）。
DATE_FORMAT = "yyyy-mm-dd"
DATETIME_FORMAT = "yyyy-mm-dd hh:mm:ss"

_FORMAT_RULES: list[tuple[tuple[str, ...], str]] = [
    (("hours",), "0.00"),
    (("minutes",), "#,##0"),
    (("percent", "pct"), "0.00%"),
    (("avg_", "rate", "ratio"), "0.00"),
    (("qty", "line", "count", "amount", "sku", "flag"), "#,##0"),
    (("date",), DATE_FORMAT),
]


def configure(font_name: str | None = None, font_size: int | None = None,
              enabled: bool | None = None, zebra: bool | None = None,
              highlights: bool | None = None, lang: str | None = None) -> None:
    """由 settings.style 注入外观开关。"""
    global FONT_NAME, ENABLED, ZEBRA, HIGHLIGHTS, LANG
    if font_name:
        FONT_NAME = font_name
    if enabled is not None:
        ENABLED = bool(enabled)
    if zebra is not None:
        ZEBRA = bool(zebra)
    if highlights is not None:
        HIGHLIGHTS = bool(highlights)
    if lang:
        LANG = lang if lang in LANGS else "en_cn"


def bilingual(cn: str, en: str) -> str:
    """按 LANG 合成表头：en_cn = 英文在上、中文在下。"""
    if not en:
        return cn
    if not cn:
        return en
    if LANG == "en":
        return en
    if LANG == "zh":
        return cn
    return f"{en}\n{cn}" if LANG == "en_cn" else f"{cn}\n{en}"


def heading(en: str, cn: str) -> str:
    """标题行：两种语言同处一行，用空格分隔。"""
    if not cn:
        return en
    if not en:
        return cn
    if LANG == "en":
        return en
    if LANG == "zh":
        return cn
    return f"{en} {cn}" if LANG == "en_cn" else f"{cn} {en}"


def note(en: str, cn: str) -> str:
    """说明行：两种语言用竖线分隔，便于一眼区分。"""
    if not cn:
        return en
    if not en:
        return cn
    if LANG == "en":
        return en
    if LANG == "zh":
        return cn
    return f"{en} ｜ {cn}" if LANG == "en_cn" else f"{cn} ｜ {en}"


def tab_name(cn: str, en: str) -> str:
    """Sheet 标签名：英文模式用英文名，中文模式用中文名。"""
    if LANG == "zh":
        return cn or en
    return en or cn


def header_height() -> float:
    """双语表头需要两行高度。"""
    return 34 if LANG in ("en_cn", "cn_en") else 24


def _display_width(text: str) -> int:
    """按显示宽度计：中文/全角算 2，ASCII 算 1。"""
    return sum(2 if ord(ch) > 127 else 1 for ch in text)


def note_height(text: str, ncols: int) -> float:
    """说明行高度（粗估）：按显示宽度与列数估算需要几行。"""
    if LANG not in ("en_cn", "cn_en"):
        return 18
    per_line = max(24, ncols * 11)
    lines = max(1, -(-_display_width(text) // per_line))
    return min(90, 13 * lines + 6)


def fit_note_row(ws: Worksheet, row: int, ncols: int, text: str) -> None:
    """按合并区「实际列宽之和」重算说明行行高（须在 autofit_columns 之后调用）。

    Excel 不会自动撑高合并单元格，这里按列宽累计换算每行可容纳的字符数，
    避免窄表（如 7 列）上说明文字被裁掉。
    """
    if LANG not in ("en_cn", "cn_en"):
        ws.row_dimensions[row].height = 18
        return
    total = 0.0
    for col in range(1, ncols + 1):
        total += ws.column_dimensions[get_column_letter(col)].width or 8.43
    per_line = max(20.0, total * 1.0)
    lines = max(1, -(-_display_width(text) // int(per_line)))
    ws.row_dimensions[row].height = min(90, 13 * lines + 6)


def number_format_for(header: str) -> str | None:
    low = header.lower()
    for keywords, fmt in _FORMAT_RULES:
        if any(k in low for k in keywords):
            return fmt
    return None


# --------------------------------------------------------------------------- 基础构造
def _fill(hex_color: str) -> PatternFill:
    """配色档返回实心填充；朴素档返回无填充。"""
    if not ENABLED:
        return PatternFill()
    c = Color(rgb=f"FF{hex_color}")
    return PatternFill(start_color=c, end_color=c, fill_type="solid")


def _ink(color: str = P.text) -> Color:
    """配色档按传入色；朴素档统一正文黑。"""
    return Color(rgb=f"FF{color}" if ENABLED else f"FF{P.text}")


def _on_dark() -> Color:
    """深底上的文字：配色档白色，朴素档黑色。"""
    return Color(rgb=f"FF{P.white}" if ENABLED else f"FF{P.text}")


def _thin(color: str = P.border) -> Side:
    return Side(style="thin", color=Color(rgb=f"FF{color}"))


def _box(color: str = P.border) -> Border:
    s = _thin(color)
    return Border(left=s, right=s, top=s, bottom=s)


def _rule_side() -> Side:
    """朴素档用一条下边线代替色块来区分表头/合计。"""
    color = P.border_strong if ENABLED else "333333"
    return Side(style="medium", color=Color(rgb=f"FF{color}"))


# --------------------------------------------------------------------------- 行级样式
def apply_title(ws: Worksheet, row: int, ncols: int, text: str, height: float = 28) -> None:
    """标题行。配色档：深蓝底白字 14pt；朴素档：黑字 12pt 加粗 + 下边线。"""
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncols)
    c = ws.cell(row=row, column=1, value=text)
    c.font = Font(name=FONT_NAME, size=14 if ENABLED else 12, bold=True, color=_on_dark())
    c.fill = _fill(P.primary)
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    if not ENABLED:
        c.border = Border(bottom=Side(style="medium", color=Color(rgb="FF333333")))
    for col in range(2, ncols + 1):
        ws.cell(row=row, column=col).fill = _fill(P.primary)
    ws.row_dimensions[row].height = height


def apply_subtitle(ws: Worksheet, row: int, ncols: int, text: str, height: float = 18) -> None:
    """口径说明行：灰色 9pt 斜体；配色档另加浅底。双语时允许换行。"""
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncols)
    c = ws.cell(row=row, column=1, value=text)
    c.font = Font(name=FONT_NAME, size=9, italic=True, color=Color(rgb=f"FF{P.text_muted}"))
    c.fill = _fill(P.tint_soft)
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1,
                            wrap_text=LANG in ("en_cn", "cn_en"))
    for col in range(2, ncols + 1):
        ws.cell(row=row, column=col).fill = _fill(P.tint_soft)
    ws.row_dimensions[row].height = height


def apply_header(ws: Worksheet, row: int, headers: Sequence[str],
                 height: float | None = None) -> None:
    """表头行：加粗居中换行 + 四边细框；配色档另加深蓝底白字。"""
    for idx, name in enumerate(headers, start=1):
        c = ws.cell(row=row, column=idx, value=name)
        c.font = Font(name=FONT_NAME, size=10, bold=True, color=_on_dark())
        c.fill = _fill(P.secondary)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = _box() if ENABLED else Border(left=_thin(), right=_thin(),
                                                 top=_thin(), bottom=_rule_side())
    ws.row_dimensions[row].height = height if height is not None else header_height()


def apply_block_title(
    ws: Worksheet,
    row: int,
    ncols: int,
    text: str,
    height: float = 22,
    right_text: str | None = None,
    right_span: int = 3,
) -> None:
    """分块标题（每日拣货数据按货主分块）：左侧标题 + 右上角 Order Date。"""
    ws.cell(row=row, column=1).fill = _fill(P.primary)

    title_end = ncols - right_span if right_text else ncols
    ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=title_end)
    c = ws.cell(row=row, column=2, value=text)
    c.font = Font(name=FONT_NAME, size=11, bold=True, color=_ink(P.primary))
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    if not ENABLED:
        c.border = Border(bottom=Side(style="thin", color=Color(rgb="FF808080")))

    for col in range(2, ncols + 1):
        ws.cell(row=row, column=col).fill = _fill(P.block)

    if right_text:
        ws.merge_cells(start_row=row, start_column=title_end + 1, end_row=row, end_column=ncols)
        rc = ws.cell(row=row, column=title_end + 1, value=right_text)
        rc.font = Font(name=FONT_NAME, size=10, bold=True, color=_ink(P.primary))
        rc.alignment = Alignment(horizontal="right", vertical="center", indent=1)

    ws.row_dimensions[row].height = height


def apply_data_rows(
    ws: Worksheet,
    first_row: int,
    last_row: int,
    ncols: int,
    headers: Sequence[str] | None = None,
    zebra: bool | None = None,
    align_right_cols: Iterable[int] = (),
) -> None:
    """数据行：细边框；数字右对齐、日期居中、文本左对齐。斑马纹仅配色档生效。"""
    stripe = ZEBRA if zebra is None else (zebra and ZEBRA)
    right = set(align_right_cols)
    for r in range(first_row, last_row + 1):
        striped = stripe and ((r - first_row) % 2 == 1)
        for col in range(1, ncols + 1):
            c = ws.cell(row=r, column=col)
            c.font = Font(name=FONT_NAME, size=10, color=Color(rgb=f"FF{P.text}"))
            c.border = _box()
            if striped:
                c.fill = _fill(P.zebra)
            hdr = headers[col - 1] if headers and col - 1 < len(headers) else ""
            fmt = number_format_for(hdr)
            if fmt and not isinstance(c.value, str):
                c.number_format = fmt
                c.alignment = Alignment(horizontal="right", vertical="center")
            elif fmt == "yyyy-mm-dd":
                c.alignment = Alignment(horizontal="center", vertical="center")
            else:
                c.alignment = Alignment(horizontal="left", vertical="center")
        ws.row_dimensions[r].height = 18


def apply_total(ws: Worksheet, row: int, ncols: int, headers: Sequence[str] | None = None) -> None:
    """合计行：加粗 + 上边线；配色档另加浅蓝底。"""
    for col in range(1, ncols + 1):
        c = ws.cell(row=row, column=col)
        c.font = Font(name=FONT_NAME, size=10, bold=True, color=_ink(P.primary))
        c.fill = _fill(P.tint)
        c.border = Border(left=_thin(), right=_thin(), bottom=_thin(), top=_rule_side())
        hdr = headers[col - 1] if headers and col - 1 < len(headers) else ""
        fmt = number_format_for(hdr)
        if fmt and not isinstance(c.value, str):
            c.number_format = fmt
            c.alignment = Alignment(horizontal="right", vertical="center")
        else:
            c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[row].height = 20


# --------------------------------------------------------------------------- 条件格式
def add_zero_gray(ws: Worksheet, cell_range: str) -> None:
    """数量为 0 → 灰字弱化。"""
    if not HIGHLIGHTS:
        return
    ws.conditional_formatting.add(
        cell_range,
        CellIsRule(operator="equal", formula=["0"],
                   font=Font(name=FONT_NAME, size=10, color=Color(rgb=f"FF{P.text_zero}"))),
    )


def add_zero_warn(ws: Worksheet, cell_range: str) -> None:
    """关键量为 0 → 红底红字。"""
    if not HIGHLIGHTS:
        return
    ws.conditional_formatting.add(
        cell_range,
        CellIsRule(operator="equal", formula=["0"], fill=_fill(P.warn_bg),
                   font=Font(name=FONT_NAME, size=10, bold=True, color=Color(rgb=f"FF{P.warn}"))),
    )


def add_formula_warn(ws: Worksheet, cell_range: str, formula: str) -> None:
    """自定义公式预警，formula 用相对引用（如 'AND($E3=0,$F3>0)'）。"""
    if not HIGHLIGHTS:
        return
    ws.conditional_formatting.add(
        cell_range,
        FormulaRule(formula=[formula], fill=_fill(P.warn_bg),
                    font=Font(name=FONT_NAME, size=10, bold=True, color=Color(rgb=f"FF{P.warn}"))),
    )


def add_accent_rows(ws: Worksheet, cell_range: str, color: str = P.accent_row) -> None:
    """差异类 Sheet 整行浅底。"""
    if not HIGHLIGHTS:
        return
    ws.conditional_formatting.add(cell_range, FormulaRule(formula=["TRUE"], fill=_fill(color)))


# --------------------------------------------------------------------------- 业务预警行
# 「滞留 / 超期」预警：整行浅红填充 + 深红字。
# 与上面的条件格式不同，这里**不受 ENABLED / HIGHLIGHTS 开关影响**——预警信息必须
# 始终可见，否则朴素档（enabled=false）下会静默丢失，运营就看不到滞留单据了。
ALERT_BG = "FFC7CE"      # 浅红填充
ALERT_FG = "9C0006"      # 深红文字


def apply_alert_row(ws: Worksheet, row: int, ncols: int) -> None:
    """整行浅红填充 + 深红字，保留既有对齐 / 数字格式 / 边框。

    只改填充色与字体颜色，不触碰 alignment / number_format / border，
    因此可以在 apply_data_rows / _apply_formats 之后安全叠加。
    """
    fill = PatternFill(start_color=Color(rgb=f"FF{ALERT_BG}"),
                       end_color=Color(rgb=f"FF{ALERT_BG}"), fill_type="solid")
    for col in range(1, ncols + 1):
        c = ws.cell(row=row, column=col)
        f = c.font
        c.fill = fill
        c.font = Font(name=f.name or FONT_NAME, size=f.size or 10,
                      bold=f.bold, italic=f.italic,
                      color=Color(rgb=f"FF{ALERT_FG}"))


# --------------------------------------------------------------------------- 版面
def autofit_columns(ws: Worksheet, min_width: float = 8, max_width: float = 40) -> None:
    """按内容估算列宽，中文按 2 字符宽计。

    合并区的左上角单元格（标题/说明/分块标题）不参与估算：
    它们的内容横跨多列，若计入会把首列撑到上限，挤扁真正的数据列。
    """
    anchors = {(rng.min_row, rng.min_col) for rng in ws.merged_cells.ranges}
    widths: dict[int, float] = {}
    for row in ws.iter_rows():
        for c in row:
            if c.value is None or (c.row, c.column) in anchors:
                continue
            w = sum(2 if ord(ch) > 127 else 1 for ch in str(c.value)) + 2
            widths[c.column] = max(widths.get(c.column, 0), w)
    for col, w in widths.items():
        ws.column_dimensions[get_column_letter(col)].width = max(min_width, min(max_width, w))


def setup_page(ws: Worksheet, ncols: int, title_rows: str | None = "1:2") -> None:
    """A4 横向、压到 1 页宽、重复表头、页脚页码。"""
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    if ws.sheet_properties.pageSetUpPr is None:
        ws.sheet_properties.pageSetUpPr = PageSetupProperties()
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_options.horizontalCentered = True
    if title_rows:
        ws.print_title_rows = title_rows
    ws.oddFooter.center.text = "第 &P 页 / 共 &N 页"
    ws.oddFooter.right.text = "&D &T"


def finish_sheet(ws: Worksheet, ncols: int, sheet_key: str,
                 header_row: int | None = None) -> None:
    """收尾：隐藏网格线、Tab 色（仅配色档）、冻结表头、自动筛选、列宽、打印设置。"""
    ws.sheet_view.showGridLines = False
    if ENABLED:
        tab = SHEET_TAB_COLORS.get(sheet_key)
        if tab:
            ws.sheet_properties.tabColor = Color(rgb=f"FF{tab}")
    if header_row:
        ws.freeze_panes = f"A{header_row + 1}"
        ws.auto_filter.ref = f"A{header_row}:{get_column_letter(ncols)}{ws.max_row}"
    autofit_columns(ws)
    setup_page(ws, ncols)
