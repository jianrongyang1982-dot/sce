"""
作业效率报表（WH_Efficiency_Report）邮件正文生成模块

2026-11-11 新增：附件保持 8 页工作簿不变，正文改为一封「英文数据交付型」邮件，
按业务口径分 4 节，每节内嵌当日（biz_date）的小表，收件人不打开附件也能看到关键数字。

四节与页签的对应关系（按用户确认）:
    1. Daily Receiving & Putaway Data
        1.1 Receive Efficiency          -> 「Receive Efficiency」今日
        1.2 Putaway Efficiency          -> 「Putaway Efficiency」今日
    2. Daily Picking & Replenishment Data & Scan Data
        2.1 Pick Efficiency             -> 「Pick Efficiency」今日
        2.2 Replenishment Efficiency    -> 「Replenishment Efficiency」今日
        2.3 Scan Efficiency             -> 「Scan Efficiency」今日
    3. Store Returns & Putaway Data
        3.1 Return Receive Efficiency   -> 「Return Receive Efficiency」今日
        3.2 Return Putaway Efficiency   -> 「Return Putaway Efficiency」今日
    4. Daily Delivery Performance Data  -> 「Delivery Data」今日派车单明细
       （该页本身是最近 30 天窗口，正文只列当天）

设计约束:
    - 只吃已取好的行（data_map），不重新查库、不解析 Excel，
      因此邮件数字与附件同源同口径。
    - 纯 HTML + 内联样式，兼容 Outlook / Gmail；不引用外部 CSS、不用 flex/grid。
    - 效率页用统一键名（brand/date/line/qty/minutes/hours/avg_*），
      即 efficiency.base.EfficiencyHandler.normalize() 的输出。
"""
from __future__ import annotations

import html
from datetime import date, datetime
from typing import Any, Dict, List, Optional, Sequence, Tuple

# ---------------------------------------------------------------------------
# 样式常量（内联，邮件客户端兼容性最好）
# ---------------------------------------------------------------------------
_TH = ("border:1px solid #b4c7e7;background:#d9e2f3;padding:4px 8px;"
       "text-align:center;font-weight:600;white-space:nowrap;")
_TD = "border:1px solid #d9d9d9;padding:3px 8px;"
_TD_L = _TD + "text-align:left;white-space:nowrap;"
_TD_R = _TD + "text-align:right;"
_TD_C = _TD + "text-align:center;"
_TABLE = ("border-collapse:collapse;font-family:'Segoe UI',Arial,sans-serif;"
          "font-size:12px;margin:6px 0 6px;")
_SRC = "color:#666;font-size:11px;margin:2px 0 10px;"
_H2 = ("font-family:'Segoe UI',Arial,sans-serif;font-size:14px;color:#1f4e79;"
       "margin:18px 0 4px;")
_H3 = ("font-family:'Segoe UI',Arial,sans-serif;font-size:12.5px;color:#1f4e79;"
       "margin:12px 0 3px;")
_P = ("font-family:'Segoe UI',Arial,sans-serif;font-size:13px;"
      "line-height:1.6;margin:8px 0;")
_TOTAL_ROW = "background:#fff2cc;font-weight:600;"

#: 效率页在邮件里展示的列（附件里 11 列全给会挤成一团，这里取 KPI 主干）
_HEADERS = ("Brand", "Operators", "Lines", "Qty",
            "Work Minutes", "Work Hours", "Rows/Hour", "Pcs/Hour")

_DELIVERY_HEADERS = ("Dispatch No", "Car No", "Store", "Plan Date",
                     "Status", "Box Count")

#: (节标题, ((小节标题, data_map 键), ...))
_SECTIONS: Tuple[Tuple[str, Tuple[Tuple[str, str], ...]], ...] = (
    ("1. Daily Receiving &amp; Putaway Data", (
        ("1.1 Receive Efficiency", "receive_efficiency"),
        ("1.2 Putaway Efficiency", "putaway_efficiency"),
    )),
    ("2. Daily Picking &amp; Replenishment Data &amp; Scan Data", (
        ("2.1 Pick Efficiency", "pick_efficiency"),
        ("2.2 Replenishment Efficiency", "replenishment_efficiency"),
        ("2.3 Scan Efficiency", "scan_efficiency"),
    )),
    ("3. Store Returns &amp; Putaway Data", (
        ("3.1 Return Receive Efficiency", "return_receive_efficiency"),
        ("3.2 Return Putaway Efficiency", "return_putaway_efficiency"),
    )),
)

#: 键 → 附件里的 Sheet 名（脚注「Source: sheet ...」用）
_SHEET_OF = {
    "receive_efficiency": "Receive Efficiency",
    "putaway_efficiency": "Putaway Efficiency",
    "pick_efficiency": "Pick Efficiency",
    "replenishment_efficiency": "Replenishment Efficiency",
    "scan_efficiency": "Scan Efficiency",
    "return_receive_efficiency": "Return Receive Efficiency",
    "return_putaway_efficiency": "Return Putaway Efficiency",
    "delivery_data": "Delivery Data",
}

NO_DATA = "No data recorded today"


# ---------------------------------------------------------------------------
# 取值 / 格式化工具
# ---------------------------------------------------------------------------
def _rows(data_map: Optional[Dict], key: str) -> List[Dict[str, Any]]:
    """从 data_map 取某页的行；缺任何一层都返回空列表（不抛异常）。"""
    if not isinstance(data_map, dict):
        return []
    return [r for r in (data_map.get(key) or []) if isinstance(r, dict)]


def _num(v: Any) -> float:
    if v is None or v == "":
        return 0.0
    if isinstance(v, (int, float)):
        return float(v)
    try:
        return float(str(v).replace(",", "").strip())
    except (TypeError, ValueError):
        return 0.0


def _fmt_int(v: Any) -> str:
    return f"{int(round(_num(v))):,}"


def _fmt_hours(v: Any) -> str:
    return f"{_num(v):,.2f}"


def _fmt_rate(v: Any) -> str:
    """速率为空（工时为 0）时显示 '-'，不显示 0.00 以免误读为「效率为零」。"""
    return "-" if v is None or v == "" else f"{_num(v):,.2f}"


def _as_date(v: Any) -> Optional[date]:
    """把 date / datetime / 'YYYY-MM-DD ...' 统一成 date；解析不了返回 None。"""
    if v is None:
        return None
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    s = str(v).strip()
    if not s:
        return None
    try:
        return date.fromisoformat(s[:10])
    except ValueError:
        return None


def _brand_key(v: Any) -> str:
    s = "" if v is None else str(v).strip()
    return s or "Unclassified"


def _brand_sort_key(v: Any) -> Tuple[int, Any]:
    s = _brand_key(v)
    return (0, int(s)) if s.isdigit() else (1, s)


def _esc(v: Any) -> str:
    return html.escape("" if v is None else str(v))


def _today_rows(rows: Sequence[Dict[str, Any]], biz: date) -> List[Dict[str, Any]]:
    """只保留业务日当天的行，并按品牌排序。"""
    out = [r for r in rows if _as_date(r.get("date")) == biz]
    out.sort(key=lambda r: _brand_sort_key(r.get("brand")))
    return out


# ---------------------------------------------------------------------------
# 表格渲染
# ---------------------------------------------------------------------------
def _table(headers: Sequence[str], body_rows: Sequence[str], total_row: str = "") -> str:
    head = "".join(f'<th style="{_TH}">{h}</th>' for h in headers)
    body = "".join(body_rows) + total_row
    return (f'<table style="{_TABLE}" cellspacing="0" cellpadding="0">'
            f"<thead><tr>{head}</tr></thead><tbody>{body}</tbody></table>")


def _empty_table(n_cols: int) -> str:
    """当天无数据时的单行占位表（保持版面稳定，不出现空表头）。"""
    return (f'<table style="{_TABLE}" cellspacing="0" cellpadding="0"><tbody>'
            f'<tr><td style="{_TD_L}color:#8C96A3;font-style:italic;" '
            f'colspan="{n_cols}">{NO_DATA}</td></tr></tbody></table>')


def _efficiency_block(rows: Sequence[Dict[str, Any]], biz: date) -> str:
    """一节效率小表：品牌为行 + Total 行（速率按总量 ÷ 总工时重算，不相加）。"""
    data = _today_rows(rows, biz)
    if not data:
        return _empty_table(len(_HEADERS))

    body: List[str] = []
    line = qty = minutes = hours = 0.0
    for r in data:
        line += _num(r.get("line"))
        qty += _num(r.get("qty"))
        minutes += _num(r.get("minutes"))
        hours += _num(r.get("hours"))
        body.append(
            "<tr>"
            f'<td style="{_TD_L}">{_esc(_brand_key(r.get("brand")))}</td>'
            f'<td style="{_TD_R}">{_fmt_int(r.get("operator_count"))}</td>'
            f'<td style="{_TD_R}">{_fmt_int(r.get("line"))}</td>'
            f'<td style="{_TD_R}">{_fmt_int(r.get("qty"))}</td>'
            f'<td style="{_TD_R}">{_fmt_int(r.get("minutes"))}</td>'
            f'<td style="{_TD_R}">{_fmt_hours(r.get("hours"))}</td>'
            f'<td style="{_TD_R}">{_fmt_rate(r.get("avg_rows_per_hour"))}</td>'
            f'<td style="{_TD_R}">{_fmt_rate(r.get("avg_pcs_per_hour"))}</td>'
            "</tr>"
        )

    total = (
        f'<tr style="{_TOTAL_ROW}">'
        f'<td style="{_TD_L}">Total</td>'
        f'<td style="{_TD_R}"></td>'
        f'<td style="{_TD_R}">{_fmt_int(line)}</td>'
        f'<td style="{_TD_R}">{_fmt_int(qty)}</td>'
        f'<td style="{_TD_R}">{_fmt_int(minutes)}</td>'
        f'<td style="{_TD_R}">{_fmt_hours(hours)}</td>'
        f'<td style="{_TD_R}">{(line / hours if hours else 0):,.2f}</td>'
        f'<td style="{_TD_R}">{(qty / hours if hours else 0):,.2f}</td>'
        "</tr>"
    )
    return _table(_HEADERS, body, total)


def _delivery_block(rows: Sequence[Dict[str, Any]], biz: date) -> str:
    """配送页：只列当天的派车单（页面本身是最近 N 天窗口）。"""
    data = [r for r in rows if _as_date(r.get("Plan_Date")) == biz]
    data.sort(key=lambda r: (str(r.get("Car_No") or ""), str(r.get("Dispatch_No") or "")))
    if not data:
        return _empty_table(len(_DELIVERY_HEADERS))

    body: List[str] = []
    boxes = 0
    for r in data:
        boxes += int(round(_num(r.get("Box_Count"))))
        body.append(
            "<tr>"
            f'<td style="{_TD_L}">{_esc(r.get("Dispatch_No"))}</td>'
            f'<td style="{_TD_L}">{_esc(r.get("Car_No"))}</td>'
            f'<td style="{_TD_L}">{_esc(r.get("Store_Name"))}</td>'
            f'<td style="{_TD_C}">{_as_date(r.get("Plan_Date")) or ""}</td>'
            f'<td style="{_TD_C}">{_esc(r.get("Dispatch_Status"))}</td>'
            f'<td style="{_TD_R}">{_fmt_int(r.get("Box_Count"))}</td>'
            "</tr>"
        )
    total = (
        f'<tr style="{_TOTAL_ROW}">'
        f'<td style="{_TD_L}">Total</td>'
        f'<td style="{_TD_L}"></td><td style="{_TD_L}"></td>'
        f'<td style="{_TD_C}"></td><td style="{_TD_C}"></td>'
        f'<td style="{_TD_R}">{boxes:,}</td>'
        "</tr>"
    )
    return _table(_DELIVERY_HEADERS, body, total)


# ---------------------------------------------------------------------------
# 主入口
# ---------------------------------------------------------------------------
def build_efficiency_mail_body(data_map: Optional[Dict[str, Any]],
                               biz_date: date,
                               period: str = "",
                               delivery_period: str = "") -> str:
    """生成效率报表邮件 HTML 正文。

    Args:
        data_map: {页 key: 行列表}；效率页需是 EfficiencyHandler.normalize()
                  的输出（统一键名），配送页为 DeliveryDataHandler.fetch() 的原始行。
        biz_date: 业务日；只有落在该日的行会进正文（=「今日」）。
        period: 效率页统计区间文案（如 "2026-10-13 ~ 2026-11-11"）。
        delivery_period: 配送页统计区间文案（固定最近 N 天）。
    """
    today = biz_date.strftime("%Y-%m-%d")

    parts: List[str] = [
        f'<h2 style="{_H2}">WH Efficiency Report &nbsp;&mdash;&nbsp; {today}</h2>',
        f'<p style="{_P}">Dear Logistics Operations Team,</p>',
        f'<p style="{_P}">To improve daily warehouse operational monitoring and '
        f"evaluate operational efficiency, please extract the following daily "
        f"operational data from the system and share the report with the "
        f"Logistics Operations Team on a daily basis.</p>",
    ]

    for sec_title, items in _SECTIONS:
        parts.append(f'<h3 style="{_H2}">{sec_title}</h3>')
        for sub_title, key in items:
            parts.append(f'<div style="{_H3}">{sub_title}</div>')
            parts.append(_efficiency_block(_rows(data_map, key), biz_date))
            parts.append(
                f'<div style="{_SRC}">Source: sheet &ldquo;'
                f'{_esc(_SHEET_OF.get(key, key))}&rdquo; &middot; '
                f"today only ({today})</div>"
            )

    parts.append(f'<h3 style="{_H2}">4. Daily Delivery Performance Data</h3>')
    parts.append(f'<div style="{_H3}">4.1 Delivery Data</div>')
    parts.append(_delivery_block(_rows(data_map, "delivery_data"), biz_date))
    dp = f" &middot; sheet window {delivery_period}" if delivery_period else ""
    parts.append(
        f'<div style="{_SRC}">Source: sheet &ldquo;Delivery Data&rdquo; &middot; '
        f"today only ({today}){dp}</div>"
    )

    parts.append(f'<h3 style="{_H2}">Reporting Requirements:</h3>')
    parts.append(
        f'<p style="{_P}">Please ensure that the report focuses on operational '
        f"efficiency KPIs, including processing volume, completion rate, "
        f"productivity, processing time, and pending workload.</p>"
    )
    parts.append(
        f'<p style="{_P}">The purpose is to monitor daily logistics performance, '
        f"identify operational bottlenecks, and improve warehouse and delivery "
        f"efficiency.</p>"
    )
    parts.append(f'<p style="{_P}">Thank you for your cooperation.</p>')

    footnote = f"Efficiency period: {period} &middot; " if period else ""
    parts.append(
        f'<p style="color:#8C96A3;font-size:11px;margin-top:18px;">'
        f"{footnote}Figures above are the {today} slice of the attached workbook; "
        f"full detail is in the attachment.</p>"
    )

    return ('<html><body style="font-family:\'Segoe UI\',Arial,sans-serif;'
            'color:#1a1a1a;font-size:13px;">' + "".join(parts) + "</body></html>")
