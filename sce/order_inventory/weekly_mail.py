"""
周报邮件正文构建（HTML）—— Weekly_WH_Ops_Report 专用

2026-11-12 改版：按业务方给定的英文模板，正文分 3 节，**每节内嵌一张按仓库
（Owner_ID）汇总的小表**，收件人不打开附件也能横向比较各仓一周表现：

    1. Inbound Operations  —— 收货单数 / 订单件数 / 实收件数 / 收货率 / 上架件数 / 上架率
    2. Outbound Operations —— 出库单数 / 拣货行数 / 拣货件数 / 出库箱数 / 服务门店数 /
                              订单满足率（行口径 + 件数口径）
    3. Delivery Operations —— 配送单数 / 门店数 / 配送件数 / 配送满足率 / 行满足率 / 短发件数

数据来源（同一个 weekly_ops 页的查询结果）:
    inbound_weekly  / putaway_weekly / outbound_weekly / delivery_weekly
        —— 2026-11-12 新增，按仓库「一周」去重汇总，专供本正文
    receiving_daily / putaway_daily / picking_daily / outbound_daily
        —— 原有 4 个按日查询，Excel 页仍在用；此处作为兜底与拣货量来源

设计约束:
    - 只读 data_map（各查询原始行），不重新查库、不解析 Excel 公式，
      因此邮件数字与 Excel 同源同口径。
    - 纯 HTML + 内联样式，兼容 Outlook / Gmail；不引用外部 CSS、不用 flex/grid。
    - 新查询缺失（旧版 SQL / 取数失败）时自动回退到按日查询汇总，不抛异常。
"""
from __future__ import annotations

import html
from datetime import date, datetime
from typing import Any, Dict, Iterable, List, Optional, Sequence, Tuple

# 复用日报正文的样式常量，保证两封邮件视觉一致
from sce.order_inventory.mail_body import (  # noqa: E402
    _H2, _P, _SRC, _TABLE, _TD, _TD_C, _TD_L, _TD_R, _TH, _TOTAL_ROW,
)

NO_DATA = "-"


# ---------------------------------------------------------------------------
# 取值工具
# ---------------------------------------------------------------------------
def _rows(data: Optional[Dict[str, Any]], key: str) -> List[Dict[str, Any]]:
    """取某个查询的结果行；缺失返回空列表（不抛异常）。"""
    if not isinstance(data, dict):
        return []
    got = data.get(key)
    if isinstance(got, (list, tuple)):
        return [r for r in got if isinstance(r, dict)]
    return []


def _num(v) -> float:
    try:
        return float(v or 0)
    except (TypeError, ValueError):
        return 0.0


def _int(v) -> int:
    return int(round(_num(v)))


def _fmt_int(v) -> str:
    return f"{_int(v):,}"


def _fmt_pct(a: float, b: float) -> str:
    """a ÷ b 的百分比；分母为 0 显示 '-'（而不是 0.00%，避免被读成零表现）。"""
    if not b:
        return NO_DATA
    return f"{a / b * 100:.2f}%"


def _esc(s) -> str:
    return html.escape("" if s is None else str(s))


# ---------------------------------------------------------------------------
# 表格渲染
# ---------------------------------------------------------------------------
def _table(headers: Sequence[str],
           rows: Iterable[Sequence[Tuple[str, str]]],
           total_row: Optional[Sequence[Tuple[str, str]]] = None) -> str:
    parts = [f'<table style="{_TABLE}">', "<thead><tr>"]
    for h in headers:
        parts.append(f'<th style="{_TH}">{h}</th>')
    parts.append("</tr></thead><tbody>")
    for r in rows:
        parts.append("<tr>")
        for text, style in r:
            parts.append(f'<td style="{style}">{text}</td>')
        parts.append("</tr>")
    if total_row:
        parts.append(f'<tr style="{_TOTAL_ROW}">')
        for text, style in total_row:
            parts.append(f'<td style="{style}">{text}</td>')
        parts.append("</tr>")
    parts.append("</tbody></table>")
    return "".join(parts)


# ---------------------------------------------------------------------------
# 按仓库汇总
# ---------------------------------------------------------------------------
_EMPTY = {
    "name": "",
    # 1. Inbound
    "recv_doc": 0, "po": 0.0, "recv": 0.0, "putaway_doc": 0, "putaway": 0.0,
    # 2. Outbound
    "out_doc": 0, "store_out": 0, "boxes": 0,
    "pick_l_ord": 0.0, "pick_l_act": 0.0, "pick_p_ord": 0.0, "pick_p_act": 0.0,
    # 3. Delivery
    "del_doc": 0, "store_del": 0, "ordered": 0.0, "delivered": 0.0,
    "line_cnt": 0.0, "ok_lines": 0.0,
}


def _agg_by_owner(data: Optional[Dict[str, Any]]) -> Dict[str, Dict[str, Any]]:
    """
    按 Owner_ID 汇总一周数据。

    优先吃 *_weekly 四个查询（单据级去重、口径正确）；某查询缺失时回退到
    对应的 *_daily 查询逐行相加（单据数无法去重，记为 0 并在正文显示 '-'）。
    """
    bucket: Dict[str, Dict[str, Any]] = {}

    def item(oid: str, name: str = "") -> Dict[str, Any]:
        it = bucket.get(oid)
        if it is None:
            it = bucket[oid] = dict(_EMPTY)
        if name and not it["name"]:
            it["name"] = name
        return it

    # ---- 1. 入库收货 ----
    weekly = _rows(data, "inbound_weekly")
    if weekly:
        for r in weekly:
            oid = str(r.get("Owner_ID") or "").strip()
            if not oid:
                continue
            it = item(oid, str(r.get("Owner_Name") or "").strip())
            it["recv_doc"] += _int(r.get("receive_doc_cnt"))
            it["po"] += _num(r.get("po_qty"))
            it["recv"] += _num(r.get("receive_qty"))
    else:
        for r in _rows(data, "receiving_daily"):
            oid = str(r.get("Owner_ID") or "").strip()
            if not oid:
                continue
            it = item(oid, str(r.get("Owner_Name") or "").strip())
            it["po"] += _num(r.get("po_qty"))
            it["recv"] += _num(r.get("receive_qty"))

    # ---- 1. 入库上架 ----
    weekly = _rows(data, "putaway_weekly")
    if weekly:
        for r in weekly:
            oid = str(r.get("Owner_ID") or "").strip()
            if not oid:
                continue
            it = item(oid, str(r.get("Owner_Name") or "").strip())
            it["putaway_doc"] += _int(r.get("putaway_doc_cnt"))
            it["putaway"] += _num(r.get("putaway_qty"))
    else:
        for r in _rows(data, "putaway_daily"):
            oid = str(r.get("Owner_ID") or "").strip()
            if not oid:
                continue
            it = item(oid, str(r.get("Owner_Name") or "").strip())
            it["putaway"] += _num(r.get("putaway_qty"))

    # ---- 2. 出库单数 / 门店 / 箱数 ----
    weekly = _rows(data, "outbound_weekly")
    if weekly:
        for r in weekly:
            oid = str(r.get("Owner_ID") or "").strip()
            if not oid:
                continue
            it = item(oid, str(r.get("Owner_Name") or "").strip())
            it["out_doc"] += _int(r.get("outbound_doc_cnt"))
            it["store_out"] += _int(r.get("store_count"))
            it["boxes"] += _int(r.get("box_count"))
    else:
        for r in _rows(data, "outbound_daily"):
            oid = str(r.get("Owner_ID") or "").strip()
            if not oid:
                continue
            it = item(oid, str(r.get("Owner_Name") or "").strip())
            it["store_out"] += _int(r.get("store_count"))
            it["boxes"] += _int(r.get("box_count"))

    # ---- 2. 拣货（按日查询，逐日相加即周合计；无单据级去重需求）----
    for r in _rows(data, "picking_daily"):
        oid = str(r.get("Owner_ID") or "").strip()
        if not oid:
            continue
        it = item(oid, str(r.get("Owner_Name") or "").strip())
        it["pick_l_ord"] += _num(r.get("order_pick_line"))
        it["pick_l_act"] += _num(r.get("actual_pick_line"))
        it["pick_p_ord"] += _num(r.get("order_pick_qty"))
        it["pick_p_act"] += _num(r.get("actual_pick_qty"))

    # ---- 3. 配送满足率 ----
    for r in _rows(data, "delivery_weekly"):
        oid = str(r.get("Owner_ID") or "").strip()
        if not oid:
            continue
        it = item(oid)
        it["del_doc"] += _int(r.get("delivery_doc_cnt"))
        it["store_del"] += _int(r.get("store_count"))
        it["ordered"] += _num(r.get("ordered_qty"))
        it["delivered"] += _num(r.get("delivered_qty"))
        it["line_cnt"] += _num(r.get("line_cnt"))
        it["ok_lines"] += _num(r.get("fulfilled_line_cnt"))

    return bucket


def _label(oid: str, name: str) -> str:
    name = (name or "").strip()
    return f"{oid} {name}".strip() if oid else (name or NO_DATA)


# ---------------------------------------------------------------------------
# 三节表格
# ---------------------------------------------------------------------------
def _table_inbound(bucket: Dict[str, Dict[str, Any]]) -> str:
    headers = ["Warehouse", "Inbound<br>Orders", "PO Qty<br>(Pcs)",
               "Received Qty<br>(Pcs)", "Receiving<br>Rate",
               "Putaway Qty<br>(Pcs)", "Putaway<br>Rate"]
    body, tot = [], {"doc": 0, "po": 0.0, "recv": 0.0, "put": 0.0}
    for oid in sorted(bucket):
        i = bucket[oid]
        tot["doc"] += i["recv_doc"]
        tot["po"] += i["po"]
        tot["recv"] += i["recv"]
        tot["put"] += i["putaway"]
        has_in = bool(i["recv_doc"] or i["po"] or i["recv"] or i["putaway"])
        if has_in:
            body.append([
                (_esc(_label(oid, i["name"])), _TD_L),
                (_fmt_int(i["recv_doc"]) if i["recv_doc"] else NO_DATA, _TD_C),
                (_fmt_int(i["po"]), _TD_R),
                (_fmt_int(i["recv"]), _TD_R),
                (_fmt_pct(i["recv"], i["po"]), _TD_C),
                (_fmt_int(i["putaway"]), _TD_R),
                (_fmt_pct(i["putaway"], i["recv"]), _TD_C),
            ])
        else:
            # 本周该仓无任何入库作业：整行 '-'，避免一排 0 被误读成「入库为零」
            body.append([(_esc(_label(oid, i["name"])), _TD_L)]
                        + [(NO_DATA, _TD_C)] * 6)
    total = [
        ("Total", _TD_L),
        (_fmt_int(tot["doc"]) if tot["doc"] else NO_DATA, _TD_C),
        (_fmt_int(tot["po"]), _TD_R),
        (_fmt_int(tot["recv"]), _TD_R),
        (_fmt_pct(tot["recv"], tot["po"]), _TD_C),
        (_fmt_int(tot["put"]), _TD_R),
        (_fmt_pct(tot["put"], tot["recv"]), _TD_C),
    ]
    return _table(headers, body, total if body else None)


def _table_outbound(bucket: Dict[str, Dict[str, Any]]) -> str:
    headers = ["Warehouse", "Outbound<br>Orders", "Picking<br>Lines",
               "Picking Qty<br>(Pcs)", "Shipped<br>Cartons", "Stores<br>Served",
               "Fulfillment Rate<br>(Lines)", "Fulfillment Rate<br>(Pcs)"]
    body = []
    tot = {"doc": 0, "plo": 0.0, "pla": 0.0, "ppo": 0.0, "ppa": 0.0,
           "box": 0, "store": 0}
    for oid in sorted(bucket):
        i = bucket[oid]
        tot["doc"] += i["out_doc"]
        tot["plo"] += i["pick_l_ord"]
        tot["pla"] += i["pick_l_act"]
        tot["ppo"] += i["pick_p_ord"]
        tot["ppa"] += i["pick_p_act"]
        tot["box"] += i["boxes"]
        tot["store"] += i["store_out"]
        if not (i["out_doc"] or i["pick_p_act"] or i["boxes"] or i["store_out"]):
            # 本周该仓无任何出库/拣货作业：整行 '-'
            body.append([(_esc(_label(oid, i["name"])), _TD_L)]
                        + [(NO_DATA, _TD_C)] * 7)
            continue
        body.append([
            (_esc(_label(oid, i["name"])), _TD_L),
            (_fmt_int(i["out_doc"]) if i["out_doc"] else NO_DATA, _TD_C),
            (_fmt_int(i["pick_l_act"]), _TD_R),
            (_fmt_int(i["pick_p_act"]), _TD_R),
            (_fmt_int(i["boxes"]), _TD_R),
            (_fmt_int(i["store_out"]) if i["store_out"] else NO_DATA, _TD_C),
            (_fmt_pct(i["pick_l_act"], i["pick_l_ord"]), _TD_C),
            (_fmt_pct(i["pick_p_act"], i["pick_p_ord"]), _TD_C),
        ])
    total = [
        ("Total", _TD_L),
        (_fmt_int(tot["doc"]) if tot["doc"] else NO_DATA, _TD_C),
        (_fmt_int(tot["pla"]), _TD_R),
        (_fmt_int(tot["ppa"]), _TD_R),
        (_fmt_int(tot["box"]), _TD_R),
        (_fmt_int(tot["store"]) if tot["store"] else NO_DATA, _TD_C),
        (_fmt_pct(tot["pla"], tot["plo"]), _TD_C),
        (_fmt_pct(tot["ppa"], tot["ppo"]), _TD_C),
    ]
    return _table(headers, body, total if body else None)


def _table_delivery(bucket: Dict[str, Dict[str, Any]]) -> str:
    headers = ["Warehouse", "Delivery<br>Orders", "Stores<br>Delivered",
               "Delivered Qty<br>(Pcs)", "Delivery<br>Fulfillment Rate",
               "Line Fulfillment<br>Rate", "Short Qty<br>(Pcs)"]
    body = []
    tot = {"doc": 0, "store": 0, "ord": 0.0, "del": 0.0, "line": 0.0, "ok": 0.0}
    for oid in sorted(bucket):
        i = bucket[oid]
        if not (i["del_doc"] or i["ordered"] or i["line_cnt"]):
            # 该仓本周无配送数据时不占位，避免整行 '-'
            continue
        tot["doc"] += i["del_doc"]
        tot["store"] += i["store_del"]
        tot["ord"] += i["ordered"]
        tot["del"] += i["delivered"]
        tot["line"] += i["line_cnt"]
        tot["ok"] += i["ok_lines"]
        short = i["ordered"] - i["delivered"]
        body.append([
            (_esc(_label(oid, i["name"])), _TD_L),
            (_fmt_int(i["del_doc"]) if i["del_doc"] else NO_DATA, _TD_C),
            (_fmt_int(i["store_del"]) if i["store_del"] else NO_DATA, _TD_C),
            (_fmt_int(i["delivered"]), _TD_R),
            (_fmt_pct(i["delivered"], i["ordered"]), _TD_C),
            (_fmt_pct(i["ok_lines"], i["line_cnt"]), _TD_C),
            (_fmt_int(short), _TD_R),
        ])
    total = [
        ("Total", _TD_L),
        (_fmt_int(tot["doc"]) if tot["doc"] else NO_DATA, _TD_C),
        (_fmt_int(tot["store"]) if tot["store"] else NO_DATA, _TD_C),
        (_fmt_int(tot["del"]), _TD_R),
        (_fmt_pct(tot["del"], tot["ord"]), _TD_C),
        (_fmt_pct(tot["ok"], tot["line"]), _TD_C),
        (_fmt_int(tot["ord"] - tot["del"]), _TD_R),
    ]
    return _table(headers, body, total if body else None)


# ---------------------------------------------------------------------------
# 正文入口
# ---------------------------------------------------------------------------
def build_weekly_mail_body(data: Optional[Dict[str, Any]], week_start, week_end) -> str:
    """
    生成周报 HTML 正文（英文 3 节，按仓库汇总）。

    Args:
        data: weekly_ops 页的查询结果字典
              {"receiving_daily": [...], ..., "inbound_weekly": [...], ...}
        week_start / week_end: 周区间（date）
    Returns:
        HTML 字符串
    """
    bucket = _agg_by_owner(data)
    n_owner = len(bucket)
    period = f"{week_start:%Y-%m-%d} ~ {week_end:%Y-%m-%d}"

    if bucket:
        period_line = (
            f'<div style="{_SRC}">Reporting period: <b>{_esc(period)}</b> (Monday – Sunday) · '
            f'{n_owner} warehouse(s) · all figures are weekly totals per warehouse.</div>'
        )
        t1 = _table_inbound(bucket)
        t2 = _table_outbound(bucket)
        t3 = _table_delivery(bucket)
    else:
        period_line = (
            f'<div style="{_SRC}">Reporting period: <b>{_esc(period)}</b> (Monday – Sunday) · '
            f'no operational data was recorded for this period.</div>'
        )
        empty = (f'<div style="{_SRC}">No data recorded for this period.</div>')
        t1 = t2 = t3 = empty

    parts = [
        f'<div style="{_P}">Dear Team,</div>',
        f'<div style="{_P}">Please prepare the weekly warehouse operations report based on the '
        f'Warehouse dimension, covering the following three key operational areas:</div>',
        f'<div style="{_P}">1. <b>Inbound Operations</b> – Weekly inbound orders, received '
        f'quantities, putaway quantities, and inbound processing efficiency.</div>',
        f'<div style="{_P}">2. <b>Outbound Operations</b> – Weekly outbound orders, picking '
        f'quantities, shipped quantities, and order fulfillment efficiency.</div>',
        f'<div style="{_P}">3. <b>Delivery Operations</b> – Weekly delivery stores, delivered '
        f'cartons, delivery fulfillment rate, and delivery performance.</div>',
        f'<div style="{_P}">Please ensure that all data is summarized by individual warehouse to '
        f'provide a clear overview of each warehouse\'s weekly operational performance.</div>',
        f'<div style="{_P}">The objective is to monitor operational volumes, evaluate warehouse '
        f'efficiency, and compare performance across different warehouses.</div>',
        period_line,

        f'<div style="{_H2}">1. Inbound Operations</div>',
        f'<div style="{_SRC}">Weekly inbound orders, received quantities, putaway quantities, and '
        f'inbound processing efficiency. Source: WMS receiving (<i>imchecksum</i>, by receiving '
        f'date) and putaway (<i>iminstock</i>, by putaway operation date). Receiving Rate = '
        f'Received ÷ PO Qty; Putaway Rate = Putaway ÷ Received. Putaway may exceed 100% because '
        f'goods received in earlier weeks are put away this week.</div>',
        t1,

        f'<div style="{_H2}">2. Outbound Operations</div>',
        f'<div style="{_SRC}">Weekly outbound orders, picking quantities, shipped quantities, and '
        f'order fulfillment efficiency. Source: WMS picking (<i>omexpsum</i>, by document date) '
        f'and shipping (<i>omdeliver</i>, by document date, delivery notes 9123008 excluded to '
        f'avoid double counting cartons). Fulfillment Rate = Actual ÷ Ordered; may exceed 100% '
        f'when more pieces are picked than ordered.</div>',
        t2,

        f'<div style="{_H2}">3. Delivery Operations</div>',
        f'<div style="{_SRC}">Weekly delivery stores, delivered cartons, delivery fulfillment rate, '
        f'and delivery performance. Source: <i>dwd_outbound</i> (document types 9123000 / 9123008, '
        f'flag = 100, non-selling categories excluded). Delivery Fulfillment Rate = Delivered Qty ÷ '
        f'Order Qty; Line Fulfillment Rate = order lines fully delivered ÷ total order lines; '
        f'Short Qty = Order Qty − Delivered Qty.</div>',
        t3,

        f'<div style="{_P}">Thank you for your support.</div>',
        f'<div style="{_P}">Best regards</div>',
        f'<div style="{_SRC}">Generated by the reporting service on '
        f'{datetime.now().strftime("%Y-%m-%d %H:%M")} · data source: WMS · '
        f'full detail is available in the attached workbook '
        f'(one sheet per warehouse).</div>',
    ]
    return (
        '<div style="font-family:\'Segoe UI\',Arial,sans-serif;font-size:13px;color:#262626;">'
        + "".join(parts)
        + "</div>"
    )
