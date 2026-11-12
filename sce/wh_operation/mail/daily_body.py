"""
仓库运营日报（Daily_WH_Ops_Report）邮件正文生成模块

2026-11-12 改版：正文从「各 Sheet 行数概览」改为「按仓库汇总的数据型正文」，
按业务方给定的英文模板分 3 节，每节一张按仓库（Owner_ID）汇总表 + 一张明细表：

    1. Daily Picking Data                       -> 「Daily Picking」
       按仓库汇总门店数 / SKU 数 / 订单件数；明细到门店（当日拣货量）
    2. Containers Pending Receiving Inspection  -> 「Container Receiving」
       按仓库汇总待验收单据 / 集装箱数 / PO 与实收件数 / 未上架量；明细到单据
    3. Store Returns Pending Receiving Inspection -> 「Store Return」
       按仓库汇总待验收退货单 / 退货与验收件数；明细到单据

设计约束:
    - 只吃已取好的行（data_map: handler.key -> 行列表），不重新查库、不解析 Excel，
      因此邮件数字与附件同源同口径。
    - 纯 HTML + 内联样式，兼容 Outlook / Gmail；不引用外部 CSS、不用 flex/grid。
    - 「待验收」口径直接沿用两个 SQL 的既有筛选（收货单 flag=0、退货单 flag=1），
      邮件不再二次过滤，保证与附件页行数一致。
    - 滞留天数 = 业务日 − 单据日期；超过 5 天的单元格标红，与附件页浅红行同口径。
"""
from __future__ import annotations

import html
from datetime import date, datetime
from typing import Any, Dict, List, Optional, Sequence, Tuple

# 与附件页同一个排除口径（DZL AMC 的 Material 505 与 D36 重复，两处都不统计）
# 以及同一个显示名（DB 里 owner_name 是 "TS Warehouse"，附件块标题印 "DZL"）
from sce.wh_operation.excel.picking_data_handler import (
    W02_DISPLAY_NAME, W02_EXCLUDED_STORES,
)

# ---------------------------------------------------------------------------
# 样式常量（内联，邮件客户端兼容性最好；与效率报表正文同款）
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
#: 滞留预警单元格（对应附件页浅红行）：单据日期距业务日超过 5 天
_TD_WARN = _TD + "text-align:center;color:#9C0006;background:#FFC7CE;font-weight:600;"

NO_DATA = "-"


# ---------------------------------------------------------------------------
# 取值 / 格式化工具
# ---------------------------------------------------------------------------
def _rows(data_map: Optional[Dict[str, Any]], key: str) -> List[Dict[str, Any]]:
    """取某个 handler 的原始行；缺失返回空列表（不抛异常）。"""
    if not isinstance(data_map, dict):
        return []
    got = data_map.get(key)
    if isinstance(got, (list, tuple)):
        return [r for r in got if isinstance(r, dict)]
    return []


def _num(v: Any) -> float:
    if v is None or v == "":
        return 0.0
    if isinstance(v, (int, float)):
        return float(v)
    try:
        return float(str(v).replace(",", "").strip())
    except (TypeError, ValueError):
        return 0.0


def _int(v: Any) -> int:
    return int(round(_num(v)))


def _fmt_int(v: Any) -> str:
    return f"{_int(v):,}"


def _fmt_diff(v: Any) -> str:
    """差异数量带符号：+6 / -6 / 0，避免正负差异看混。"""
    n = _int(v)
    return f"{n:+,}" if n else "0"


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


def _days_since(d: Optional[date], biz: date) -> Optional[int]:
    return (biz - d).days if d else None


def _esc(v: Any) -> str:
    return html.escape("" if v is None else str(v))


def _clip(v: Any, n: int = 30) -> str:
    """长文本（供应商名等）截断，避免把表格撑得过宽。"""
    s = "" if v is None else str(v).strip()
    return s if len(s) <= n else s[: n - 1] + "…"


def _owner_id(r: Dict[str, Any]) -> str:
    return str(r.get("Owner_ID") or "").strip() or "Unknown"


def _owner_label(owner_id: str, name: Any) -> str:
    n = str(name or "").strip()
    return f"{owner_id} {n}" if n and n != owner_id else owner_id


def _owner_sort_key(owner_id: str) -> Tuple[int, str]:
    """W01/W02/W03 按编号排前面，异常值（Unknown 等）排最后。"""
    return (0, owner_id) if owner_id[:1].upper() == "W" else (1, owner_id)


def _store_label(r: Dict[str, Any]) -> str:
    sid = str(r.get("Store_ID") or "").strip()
    name = str(r.get("Store_Name") or "").strip()
    if sid and name:
        return f"{sid} {name}"
    return sid or name or NO_DATA


def _container_key(v: Any) -> str:
    """标准箱号；'0' / 空表示该仓库未录箱号，不计入集装箱数。"""
    s = "" if v is None else str(v).strip().upper()
    return "" if s in ("", "0", "NULL") else s


# ---------------------------------------------------------------------------
# 表格渲染
# ---------------------------------------------------------------------------
def _tr(cells: Sequence[Tuple[str, str]], row_style: str = "") -> str:
    tds = "".join(f'<td style="{style}">{text}</td>' for text, style in cells)
    return f'<tr style="{row_style}">{tds}</tr>' if row_style else f"<tr>{tds}</tr>"


def _table(headers: Sequence[str], body_rows: Sequence[str], total_row: str = "") -> str:
    head = "".join(f'<th style="{_TH}">{h}</th>' for h in headers)
    return (f'<table style="{_TABLE}" cellspacing="0" cellpadding="0">'
            f"<thead><tr>{head}</tr></thead><tbody>"
            f"{''.join(body_rows)}{total_row}</tbody></table>")


def _empty_table(n_cols: int, text: str) -> str:
    """无数据时的单行占位表（保持版面稳定，不出现空表头）。"""
    return (f'<table style="{_TABLE}" cellspacing="0" cellpadding="0"><tbody>'
            f'<tr><td style="{_TD_L}color:#8C96A3;font-style:italic;" '
            f'colspan="{n_cols}">{_esc(text)}</td></tr></tbody></table>')


def _days_cell(days: Optional[int]) -> Tuple[str, str]:
    if days is None:
        return (NO_DATA, _TD_C)
    return (str(days), _TD_WARN if days > 5 else _TD_C)


# ---------------------------------------------------------------------------
# 1. Daily Picking Data —— 按仓库汇总 + 门店明细
# ---------------------------------------------------------------------------
_PICK_SUMMARY_HEADERS = ("Warehouse", "Stores", "Total SKUs", "Order Qty",
                         "Order Qty w/ Shopping Bag")
_PICK_DETAIL_HEADERS = ("Warehouse", "Store Code", "Store Name", "Total SKUs",
                        "Order Qty", "Order Qty w/ Shopping Bag")


def _picking_groups(rows: Sequence[Dict[str, Any]]) -> Dict[str, Dict[str, Any]]:
    """按仓库 → 门店两级聚合。

    同一门店在 W02 会因「门店 × 品类」出现多行，这里按门店合并后
    再累加到仓库，口径与附件页 W02 透视块一致。
    """
    groups: Dict[str, Dict[str, Any]] = {}
    for r in rows:
        owner = _owner_id(r)
        sid = str(r.get("Store_ID") or "").strip()
        if owner == "W02" and sid.upper() in W02_EXCLUDED_STORES:
            continue
        # W02 与附件块标题统一显示 "DZL"（DB 的 owner_name 是 "TS Warehouse"）
        name = (W02_DISPLAY_NAME if owner == "W02"
                else str(r.get("Owner_Name") or "").strip())
        g = groups.setdefault(owner, {"name": name, "stores": {}})
        if not g["name"]:
            g["name"] = name
        st = g["stores"].setdefault(sid, {"name": str(r.get("Store_Name") or "").strip(),
                                          "sku": 0.0, "qty": 0.0, "bag": 0.0})
        if not st["name"]:
            st["name"] = str(r.get("Store_Name") or "").strip()
        st["sku"] += _num(r.get("Total_Skus"))
        st["qty"] += _num(r.get("Order_Qty"))
        st["bag"] += _num(r.get("Order_Qty_With_Shopping_Bag"))
    return groups


def _picking_tables(rows: Sequence[Dict[str, Any]]) -> Tuple[str, str, str]:
    groups = _picking_groups(rows)
    if not groups:
        empty = _empty_table(len(_PICK_SUMMARY_HEADERS), "No picking data recorded today")
        return empty, _empty_table(len(_PICK_DETAIL_HEADERS), "No picking data recorded today"), ""

    summary: List[str] = []
    detail: List[str] = []
    tot_stores = tot_sku = tot_qty = tot_bag = 0.0
    for owner in sorted(groups, key=_owner_sort_key):
        g = groups[owner]
        stores = g["stores"]
        w_sku = sum(s["sku"] for s in stores.values())
        w_qty = sum(s["qty"] for s in stores.values())
        w_bag = sum(s["bag"] for s in stores.values())
        tot_stores += len(stores)
        tot_sku += w_sku
        tot_qty += w_qty
        tot_bag += w_bag
        summary.append(_tr([
            (_esc(_owner_label(owner, g["name"])), _TD_L),
            (_fmt_int(len(stores)), _TD_C),
            (_fmt_int(w_sku), _TD_R),
            (_fmt_int(w_qty), _TD_R),
            (_fmt_int(w_bag), _TD_R),
        ]))
        for sid in sorted(stores):
            s = stores[sid]
            detail.append(_tr([
                (_esc(_owner_label(owner, g["name"])), _TD_L),
                (_esc(sid or NO_DATA), _TD_C),
                (_esc(s["name"] or NO_DATA), _TD_L),
                (_fmt_int(s["sku"]), _TD_R),
                (_fmt_int(s["qty"]), _TD_R),
                (_fmt_int(s["bag"]), _TD_R),
            ]))

    total = _tr([
        ("Total", _TD_L),
        (_fmt_int(tot_stores), _TD_C),
        (_fmt_int(tot_sku), _TD_R),
        (_fmt_int(tot_qty), _TD_R),
        (_fmt_int(tot_bag), _TD_R),
    ], _TOTAL_ROW)
    meta = f"{len(groups)} warehouses · {_int(tot_stores)} stores"
    return (_table(_PICK_SUMMARY_HEADERS, summary, total),
            _table(_PICK_DETAIL_HEADERS, detail),
            meta)


# ---------------------------------------------------------------------------
# 2. Containers Pending Receiving Inspection —— 按仓库汇总 + 单据明细
# ---------------------------------------------------------------------------
_CONT_SUMMARY_HEADERS = ("Warehouse", "Pending Docs", "Containers", "PO Qty",
                         "Received Qty", "Diff Qty", "Not Putaway Qty",
                         "Oldest Receiving", "Max Days")
_CONT_DETAIL_HEADERS = ("Warehouse", "Receiving Date", "Container No", "Receiving No",
                        "Vendor", "PO Qty", "Received Qty", "Diff Qty",
                        "Not Putaway Qty", "Not Putaway Box", "Days")


def _container_tables(rows: Sequence[Dict[str, Any]],
                      biz: date) -> Tuple[str, str, str]:
    if not rows:
        empty = _empty_table(len(_CONT_SUMMARY_HEADERS),
                             "No container pending receiving inspection")
        return empty, _empty_table(len(_CONT_DETAIL_HEADERS),
                                   "No container pending receiving inspection"), ""

    groups: Dict[str, Dict[str, Any]] = {}
    items: List[Tuple[str, Optional[date], Dict[str, Any]]] = []
    for r in rows:
        owner = _owner_id(r)
        g = groups.setdefault(owner, {"name": str(r.get("Owner_Name") or "").strip(),
                                      "docs": 0, "containers": set(), "po": 0.0,
                                      "recv": 0.0, "diff": 0.0, "not_put": 0.0,
                                      "oldest": None})
        d = _as_date(r.get("Receiving_Date"))
        g["docs"] += 1
        key = _container_key(r.get("Container_No"))
        if key:
            g["containers"].add(key)
        g["po"] += _num(r.get("PO_Qty"))
        g["recv"] += _num(r.get("Receive_Qty"))
        g["diff"] += _num(r.get("Diff_Qty"))
        g["not_put"] += _num(r.get("Not_Putaway_Qty"))
        if d and (g["oldest"] is None or d < g["oldest"]):
            g["oldest"] = d
        items.append((owner, d, r))

    summary: List[str] = []
    tot_docs = tot_cont = tot_po = tot_recv = tot_diff = tot_not_put = 0.0
    oldest_all: Optional[date] = None
    max_days_all: Optional[int] = None
    for owner in sorted(groups, key=_owner_sort_key):
        g = groups[owner]
        days = _days_since(g["oldest"], biz)
        tot_docs += g["docs"]
        tot_cont += len(g["containers"])
        tot_po += g["po"]
        tot_recv += g["recv"]
        tot_diff += g["diff"]
        tot_not_put += g["not_put"]
        if g["oldest"] and (oldest_all is None or g["oldest"] < oldest_all):
            oldest_all = g["oldest"]
        if days is not None and (max_days_all is None or days > max_days_all):
            max_days_all = days
        summary.append(_tr([
            (_esc(_owner_label(owner, g["name"])), _TD_L),
            (_fmt_int(g["docs"]), _TD_C),
            (_fmt_int(len(g["containers"])), _TD_C),
            (_fmt_int(g["po"]), _TD_R),
            (_fmt_int(g["recv"]), _TD_R),
            (_fmt_diff(g["diff"]), _TD_R),
            (_fmt_int(g["not_put"]), _TD_R),
            (f"{g['oldest']:%Y-%m-%d}" if g["oldest"] else NO_DATA, _TD_C),
            _days_cell(days),
        ]))

    total = _tr([
        ("Total", _TD_L),
        (_fmt_int(tot_docs), _TD_C),
        (_fmt_int(tot_cont), _TD_C),
        (_fmt_int(tot_po), _TD_R),
        (_fmt_int(tot_recv), _TD_R),
        (_fmt_diff(tot_diff), _TD_R),
        (_fmt_int(tot_not_put), _TD_R),
        (f"{oldest_all:%Y-%m-%d}" if oldest_all else NO_DATA, _TD_C),
        _days_cell(max_days_all),
    ], _TOTAL_ROW)

    items.sort(key=lambda x: (_owner_sort_key(x[0]), x[1] or date.max,
                              str(x[2].get("Container_No") or ""),
                              str(x[2].get("Receiving_No") or "")))
    detail: List[str] = []
    for owner, d, r in items:
        detail.append(_tr([
            (_esc(_owner_label(owner, r.get("Owner_Name"))), _TD_L),
            (f"{d:%Y-%m-%d}" if d else NO_DATA, _TD_C),
            (_esc(str(r.get("Container_No") or "").strip() or NO_DATA), _TD_C),
            (_esc(r.get("Receiving_No") or r.get("Receiving_SNo") or NO_DATA), _TD_C),
            (_esc(_clip(r.get("Vender_Name"), 28) or NO_DATA), _TD_L),
            (_fmt_int(r.get("PO_Qty")), _TD_R),
            (_fmt_int(r.get("Receive_Qty")), _TD_R),
            (_fmt_diff(r.get("Diff_Qty")), _TD_R),
            (_fmt_int(r.get("Not_Putaway_Qty")), _TD_R),
            (_fmt_int(r.get("Not_Putaway_Box")), _TD_R),
            _days_cell(_days_since(d, biz)),
        ]))

    meta = f"{len(groups)} warehouses · {_int(tot_docs)} pending documents"
    return (_table(_CONT_SUMMARY_HEADERS, summary, total),
            _table(_CONT_DETAIL_HEADERS, detail),
            meta)


# ---------------------------------------------------------------------------
# 3. Store Returns Pending Receiving Inspection —— 按仓库汇总 + 单据明细
# ---------------------------------------------------------------------------
_RET_SUMMARY_HEADERS = ("Warehouse", "Pending Docs", "Return Qty", "Received Qty",
                        "Not Received Qty", "Putaway Qty", "Not Putaway Qty",
                        "Oldest Receiving", "Max Days")
_RET_DETAIL_HEADERS = ("Warehouse", "Receive Date", "Store", "Department",
                       "Store Return No", "Return Type", "Return Qty", "Received Qty",
                       "Not Received Qty", "Not Putaway Qty", "Days")


def _store_return_tables(rows: Sequence[Dict[str, Any]],
                         biz: date) -> Tuple[str, str, str]:
    if not rows:
        empty = _empty_table(len(_RET_SUMMARY_HEADERS),
                             "No store return pending receiving inspection")
        return empty, _empty_table(len(_RET_DETAIL_HEADERS),
                                   "No store return pending receiving inspection"), ""

    groups: Dict[str, Dict[str, Any]] = {}
    items: List[Tuple[str, Optional[date], Dict[str, Any]]] = []
    for r in rows:
        owner = _owner_id(r)
        g = groups.setdefault(owner, {"name": str(r.get("Owner_Name") or "").strip(),
                                      "docs": 0, "back": 0.0, "recv": 0.0,
                                      "not_recv": 0.0, "put": 0.0, "not_put": 0.0,
                                      "oldest": None})
        d = _as_date(r.get("Receive_Date"))
        g["docs"] += 1
        g["back"] += _num(r.get("Back_Qty"))
        g["recv"] += _num(r.get("Receive_Qty"))
        g["not_recv"] += _num(r.get("Not_Receive_Qty"))
        g["put"] += _num(r.get("Putaway_Qty"))
        g["not_put"] += _num(r.get("Not_Putaway_Qty"))
        if d and (g["oldest"] is None or d < g["oldest"]):
            g["oldest"] = d
        items.append((owner, d, r))

    summary: List[str] = []
    tot = [0.0] * 6          # docs, back, recv, not_recv, put, not_put
    oldest_all: Optional[date] = None
    max_days_all: Optional[int] = None
    for owner in sorted(groups, key=_owner_sort_key):
        g = groups[owner]
        days = _days_since(g["oldest"], biz)
        for idx, v in enumerate((g["docs"], g["back"], g["recv"],
                                 g["not_recv"], g["put"], g["not_put"])):
            tot[idx] += v
        if g["oldest"] and (oldest_all is None or g["oldest"] < oldest_all):
            oldest_all = g["oldest"]
        if days is not None and (max_days_all is None or days > max_days_all):
            max_days_all = days
        summary.append(_tr([
            (_esc(_owner_label(owner, g["name"])), _TD_L),
            (_fmt_int(g["docs"]), _TD_C),
            (_fmt_int(g["back"]), _TD_R),
            (_fmt_int(g["recv"]), _TD_R),
            (_fmt_int(g["not_recv"]), _TD_R),
            (_fmt_int(g["put"]), _TD_R),
            (_fmt_int(g["not_put"]), _TD_R),
            (f"{g['oldest']:%Y-%m-%d}" if g["oldest"] else NO_DATA, _TD_C),
            _days_cell(days),
        ]))

    total = _tr([
        ("Total", _TD_L),
        (_fmt_int(tot[0]), _TD_C),
        (_fmt_int(tot[1]), _TD_R),
        (_fmt_int(tot[2]), _TD_R),
        (_fmt_int(tot[3]), _TD_R),
        (_fmt_int(tot[4]), _TD_R),
        (_fmt_int(tot[5]), _TD_R),
        (f"{oldest_all:%Y-%m-%d}" if oldest_all else NO_DATA, _TD_C),
        _days_cell(max_days_all),
    ], _TOTAL_ROW)

    items.sort(key=lambda x: (_owner_sort_key(x[0]), x[1] or date.max,
                              str(x[2].get("Store_Return_No") or "")))
    detail: List[str] = []
    for owner, d, r in items:
        detail.append(_tr([
            (_esc(_owner_label(owner, r.get("Owner_Name"))), _TD_L),
            (f"{d:%Y-%m-%d}" if d else NO_DATA, _TD_C),
            (_esc(_store_label(r)), _TD_L),
            (_esc(_clip(r.get("Department"), 18) or NO_DATA), _TD_L),
            (_esc(r.get("Store_Return_No") or NO_DATA), _TD_C),
            (_esc(_clip(r.get("Return_Type"), 22) or NO_DATA), _TD_L),
            (_fmt_int(r.get("Back_Qty")), _TD_R),
            (_fmt_int(r.get("Receive_Qty")), _TD_R),
            (_fmt_int(r.get("Not_Receive_Qty")), _TD_R),
            (_fmt_int(r.get("Not_Putaway_Qty")), _TD_R),
            _days_cell(_days_since(d, biz)),
        ]))

    meta = f"{len(groups)} warehouses · {_int(tot[0])} pending documents"
    return (_table(_RET_SUMMARY_HEADERS, summary, total),
            _table(_RET_DETAIL_HEADERS, detail),
            meta)


# ---------------------------------------------------------------------------
# 对外入口
# ---------------------------------------------------------------------------
def build_daily_mail_body(
    data_map: Optional[Dict[str, Any]] = None,
    biz_date: Optional[date] = None,
    attachment_name: str = "",
    notes: Sequence[str] = (),
) -> str:
    """构建仓库运营日报 HTML 正文（3 节，每节一张汇总表 + 一张明细表）。

    Args:
        data_map: handler.key -> 该页 SQL 原始行列表
        biz_date: 报表业务日（滞留天数以此为基准）
        attachment_name: 附件文件名，写进正文便于对号
        notes: 取数失败等异常提示，追加在正文末尾
    Returns:
        HTML 字符串
    """
    data_map = data_map or {}
    biz = biz_date or datetime.now().date()
    date_str = biz.strftime("%Y-%m-%d")

    pick_sum, pick_detail, pick_meta = _picking_tables(_rows(data_map, "picking_data"))
    cont_sum, cont_detail, cont_meta = _container_tables(
        _rows(data_map, "container_receiving"), biz)
    ret_sum, ret_detail, ret_meta = _store_return_tables(_rows(data_map, "store_return"), biz)

    att = f" <b>{_esc(attachment_name)}</b>" if attachment_name else ""

    def _src(parts: Sequence[str]) -> str:
        return f'<div style="{_SRC}">{" · ".join(p for p in parts if p)}</div>'

    note_html = ""
    if notes:
        items = "".join(f"<li>{_esc(n)}</li>" for n in notes)
        note_html = (f'<div style="{_SRC}"><b>Data notes:</b>'
                     f'<ul style="margin:2px 0 0 16px;">{items}</ul></div>')

    parts = [
        f'<div style="{_P}">Dear Team,</div>',
        f'<div style="{_P}">Please find below the daily warehouse operations data for '
        f'<b>{_esc(date_str)}</b>, summarized by warehouse, with a focus on the following '
        f'three key areas:</div>',
        f'<div style="{_P}">1. <b>Daily Picking Data</b></div>',
        f'<div style="{_P}">2. <b>Containers pending receiving inspection.</b></div>',
        f'<div style="{_P}">3. <b>Store returns pending receiving inspection.</b></div>',
        f'<div style="{_P}">Please organize the data by warehouse and provide daily details '
        f'where applicable, so that the logistics operations team can monitor warehouse '
        f'workload, identify outstanding tasks, and follow up on operational delays. '
        f'The full detail is available in the attached report{att}.</div>',

        f'<div style="{_H2}">1. Daily Picking Data</div>',
        f'<div style="{_H3}">1.1 Summary by warehouse</div>',
        _src([f"Source: sheet <i>Daily Picking</i>",
              f"picking date {_esc(date_str)}",
              _esc(pick_meta)]),
        pick_sum,
        f'<div style="{_H3}">1.2 Daily detail by store</div>',
        _src([f"Source: sheet <i>Daily Picking</i>",
              "one row per store; W02 stores are merged from their category split",
              "Order Qty excludes accessories / shopping bags, "
              "Order Qty w/ Shopping Bag includes them"]),
        pick_detail,

        f'<div style="{_H2}">2. Containers Pending Receiving Inspection</div>',
        f'<div style="{_H3}">2.1 Summary by warehouse</div>',
        _src([f"Source: sheet <i>Container Receiving</i>",
              "receiving documents not yet closed (flag = 0), all dates",
              _esc(cont_meta)]),
        cont_sum,
        f'<div style="{_H3}">2.2 Pending documents</div>',
        _src([f"Source: sheet <i>Container Receiving</i>",
              "Days = calendar days since the receiving date; rows pending more than "
              "5 days are highlighted",
              "Containers = distinct container numbers (0 = container number not "
              "recorded for this warehouse)"]),
        cont_detail,

        f'<div style="{_H2}">3. Store Returns Pending Receiving Inspection</div>',
        f'<div style="{_H3}">3.1 Summary by warehouse</div>',
        _src([f"Source: sheet <i>Store Return</i>",
              "return documents still in progress (flag = 1), all dates",
              _esc(ret_meta)]),
        ret_sum,
        f'<div style="{_H3}">3.2 Pending documents</div>',
        _src([f"Source: sheet <i>Store Return</i>",
              "Days = calendar days since the return date; rows pending more than "
              "5 days are highlighted"]),
        ret_detail,

        note_html,
        f'<div style="{_P}">Thank you for your support and cooperation.</div>',
        f'<div style="{_P}">Best regards</div>',
        f'<div style="{_SRC}">Generated by the reporting service on '
        f'{datetime.now().strftime("%Y-%m-%d %H:%M")} · data as of {_esc(date_str)} · '
        f'figures are taken from the same queries as the attached workbook.</div>',
    ]
    return (
        '<div style="font-family:\'Segoe UI\',Arial,sans-serif;font-size:13px;color:#262626;">'
        + "".join(parts)
        + "</div>"
    )
