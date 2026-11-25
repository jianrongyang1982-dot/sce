"""
日报邮件正文（HTML）生成模块 —— Logistics_Orders_Inventory_Report 专用

2026-11-11 新增：日报附件改为一封「数据交付型」邮件，正文分 5 节，
每节内嵌一张小表（HTML），收件人不开附件也能看到关键数字。

五节与报表页签的对应关系（按用户确认）:
    1. Container Management      -> 1.1「1 集装箱跟踪 Container Tracking」按品牌汇总（滚动 30 天）
                                    1.2 未完成验收单逐单明细（含滞留天数）
                                    1.3 集装箱月度收货统计（品牌为行、月份为列，去重标准箱号）
    2. Outbound Order Management -> 2.1「3 零售发货 Retail」今日维度
                                    2.2「4 批发客户发货 Wholesale」今日维度
                                    2.3「5 领用部门 Requisition」今日维度
                                    2.4「汇总总览 Overview」按品牌口径（完整自然月，与 Excel 同源取数）
    3. Delivery Fulfillment Rate -> 「16 品牌配送满足率分析 Brand Fill Rate」
    4. Delivery Discrepancy Rate -> 「12 配送差异 Delivery Discrepancy」的「差异行数 品牌×月份」块
    5. Inventory Management      -> 5.1「9 库存 Inventory」仅 000000 存货地（含该存货地内的 SKU 数）；
                                    5.2「10 呆滞库存 Slow-moving」四档 SKU 数 + 库存金额同表并列
                                        （每档下分 SKU / Amt 两个子列）+ 呆滞率

设计约束:
    - 只读 data_map（各页 SQL 的原始行），不重新查库、不解析 Excel 公式，
      因此邮件数字与 Excel 同源同口径。
    - 纯 HTML + 内联样式，兼容 Outlook / Gmail；不引用外部 CSS、不用 flex/grid。
"""
from __future__ import annotations

import html
from datetime import date, datetime
from typing import Any, Dict, Iterable, List, Optional, Sequence, Tuple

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
_P = "font-family:'Segoe UI',Arial,sans-serif;font-size:13px;line-height:1.6;margin:8px 0;"
_TOTAL_ROW = "background:#fff2cc;font-weight:600;"
# 滞留预警（对应 Excel 页 1 的整行浅红 + 深红字）：未完成且验收超过 5 天
_WARN_FILL = "background:#FFC7CE;color:#9C0006;"
_TD_WARN = _TD_C + _WARN_FILL + "font-weight:600;"
_TD_WARN_L = _TD_L + _WARN_FILL + "font-weight:600;"
_TD_WARN_C = _TD_C + _WARN_FILL
_TD_WARN_R = _TD_R + _WARN_FILL
# 无建议零售价（金额不可计算）的单元格：置灰
_TD_NA = _TD_R + "color:#999;"

NO_DATA = "-"


# ---------------------------------------------------------------------------
# 取值工具
# ---------------------------------------------------------------------------
def _rows(data_map: Optional[Dict], sheet_key: str, query_key: str) -> List[Dict[str, Any]]:
    """从 data_map 取某页某查询的行；缺任何一层都返回空列表（不抛异常）。"""
    if not isinstance(data_map, dict):
        return []
    page = data_map.get(sheet_key)
    if not isinstance(page, dict):
        return []
    got = page.get(query_key)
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


def _brand_key(code) -> Any:
    """品牌编码归一：None / 空 → -1（未分类）；数字串转 int 以便排序。"""
    if code is None:
        return -1
    s = str(code).strip()
    if s == "":
        return -1
    try:
        return int(s)
    except ValueError:
        return s


def _brand_label(code, name: str = "") -> str:
    if code == -1:
        return "Unclassified 未分类"
    label = "" if code is None else str(code).strip()
    name = (name or "").strip()
    if label and name:
        return f"{label} {name}"
    return label or name or NO_DATA


def _brand_sort_key(code) -> Tuple[int, Any]:
    if code == -1:
        return (2, 0)
    if isinstance(code, int):
        return (0, code)
    return (1, str(code))


def _fmt_int(v) -> str:
    return f"{_int(v):,}"


def _fmt_pct(v, digits: int = 2) -> str:
    if v is None:
        return NO_DATA
    return f"{_num(v) * 100:.{digits}f}%"


def _esc(s) -> str:
    return html.escape("" if s is None else str(s))


def _month_window(report_date: Optional[date], n: int = 12) -> List[str]:
    """近 n 个月（含当月），格式 YYYY-MM。"""
    base = report_date or datetime.now()
    out = []
    for i in range(n - 1, -1, -1):
        y, m = base.year, base.month - i
        while m <= 0:
            m += 12
            y -= 1
        out.append(f"{y}-{m:02d}")
    return out


# ---------------------------------------------------------------------------
# 表格渲染
# ---------------------------------------------------------------------------
def _table(headers: Sequence[str], rows: Iterable[Sequence[Tuple[str, str]]],
           total_row: Optional[Sequence[Tuple[str, str]]] = None,
           header_rows: Optional[Sequence[Sequence[Tuple[str, int, int]]]] = None) -> str:
    """
    headers: 表头文字（单行）
    rows:    每行是 [(单元格 HTML 文本, 单元格样式), ...]
    total_row: 合计行（同格式，自动加黄底加粗）
    header_rows: 多行表头，优先于 headers。每行是 [(文字, colspan, rowspan), ...]，
                 用于「0-30d / 31-90d …」下再分 SKU / Amt 两子列的合并表头。
    """
    parts = [f'<table style="{_TABLE}">', "<thead>"]
    if header_rows:
        for hr in header_rows:
            parts.append("<tr>")
            for text, colspan, rowspan in hr:
                attr = ""
                if colspan and colspan > 1:
                    attr += f' colspan="{colspan}"'
                if rowspan and rowspan > 1:
                    attr += f' rowspan="{rowspan}"'
                parts.append(f'<th{attr} style="{_TH}">{text}</th>')
            parts.append("</tr>")
    else:
        parts.append("<tr>")
        for h in headers:
            parts.append(f'<th style="{_TH}">{h}</th>')
        parts.append("</tr>")
    parts.append("</thead><tbody>")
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
# 各节数据整理
# ---------------------------------------------------------------------------
def _section_container(data_map: Dict) -> Tuple[str, str]:
    """1. Container Management：集装箱跟踪按品牌汇总。"""
    rows = _rows(data_map, "container_tracking", "container_tracking")
    agg: Dict[Any, Dict[str, Any]] = {}
    for r in rows:
        code = _brand_key(r.get("Brand_ID"))
        info = agg.setdefault(code, {"name": r.get("Brand_Name") or "",
                                     "inspecting": 0, "completed": 0,
                                     "po": 0.0, "recv": 0.0, "dif": 0.0})
        flag = str(r.get("Flag") or "").strip().upper()
        if flag == "COMPLETED":
            info["completed"] += 1
        else:
            info["inspecting"] += 1
        info["po"] += _num(r.get("Po_Qty"))
        info["recv"] += _num(r.get("Receive_Qty"))
        info["dif"] += _num(r.get("Dif_Qty"))

    headers = ["Brand", "Inspecting", "Completed",
               "PO Qty", "Received Qty", "Diff Qty"]
    body, tot = [], [0, 0, 0.0, 0.0, 0.0]
    for code in sorted(agg.keys(), key=_brand_sort_key):
        i = agg[code]
        tot[0] += i["inspecting"]
        tot[1] += i["completed"]
        tot[2] += i["po"]
        tot[3] += i["recv"]
        tot[4] += i["dif"]
        body.append([
            (_esc(_brand_label(code, i["name"])), _TD_L),
            (_fmt_int(i["inspecting"]), _TD_C),
            (_fmt_int(i["completed"]), _TD_C),
            (_fmt_int(i["po"]), _TD_R),
            (_fmt_int(i["recv"]), _TD_R),
            (_fmt_int(i["dif"]), _TD_R),
        ])
    total = [("Total", _TD_L), (_fmt_int(tot[0]), _TD_C), (_fmt_int(tot[1]), _TD_C),
             (_fmt_int(tot[2]), _TD_R), (_fmt_int(tot[3]), _TD_R), (_fmt_int(tot[4]), _TD_R)]
    return _table(headers, body, total if body else None), f"{len(rows)} documents"


def _receive_date(r: Dict[str, Any]) -> Optional[date]:
    """Receive_Date 归一为 date：pymysql 返回 date/datetime，也可能是字符串。"""
    v = r.get("Receive_Date")
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    if isinstance(v, str):
        try:
            return date.fromisoformat(v.strip()[:10])
        except ValueError:
            return None
    return None


def _section_container_incomplete(data_map: Dict,
                                  report_date: Optional[date]) -> Tuple[str, str]:
    """1.2 未完成验收单明细（flag = 0），逐单列出便于跟催。

    Days = 报表基准日 − 首次验收日（自然日）；超过 5 天在 HTML 里标红，
    与 Excel 页「1 集装箱跟踪」的浅红滞留预警同口径。
    """
    rows = [r for r in _rows(data_map, "container_tracking", "container_tracking")
            if str(r.get("Flag") or "").strip().upper() == "INSPECTING"]
    base = report_date or datetime.now().date()

    def _sort_key(r):
        return (_brand_sort_key(_brand_key(r.get("Brand_ID"))),
                str(r.get("Receive_Date") or ""), str(r.get("Dha_No") or ""))

    headers = ["Brand", "DHA No", "Container No", "Receive Date", "Days",
               "PO Qty", "Received Qty", "Diff Qty"]
    body: List[List[Tuple[str, str]]] = []
    tot = [0.0, 0.0, 0.0]
    for r in sorted(rows, key=_sort_key):
        code = _brand_key(r.get("Brand_ID"))
        d = _receive_date(r)
        days = (base - d).days if d else None
        po, recv = _num(r.get("Po_Qty")), _num(r.get("Receive_Qty"))
        dif = _num(r.get("Dif_Qty")) if r.get("Dif_Qty") is not None else po - recv
        tot[0] += po
        tot[1] += recv
        tot[2] += dif
        # 超过 5 天（严格 > 5，第 6 天起）：整行浅红 + 深红字，与 Excel 页 1 同口径
        warn = days is not None and days > 5
        body.append([
            (_esc(_brand_label(code, r.get("Brand_Name") or "")),
             _TD_WARN_L if warn else _TD_L),
            (_esc(r.get("Dha_No") or NO_DATA), _TD_WARN_C if warn else _TD_C),
            (_esc(r.get("Container_No") or NO_DATA), _TD_WARN_C if warn else _TD_C),
            (f"{d:%Y-%m-%d}" if d else NO_DATA, _TD_WARN_C if warn else _TD_C),
            (f"{days}" if days is not None else NO_DATA, _TD_WARN if warn else _TD_C),
            (_fmt_int(po), _TD_WARN_R if warn else _TD_R),
            (_fmt_int(recv), _TD_WARN_R if warn else _TD_R),
            (_fmt_int(dif), _TD_WARN_R if warn else _TD_R),
        ])
    total = [("Total", _TD_L), ("", _TD_C), ("", _TD_C), ("", _TD_C), ("", _TD_C),
             (_fmt_int(tot[0]), _TD_R), (_fmt_int(tot[1]), _TD_R), (_fmt_int(tot[2]), _TD_R)]
    return _table(headers, body, total if body else None), f"{len(rows)} documents"


def _section_container_monthly(data_map: Dict, months: List[str]) -> Tuple[str, str]:
    """1.3 集装箱月度收货统计：品牌为行、月份为列，值为去重标准箱号数。"""
    rows = _rows(data_map, "container_tracking", "monthly_container")
    agg: Dict[Any, Dict[str, Any]] = {}
    for r in rows:
        code = _brand_key(r.get("Brand_ID"))
        info = agg.setdefault(code, {"name": r.get("Brand_Name") or "", "vals": {}})
        if not info["name"]:
            info["name"] = r.get("Brand_Name") or ""
        m = str(r.get("month") or "").strip()
        if m in months:
            info["vals"][m] = info["vals"].get(m, 0) + _int(r.get("Container_Count"))

    headers = ["Brand"] + months + ["Total"]
    body: List[List[Tuple[str, str]]] = []
    col_tot = {m: 0 for m in months}
    grand = 0
    for code in sorted(agg.keys(), key=_brand_sort_key):
        info = agg[code]
        cells = [(_esc(_brand_label(code, info["name"])), _TD_L)]
        row_tot = 0
        for m in months:
            v = info["vals"].get(m, 0)
            row_tot += v
            col_tot[m] += v
            cells.append((_fmt_int(v), _TD_C))
        cells.append((_fmt_int(row_tot), _TD_C))
        grand += row_tot
        body.append(cells)
    total = ([("Total", _TD_L)] + [(_fmt_int(col_tot[m]), _TD_C) for m in months]
             + [(_fmt_int(grand), _TD_C)])
    return _table(headers, body, total if body else None), f"{len(rows)} brand-months"


def _mtd_by_brand(data_map: Dict, sheet_key: str) -> Dict[Any, Dict[str, Any]]:
    """从 brand_period 长表取「本月 MTD」的品牌 qty。"""
    out: Dict[Any, Dict[str, Any]] = {}
    for r in _rows(data_map, sheet_key, "brand_period"):
        if str(r.get("period") or "") != "this_month":
            continue
        code = _brand_key(r.get("brand_code"))
        info = out.setdefault(code, {"name": r.get("brand_name") or "", "qty": 0.0})
        info["qty"] += _num(r.get("qty"))
    return out


# ---------------------------------------------------------------------------
# 2.1 / 2.2 / 2.3 今日出货（页 3 / 4 / 5 的「今日 Today」维度）
#   (data_map key, 页签名, 第一个指标英文表头, 第一个指标字段名)
#   三页 brand_period 的第一个指标字段不同：零售 store_cnt / 批发 customer_cnt /
#   领用 dept_cnt，其余字段（order_cnt / line_cnt / qty / pick_ctn）完全一致。
# ---------------------------------------------------------------------------
_OUT_TODAY_SPECS = (
    ("retail", "3 零售发货 Retail", "Stores", "store_cnt"),
    ("wholesale", "4 批发客户发货 Wholesale", "Customers", "customer_cnt"),
    ("requisition", "5 领用部门 Requisition", "Depts", "dept_cnt"),
)


def _section_outbound_today(data_map: Dict) -> List[Tuple[str, str, str]]:
    """今日出货明细：按品牌一行，返回 [(页签名, 表头说明, HTML 表), ...]。

    brand_period 的 period='today' 行只在当日确有出库单据时才存在，
    因此这里天然只列「今日有出货」的品牌，不会出现整表 0 行的噪音。
    """
    out: List[Tuple[str, str, str]] = []
    for key, sheet_name, first_hdr, first_field in _OUT_TODAY_SPECS:
        agg: Dict[Any, Dict[str, Any]] = {}
        for r in _rows(data_map, key, "brand_period"):
            if str(r.get("period") or "") != "today":
                continue
            code = _brand_key(r.get("brand_code"))
            info = agg.setdefault(code, {"name": r.get("brand_name") or "",
                                         "first": 0, "orders": 0, "lines": 0,
                                         "qty": 0.0, "ctn": 0})
            info["first"] += _int(r.get(first_field))
            info["orders"] += _int(r.get("order_cnt"))
            info["lines"] += _int(r.get("line_cnt"))
            info["qty"] += _num(r.get("qty"))
            info["ctn"] += _int(r.get("pick_ctn"))

        headers = ["Brand", first_hdr, "Orders", "Lines", "Qty", "Pick CTN"]
        body: List[List[Tuple[str, str]]] = []
        tot = [0, 0, 0, 0.0, 0]
        for code in sorted(agg.keys(), key=_brand_sort_key):
            i = agg[code]
            for idx, v in enumerate((i["first"], i["orders"], i["lines"], i["qty"], i["ctn"])):
                tot[idx] += v
            body.append([
                (_esc(_brand_label(code, i["name"])), _TD_L),
                (_fmt_int(i["first"]), _TD_C),
                (_fmt_int(i["orders"]), _TD_C),
                (_fmt_int(i["lines"]), _TD_C),
                (_fmt_int(i["qty"]), _TD_R),
                (_fmt_int(i["ctn"]), _TD_R),
            ])

        if body:
            total = [("Total", _TD_L),
                     (_fmt_int(tot[0]), _TD_C), (_fmt_int(tot[1]), _TD_C),
                     (_fmt_int(tot[2]), _TD_C), (_fmt_int(tot[3]), _TD_R),
                     (_fmt_int(tot[4]), _TD_R)]
            table = _table(headers, body, total)
            note = (f"by brand: {first_hdr.lower()}, orders, lines, quantity "
                    f"and picked cartons")
        else:
            # 当日无出库单据：仍输出一张单行表，保持正文结构稳定、不出现空洞
            table = (f'<table style="{_TABLE}"><tbody><tr>'
                     f'<td style="{_TD_L}">No shipment recorded today — '
                     f'{_esc(sheet_name)}</td></tr></tbody></table>')
            note = ""
        out.append((sheet_name, note, table))
    return out


def _section_outbound(data_map: Dict) -> Tuple[str, str]:
    """2.4 By Brand Summary：与「汇总总览 Overview」同源（按品牌，完整自然月）。"""
    keys = ("retail", "wholesale", "requisition",
            "returns_store", "returns_wholesale", "returns_dept")
    retail = _mtd_by_brand(data_map, "retail")
    whole = _mtd_by_brand(data_map, "wholesale")
    req = _mtd_by_brand(data_map, "requisition")
    rets = {}
    for key in ("returns_store", "returns_wholesale", "returns_dept"):
        for code, info in _mtd_by_brand(data_map, key).items():
            cur = rets.setdefault(code, {"name": info["name"], "qty": 0.0})
            cur["qty"] += info["qty"]

    # 品牌全集：与 Excel ⑥ 块同源（各明细页品牌并集），
    # 本月无任何活动的品牌也保留一行 0，保证邮件与附件品牌行一一对应。
    codes = set(retail) | set(whole) | set(req) | set(rets)
    names: Dict[Any, str] = {}
    for key in keys:
        for r in _rows(data_map, key, "monthly_12m_by_brand"):
            code = _brand_key(r.get("brand_code"))
            codes.add(code)
            if code not in names and r.get("brand_name"):
                names[code] = str(r.get("brand_name")).strip()

    headers = ["Brand", "Retail Qty", "Wholesale Qty", "Requisition Qty",
               "Outbound Total", "Returns Total", "Net Outbound", "Return Rate"]
    body = []
    t_r = t_w = t_q = t_ret = 0.0
    for code in sorted(codes, key=_brand_sort_key):
        name = ((retail.get(code) or whole.get(code) or req.get(code) or rets.get(code) or {})
                .get("name") or names.get(code) or "")
        r_qty = (retail.get(code) or {}).get("qty", 0.0)
        w_qty = (whole.get(code) or {}).get("qty", 0.0)
        q_qty = (req.get(code) or {}).get("qty", 0.0)
        out_total = r_qty + w_qty + q_qty
        ret_qty = (rets.get(code) or {}).get("qty", 0.0)
        t_r += r_qty
        t_w += w_qty
        t_q += q_qty
        t_ret += ret_qty
        rate = (ret_qty / out_total) if out_total else None
        body.append([
            (_esc(_brand_label(code, name)), _TD_L),
            (_fmt_int(r_qty), _TD_R), (_fmt_int(w_qty), _TD_R), (_fmt_int(q_qty), _TD_R),
            (_fmt_int(out_total), _TD_R), (_fmt_int(ret_qty), _TD_R),
            (_fmt_int(out_total - ret_qty), _TD_R),
            (_fmt_pct(rate, 3) if rate is not None else NO_DATA, _TD_R),
        ])
    t_out = t_r + t_w + t_q
    total = [("Total", _TD_L),
             (_fmt_int(t_r), _TD_R), (_fmt_int(t_w), _TD_R), (_fmt_int(t_q), _TD_R),
             (_fmt_int(t_out), _TD_R), (_fmt_int(t_ret), _TD_R),
             (_fmt_int(t_out - t_ret), _TD_R),
             (_fmt_pct(t_ret / t_out, 3) if t_out else NO_DATA, _TD_R)]
    return _table(headers, body, total if body else None), "MTD, by brand"


def _section_fill_rate(data_map: Dict, months: List[str]) -> Tuple[str, str]:
    """3. Delivery Fulfillment Rate：品牌 × 月份，值为配送行数满足率。"""
    rows = _rows(data_map, "brand_fill_rate", "brand_fill_rate")
    agg: Dict[Any, Dict[str, Any]] = {}
    for r in rows:
        code = _brand_key(r.get("brand_code"))
        info = agg.setdefault(code, {"name": r.get("brand_name") or "",
                                     "rate": {}, "lines": {}, "deliv": {}})
        m = str(r.get("month") or "")
        if m in months:
            info["rate"][m] = r.get("delivery_line_fill_rate")
            info["lines"][m] = _num(r.get("order_line_count"))
            info["deliv"][m] = _num(r.get("delivered_line_count"))

    headers = ["Brand"] + months + ["Annual<br>年度"]
    body = []
    for code in sorted(agg.keys(), key=_brand_sort_key):
        i = agg[code]
        cells = [(_esc(_brand_label(code, i["name"])), _TD_L)]
        for m in months:
            cells.append((_fmt_pct(i["rate"].get(m)) if m in i["rate"] else NO_DATA, _TD_C))
        lines = sum(i["lines"].get(m, 0.0) for m in months)
        deliv = sum(i["deliv"].get(m, 0.0) for m in months)
        cells.append((_fmt_pct(deliv / lines) if lines else NO_DATA, _TD_C))
        body.append(cells)
    return _table(headers, body), "line-based: delivered lines ÷ order lines"


def _section_discrepancy(data_map: Dict, months: List[str]) -> Tuple[str, str]:
    """4. Delivery Discrepancy Rate：品牌 × 月份，值为差异行数（短发 + 超发）。"""
    rows = _rows(data_map, "delivery_variance", "monthly_12m_by_brand")
    agg: Dict[Any, Dict[str, Any]] = {}
    for r in rows:
        try:
            if int(r.get("ration_group")) != 0:
                continue
        except (TypeError, ValueError):
            continue
        code = _brand_key(r.get("brand_code"))
        info = agg.setdefault(code, {"name": r.get("brand_name") or "", "vals": {}})
        m = str(r.get("month") or "")
        if m in months:
            info["vals"][m] = info["vals"].get(m, 0.0) + _num(r.get("line_cnt"))

    headers = ["Brand"] + months + ["Total"]
    body = []
    col_tot = [0.0] * len(months)
    for code in sorted(agg.keys(), key=_brand_sort_key):
        i = agg[code]
        cells = [(_esc(_brand_label(code, i["name"])), _TD_L)]
        row_tot = 0.0
        for idx, m in enumerate(months):
            v = i["vals"].get(m, 0.0)
            row_tot += v
            col_tot[idx] += v
            cells.append((_fmt_int(v), _TD_R))
        cells.append((_fmt_int(row_tot), _TD_R))
        body.append(cells)
    total = [("Total", _TD_L)] + [(_fmt_int(v), _TD_R) for v in col_tot] + \
            [(_fmt_int(sum(col_tot)), _TD_R)]
    return _table(headers, body, total if body else None), "discrepancy lines (short + over delivery)"


def _section_inventory(data_map: Dict) -> Tuple[str, str]:
    """5.1 库存：数量 / 金额 / SKU 数只取 000000（Normal）存货地。

    Sku_Count 取 @query:inventory 中 Department_ID = '000000' 那一行的
    COUNT(DISTINCT gdid)（该品牌在该存货地内的 SKU 品项数），与 Excel
    「9 库存 Inventory」000000 块的「SKU数」子列同源；
    不能再用品牌级去重的 inventory_sku_count（那是跨全部存货地的数）。
    """
    rows = _rows(data_map, "inventory", "inventory")
    agg: Dict[Any, Dict[str, Any]] = {}
    # 先登记品牌全集（与附件「9 库存」的品牌行一致：该品牌在任何存货地有库存即入表），
    # 再只累加 000000 的三列，其余存货地的品牌显示 0，行数与附件对齐。
    for r in rows:
        code = _brand_key(r.get("Brand_ID"))
        info = agg.setdefault(code, {"name": r.get("Brand_Name") or "",
                                     "sku": 0.0, "qty": 0.0, "amt": 0.0})
        if not info["name"]:
            info["name"] = r.get("Brand_Name") or ""
    for r in rows:
        if str(r.get("Department_ID") or "").strip() != "000000":
            continue
        code = _brand_key(r.get("Brand_ID"))
        info = agg[code]
        info["sku"] += _num(r.get("Sku_Count"))
        info["qty"] += _num(r.get("Inventory_Qty"))
        info["amt"] += _num(r.get("Inventory_Amount"))

    headers = ["Brand", "SKU Count", "Inventory Qty", "Inventory Amount"]
    body = []
    t_sku = t_qty = t_amt = 0.0
    for code in sorted(agg.keys(), key=_brand_sort_key):
        i = agg[code]
        t_sku += i["sku"]
        t_qty += i["qty"]
        t_amt += i["amt"]
        body.append([
            (_esc(_brand_label(code, i["name"])), _TD_L),
            (_fmt_int(i["sku"]), _TD_R),
            (_fmt_int(i["qty"]), _TD_R),
            (f"{i['amt']:,.2f}", _TD_R),
        ])
    total = [("Total", _TD_L), (_fmt_int(t_sku), _TD_R),
             (_fmt_int(t_qty), _TD_R), (f"{t_amt:,.2f}", _TD_R)]
    return _table(headers, body, total if body else None), \
        "location 000000 (Normal) only; SKU count = distinct items held in this " \
        "location; 0 means no stock in this location"


def _section_slow_moving(data_map: Dict) -> Tuple[str, str]:
    """5.2 呆滞库存：按品牌四档动销 SKU 数 + 库存金额（同表并列）+ 呆滞率。

    每档下分 SKU / Amt 两个子列（两行合并表头），一张表看全，
    与附件页「10 呆滞库存 Slow-moving」C~G（SKU）与 H~L（金额）同源。
    金额 = 库存数量 × 建议零售价（v_goods.adviceprice）。
    有 SKU 但金额全为 0 的品牌（主数据无建议零售价，如 Hooga 1999）
    金额显示 "-" 且不计入合计，避免误读成「库存无价值」。
    """
    rows = _rows(data_map, "slow_moving", "slow_moving")
    header_rows = [
        [("Brand", 1, 2), ("0-30d", 2, 1), ("31-90d", 2, 1), ("91-180d", 2, 1),
         (">180d", 2, 1), ("Total", 2, 1), ("Slow Rate", 1, 2)],
        [("SKU", 1, 1), ("Amt", 1, 1), ("SKU", 1, 1), ("Amt", 1, 1),
         ("SKU", 1, 1), ("Amt", 1, 1), ("SKU", 1, 1), ("Amt", 1, 1),
         ("SKU", 1, 1), ("Amt", 1, 1)],
    ]
    body: List[List[Tuple[str, str]]] = []
    tot = [0.0] * 5          # 四档 SKU + 合计 SKU
    amt_tot = [0.0] * 5      # 四档金额 + 合计金额
    for r in sorted(rows, key=lambda x: _brand_sort_key(_brand_key(x.get("Brand_ID")))):
        code = _brand_key(r.get("Brand_ID"))
        b30, b90, b180, bmore = (_num(r.get("Aging_30_Bucket")), _num(r.get("Aging_90_Bucket")),
                                 _num(r.get("Aging_180_Bucket")), _num(r.get("More_Than_Aging_Bucket")))
        total = b30 + b90 + b180 + bmore
        for idx, v in enumerate((b30, b90, b180, bmore, total)):
            tot[idx] += v
        slow = ((b180 + bmore) / total) if total else None

        a30 = round(_num(r.get("Inv_amt_30d")), 2)
        a90 = round(_num(r.get("Inv_amt_90d")), 2)
        a180 = round(_num(r.get("Inv_amt_180d")), 2)
        amore = round(_num(r.get("Inv_amt_Other")), 2)
        amt_total = round(a30 + a90 + a180 + amore, 2)
        priced = amt_total > 0 or total == 0
        if priced:
            for idx, v in enumerate((a30, a90, a180, amore, amt_total)):
                amt_tot[idx] += v

        amt_style = _TD_R if priced else _TD_NA
        amt_text = (lambda v: f"{v:,.2f}") if priced else (lambda v: NO_DATA)
        body.append([
            (_esc(_brand_label(code, r.get("Brand_Name") or "")), _TD_L),
            (_fmt_int(b30), _TD_R), (amt_text(a30), amt_style),
            (_fmt_int(b90), _TD_R), (amt_text(a90), amt_style),
            (_fmt_int(b180), _TD_R), (amt_text(a180), amt_style),
            (_fmt_int(bmore), _TD_R), (amt_text(amore), amt_style),
            (_fmt_int(total), _TD_R), (amt_text(amt_total), amt_style),
            (_fmt_pct(slow) if slow is not None else NO_DATA, _TD_R),
        ])

    t_total = tot[4]
    total_row = [("Total", _TD_L)]
    for idx in range(4):
        total_row.append((_fmt_int(tot[idx]), _TD_R))
        total_row.append((f"{amt_tot[idx]:,.2f}", _TD_R))
    total_row.append((_fmt_int(tot[4]), _TD_R))
    total_row.append((f"{amt_tot[4]:,.2f}", _TD_R))
    total_row.append((_fmt_pct((tot[2] + tot[3]) / t_total) if t_total else NO_DATA, _TD_R))

    html_out = _table([], body, total_row if body else None, header_rows=header_rows)
    return html_out, ("SKU count and stock value by aging bucket; stock value = on-hand qty × "
                      "advised retail price (v_goods.adviceprice); "
                      "\"-\" = no advised price in the item master, excluded from the Total column")


# ---------------------------------------------------------------------------
# 对外入口
# ---------------------------------------------------------------------------
def build_daily_mail_body(
    data_map: Optional[Dict],
    report_date: Optional[date] = None,
    attachment_name: str = "",
) -> str:
    """
    构建日报 HTML 正文（5 节，每节内嵌数据表）。

    Args:
        data_map: main.py 的 sheet_data_map（各页 SQL 原始结果）
        report_date: 报表基准日
        attachment_name: 附件文件名，写进正文便于对号
    Returns:
        HTML 字符串
    """
    data_map = data_map or {}
    months = _month_window(report_date, 12)
    date_str = (report_date or datetime.now()).strftime("%Y-%m-%d")

    t1, n1 = _section_container(data_map)
    # 1.2 未完成明细 / 1.3 月度收货统计（固定近 12 个自然月，每月 1 号至月末）
    t1b, n1b = _section_container_incomplete(data_map, report_date)
    c_months = _month_window(report_date, 12)
    t1c, _ = _section_container_monthly(data_map, c_months)
    today_out = _section_outbound_today(data_map)
    t2, _ = _section_outbound(data_map)
    t3, _ = _section_fill_rate(data_map, months)
    t4, _ = _section_discrepancy(data_map, months)
    t5a, n5a = _section_inventory(data_map)
    t5b, n5b = _section_slow_moving(data_map)

    att = f" <b>{_esc(attachment_name)}</b>" if attachment_name else ""

    # 2.1 / 2.2 / 2.3 —— 今日出货（页 3 / 4 / 5 的「今日 Today」维度）
    today_blocks: List[str] = []
    for idx, (sheet_name, note, table) in enumerate(today_out, start=1):
        short = sheet_name.split(" ", 1)[1] if " " in sheet_name else sheet_name
        src = (f'Source: sheet <i>{_esc(sheet_name)}</i>, '
               f'today only ({_esc(date_str)})')
        if note:
            src += f' — {_esc(note)}'
        today_blocks.extend([
            f'<div style="{_H3}">2.{idx} {_esc(short)} — today</div>',
            f'<div style="{_SRC}">{src}.</div>',
            table,
        ])

    parts = [
        f'<div style="{_P}">Dear Logistics Team and PC Team,</div>',
        f'<div style="{_P}">To support operational performance monitoring and data analysis, '
        f'please find below the key figures for <b>{_esc(date_str)}</b>, extracted from the '
        f'attached report{att}. The full detail is available in the attachment, sheet by sheet, '
        f'as referenced under each table.</div>',

        f'<div style="{_H2}">1. Container Management</div>',
        f'<div style="{_H3}">1.1 By brand — rolling 30 days</div>',
        f'<div style="{_SRC}">Source: sheet <i>1 集装箱跟踪 Container Tracking</i> — '
        f'receipts grouped by DHA document and brand over the rolling 30 days ({_esc(n1)}).</div>',
        t1,

        f'<div style="{_H3}">1.2 Incomplete receipts (未完成)</div>',
        f'<div style="{_SRC}">Source: sheet <i>1 集装箱跟踪 Container Tracking</i> — '
        f'{_esc(n1b)} still INSPECTING (flag = 0). Days = calendar days since first receipt; '
        f'rows pending more than 5 days are highlighted.</div>',
        t1b,

        f'<div style="{_H3}">1.3 Monthly container receipts (品牌 × 月份)</div>',
        f'<div style="{_SRC}">Source: sheet <i>1 集装箱跟踪 Container Tracking</i> — '
        f'distinct standard container numbers (4 capital letters + digits) by brand and '
        f'calendar month (1st to month end), last {len(c_months)} months.</div>',
        t1c,

        f'<div style="{_H2}">2. Outbound Order Management</div>',
        *today_blocks,
        f'<div style="{_H3}">2.4 By Brand Summary — month-to-date</div>',
        f'<div style="{_SRC}">Source: sheet <i>汇总总览 Overview</i> (by brand, full calendar month) '
        f'— same basis as the Excel overview; numbers are computed from the underlying detail '
        f'queries, not from cell formulas. Outbound Total = Retail + Wholesale + '
        f'Requisition; Return Rate = Returns ÷ Outbound.</div>',
        t2,

        f'<div style="{_H2}">3. Delivery Fulfillment Rate</div>',
        f'<div style="{_SRC}">Source: sheet <i>16 品牌配送满足率分析 Brand Fill Rate</i> — '
        f'by brand and month. A line counts as fulfilled when delivered qty ≥ ordered qty. '
        f'Annual = Σ fulfilled lines ÷ Σ order lines.</div>',
        t3,

        f'<div style="{_H2}">4. Delivery Discrepancy Rate</div>',
        f'<div style="{_SRC}">Source: sheet <i>12 配送差异 Delivery Discrepancy</i> — '
        f'discrepancy lines by brand and month. A line is counted when Ration_Dif = 1 '
        f'(short delivery) or 2 (over delivery).</div>',
        t4,

        f'<div style="{_H2}">5. Inventory Management</div>',
        f'<div style="{_H3}">5.1 Inventory on hand</div>',
        f'<div style="{_SRC}">Source: sheet <i>9 库存 Inventory</i> — {_esc(n5a)}.</div>',
        t5a,
        f'<div style="{_H3}">5.2 Slow-moving stock</div>',
        f'<div style="{_SRC}">Source: sheet <i>10 呆滞库存 Slow-moving</i> — {_esc(n5b)}. '
        f'Slow Rate = (91–180d + &gt;180d) ÷ Total.</div>',
        t5b,

        f'<div style="{_P}">This information will help us monitor logistics performance, '
        f'identify operational issues, and improve inventory and delivery management.</div>',
        f'<div style="{_P}">Thank you for your support and cooperation.</div>',
        f'<div style="{_SRC}">Generated by the reporting service on '
        f'{datetime.now().strftime("%Y-%m-%d %H:%M")} · data as of {_esc(date_str)}</div>',
    ]
    return (
        '<div style="font-family:\'Segoe UI\',Arial,sans-serif;font-size:13px;color:#262626;">'
        + "".join(parts)
        + "</div>"
    )
