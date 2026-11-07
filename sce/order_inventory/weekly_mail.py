"""
周报邮件正文构建

把周报关键数字直接写进邮件正文，收件人不打开附件也能看到本周概况。
周报按货主（Owner_ID）分页，正文也按货主分块列出。
main.py（命令行/定时）与 gui_app.py（图形界面）共用，避免两处文案不一致。
"""
from datetime import datetime
from typing import Any, Dict, List, Optional

# 4 个查询里各指标所在的结果集
_SOURCE_FIELDS = {
    "receiving_daily": ("po_qty", "receive_qty"),
    "putaway_daily": ("putaway_qty",),
    "picking_daily": ("order_pick_line", "actual_pick_line",
                      "order_pick_qty", "actual_pick_qty"),
    "outbound_daily": ("box_count", "store_count"),
}

_ALL_FIELDS = [f for fs in _SOURCE_FIELDS.values() for f in fs]


def _int(v) -> int:
    if v is None:
        return 0
    try:
        return int(round(float(v)))
    except (TypeError, ValueError):
        return 0


def rate_text(a: int, b: int) -> str:
    """比率格式化：% 前 2 位小数；分母为 0 显示 0.00%"""
    return f"{(a / b if b else 0.0) * 100:.2f}%"


def weekly_owner_totals(data: Optional[Dict[str, Any]]) -> List[Dict[str, Any]]:
    """
    按货主汇总周报 4 个查询结果。

    Args:
        data: {"receiving_daily": [...], "putaway_daily": [...],
               "picking_daily": [...], "outbound_daily": [...]}
              每行需含 Owner_ID / Owner_Name

    Returns:
        [{"owner_id": "W01", "owner_name": "MMS Warehouse",
          "po": ..., "recv": ..., "putaway": ...,
          "pick_l_ord": ..., "pick_l_act": ..., "pick_p_ord": ..., "pick_p_act": ...,
          "boxes": ..., "stores": ...}, ...]  按 owner_id 升序
    """
    d = data if isinstance(data, dict) else {}
    bucket: Dict[str, Dict[str, Any]] = {}

    for key, fields in _SOURCE_FIELDS.items():
        for r in (d.get(key) or []):
            if not isinstance(r, dict):
                continue
            oid = str(r.get("Owner_ID") or "").strip()
            if not oid:
                continue
            item = bucket.get(oid)
            if item is None:
                item = bucket[oid] = {"owner_id": oid, "owner_name": "",
                                      **{f: 0 for f in _ALL_FIELDS}}
            name = str(r.get("Owner_Name") or "").strip()
            if name and not item["owner_name"]:
                item["owner_name"] = name
            for f in fields:
                item[f] += _int(r.get(f))

    # 结果集字段名 → 正文用的短名
    alias = {
        "po_qty": "po", "receive_qty": "recv", "putaway_qty": "putaway",
        "order_pick_line": "pick_l_ord", "actual_pick_line": "pick_l_act",
        "order_pick_qty": "pick_p_ord", "actual_pick_qty": "pick_p_act",
        "box_count": "boxes", "store_count": "stores",
    }
    out = []
    for oid in sorted(bucket):
        raw = bucket[oid]
        item = {"owner_id": oid, "owner_name": raw["owner_name"]}
        for src, dst in alias.items():
            item[dst] = raw[src]
        out.append(item)
    return out


def weekly_totals(data: Optional[Dict[str, Any]]) -> Dict[str, int]:
    """全部货主合计（用于正文末尾的「合计」块）"""
    rows = weekly_owner_totals(data)
    keys = ("po", "recv", "putaway", "pick_l_ord", "pick_l_act",
            "pick_p_ord", "pick_p_act", "boxes", "stores")
    return {k: sum(r[k] for r in rows) for k in keys}


def _owner_block(t: Dict[str, Any]) -> List[str]:
    """单个货主的 3 行摘要"""
    return [
        f"【{t['owner_id']}  {t['owner_name']}】",
        f"  入库收货 {t['po']:,} / 实收 {t['recv']:,}（{rate_text(t['recv'], t['po'])}）；"
        f"上架 {t['putaway']:,}（{rate_text(t['putaway'], t['recv'])}）",
        f"  拣货 {t['pick_l_ord']:,} 行 / {t['pick_p_ord']:,} 件"
        f"（{rate_text(t['pick_l_act'], t['pick_l_ord'])} / {rate_text(t['pick_p_act'], t['pick_p_ord'])}）；"
        f"出库 {t['boxes']:,} 箱 / {t['stores']:,} 店次",
        "",
    ]


def build_weekly_mail_body(data: Optional[Dict[str, Any]], week_start, week_end) -> str:
    """
    生成周报邮件正文（纯文本，按货主分块）。

    Args:
        data: 周报查询结果（含全部货主）
        week_start / week_end: 周区间（date）
    """
    owners = weekly_owner_totals(data)
    owner_ids = " / ".join(o["owner_id"] for o in owners) or "无数据"

    lines = [
        "各位同事，",
        "",
        f"附件为 {week_start:%Y-%m-%d} ~ {week_end:%Y-%m-%d}（周一至周日）仓库作业监控周报，"
        f"按货主分 {len(owners) or 1} 页（{owner_ids}）。",
        "",
        "本周概览（按货主）：",
        "",
    ]
    for t in owners:
        lines.extend(_owner_block(t))

    if len(owners) > 1:
        g = weekly_totals(data)
        lines.extend([
            "【全部货主合计】",
            f"  入库收货 {g['po']:,} / 实收 {g['recv']:,}（{rate_text(g['recv'], g['po'])}）；"
            f"上架 {g['putaway']:,}（{rate_text(g['putaway'], g['recv'])}）",
            f"  拣货 {g['pick_l_ord']:,} 行 / {g['pick_p_ord']:,} 件"
            f"（{rate_text(g['pick_l_act'], g['pick_l_ord'])} / {rate_text(g['pick_p_act'], g['pick_p_ord'])}）；"
            f"出库 {g['boxes']:,} 箱 / {g['stores']:,} 店次",
            "",
        ])

    lines.extend([
        "口径说明：",
        "  · 上架量按「上架作业日」归集，当天上架的可能是前一天甚至更早收到的货，",
        "    故单日差异会为负、上架率可能超过 100%，只有周合计才具可比性。",
        "  · 拣货完成率可能超过 100%，因实际拣货件数可多于订单件数（超拣），未做封顶。",
        "  · 某货主只在部分环节有单时（如仅入库、或仅拣货出库），对应列为 0 属正常。",
        "  · 考勤（Head Count / Working Hours / OT Hours）与配送投诉数无 WMS 数据源，",
        "    前者留空、后者记 0，需由 HR / 客服系统补充。",
        "",
        "数据来源：WMS",
        f"生成时间：{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}",
        "",
        "如有疑问请联系数据团队。",
    ])
    return "\n".join(lines)
