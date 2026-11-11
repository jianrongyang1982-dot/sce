"""第二封邮件：作业效率报表（Receive / Putaway / Pick / Replenishment / Return / Scan + Delivery）。"""
from __future__ import annotations

import logging
from datetime import date, timedelta
from typing import Sequence

from openpyxl import Workbook

from sce.wh_operation.common.context import RunContext, build_context
from sce.wh_operation.db import create_db_engine
from sce.wh_operation.efficiency.base import EfficiencyHandler
from sce.wh_operation.efficiency.pick_efficiency_handler import PickEfficiencyHandler
from sce.wh_operation.efficiency.putaway_efficiency_handler import PutawayEfficiencyHandler
from sce.wh_operation.efficiency.receive_efficiency_handler import ReceiveEfficiencyHandler
from sce.wh_operation.efficiency.replenishment_efficiency_handler import ReplenishmentEfficiencyHandler
from sce.wh_operation.efficiency.return_putaway_efficiency_handler import ReturnPutawayEfficiencyHandler
from sce.wh_operation.efficiency.return_receive_efficiency_handler import ReturnReceiveEfficiencyHandler
from sce.wh_operation.efficiency.scan_efficiency_handler import ScanEfficiencyHandler
from sce.wh_operation.excel import styles as st
from sce.wh_operation.excel.base_handler import TableHandler
from sce.wh_operation.excel.delivery_data_handler import DeliveryDataHandler
from sce.wh_operation.excel.excel_writer import save_workbook
from sce.wh_operation.mail.efficiency_body import build_efficiency_mail_body
from sce.wh_operation.mail.mailer import send_mail
from sce.wh_operation.settings import Settings, format_subject, load_settings

log = logging.getLogger(__name__)

# 附件名前缀默认值（可在 sce/config.yml 的 wms_daily.efficiency.file_prefix 覆盖）。
# 2026-11-10 起由 "Work Efficiency Report" 改为 "WH_Efficiency_Report"（去掉空格，便于脚本处理）；
# 旧前缀的清理规则见 sce/wh_operation/excel/excel_writer.py 的 KNOWN_PREFIXES。
DEFAULT_PREFIX = "WH_Efficiency_Report"

# 「货主 × 日期」聚合页（EfficiencyHandler）：列结构与渲染完全一致，仅数据源不同
HANDLERS: list[type[EfficiencyHandler]] = [
    ReceiveEfficiencyHandler,
    PutawayEfficiencyHandler,
    PickEfficiencyHandler,
    ReplenishmentEfficiencyHandler,
    ReturnReceiveEfficiencyHandler,     # 退货收货（umchecksum）
    ReturnPutawayEfficiencyHandler,     # 退货上架（uminstock）
    ScanEfficiencyHandler,              # 扫描打包（omscanpack）
]

# 明细类页（TableHandler）：标题 → 口径说明 → 表头 → 数据 → 合计，追加在同一工作簿末尾
TABLE_HANDLERS: list[type[TableHandler]] = [
    DeliveryDataHandler,                # 配送数据（派车单 × 车牌）
]


def resolve_period(settings: Settings, ctx: RunContext) -> tuple[date, date]:
    """效率报表统计区间，由 config.yml 的 wms_daily.efficiency 段决定。

    当前默认 ``LAST_N_DAYS`` + ``last_n_days=30``：滚动一个月、含当天，
    即 ``biz_date - 29 ~ biz_date``，含首尾共 30 天（如 2026-11-04 → 2026-10-06 ~ 2026-11-04）。

    - ``MTD``        本月 1 号 ~ biz_date（月初只有几天，不是「一个月」）
    - ``LAST_N_DAYS`` biz_date - (N-1) ~ biz_date，含首尾共 N 天
    - ``CUSTOM``     尚未配置起止日期，告警后回退 MTD

    所有分支的 end 都是 ``ctx.biz_date``；效率页 SQL 均为
    ``date(...) >= :startDate AND date(...) <= :endDate``（含边界），
    所以当天数据一定会被统计进去。

    注意：**配送数据（Delivery Data）页不跟随本区间**，它固定取最近
    ``efficiency.delivery_days`` 天（默认 30，见 :func:`resolve_delivery_period`）。
    """
    mode = settings.efficiency.date_range.upper()
    if mode == "LAST_N_DAYS":
        return ctx.biz_date - timedelta(days=settings.efficiency.last_n_days - 1), ctx.biz_date
    if mode == "CUSTOM":
        log.warning("date_range=CUSTOM 未配置起止日期，回退为 MTD")
    return ctx.biz_date.replace(day=1), ctx.biz_date


def resolve_delivery_period(settings: Settings, ctx: RunContext) -> tuple[date, date]:
    """配送数据页的统计区间：**固定**最近 ``delivery_days`` 天（含当天）。

    与 :func:`resolve_period` 解耦：无论效率页用 MTD 还是滚动 N 天，
    配送页始终是「biz_date - (N-1) ~ biz_date」，默认 30 天。
    例：biz_date = 2026-11-11、N = 30 → 2026-10-13 ~ 2026-11-11。
    """
    days = max(int(settings.efficiency.delivery_days or 30), 1)
    return ctx.biz_date - timedelta(days=days - 1), ctx.biz_date


def run_efficiency_report(settings: Settings | None = None, dry_run: bool = False,
                          send: bool = True, sample: dict[str, list[dict]] | None = None) -> str:
    settings = settings or load_settings()
    st.configure(settings.style.font_name, settings.style.font_size,
                 enabled=settings.style.enabled, zebra=settings.style.zebra,
                 highlights=settings.style.highlight_rules,
                 lang=settings.style.lang)

    ctx = build_context(settings.timezone, settings.report_date_mode, dry_run=dry_run)
    engine = None
    if not dry_run:
        engine = create_db_engine(settings.db)
        ctx.engine = engine

    start, end = resolve_period(settings, ctx)
    d_start, d_end = resolve_delivery_period(settings, ctx)

    wb = Workbook()
    wb.remove(wb.active)
    summary: dict[str, int] = {}
    notes: list[str] = []
    # 邮件正文用：{页 key: 行}，与写入 Excel 的行同源（效率页已归一为统一键名）
    body_rows: dict[str, list[dict]] = {}

    for cls in HANDLERS:
        handler = cls()
        handler.rate_threshold = settings.efficiency.low_rate_threshold
        if not handler.available:
            # 已知缺口而非故障：用 INFO，避免在窗口/日志里看起来像报错
            reason = handler.unavailable_reason or "数据源未就绪"
            log.info("跳过 %s：%s", handler.sheet_name, reason)
            notes.append(f"{handler.sheet_name}：暂未生成（{reason}）")
            continue
        try:
            rows = sample.get(handler.key, []) if dry_run else handler.fetch(ctx, start, end)
        except NotImplementedError as exc:
            log.warning("skip sheet %s: %s", handler.sheet_name, exc)
            notes.append(f"{handler.sheet_name}：暂未生成（{exc}）")
            continue
        except Exception as exc:
            log.exception("fetch failed: %s", handler.key)
            notes.append(f"{handler.sheet_name}：取数失败（{exc.__class__.__name__}）")
            continue
        handler.build(wb, rows, ctx, start, end)
        body_rows[handler.key] = handler.normalize(rows)
        summary[handler.sheet_name] = len(rows)
        log.info("efficiency sheet built: %s rows=%d", handler.sheet_name, len(rows))

    # 明细类页（TableHandler）：追加在聚合页之后，共用同一工作簿；
    # 配送页用独立窗口（最近 delivery_days 天），不跟随效率页的 date_range
    for tcls in TABLE_HANDLERS:
        thandler = tcls(d_start, d_end)
        try:
            trows = sample.get(thandler.key, []) if dry_run else thandler.fetch(ctx)
        except Exception as exc:
            log.exception("fetch failed: %s", thandler.key)
            notes.append(f"{thandler.sheet_name_en or thandler.sheet_name}：取数失败（{exc.__class__.__name__}）")
            continue
        thandler.build(wb, trows, ctx)
        body_rows[thandler.key] = list(trows)
        name = thandler.sheet_name_en or thandler.sheet_name
        summary[name] = len(trows)
        log.info("detail sheet built: %s rows=%d", name, len(trows))

    if not wb.sheetnames:
        raise RuntimeError("效率报表所有 Sheet 均未生成，终止本次任务")
    if notes:
        # 邮件正文改为数据型（四节今日数据）后不再列「跳过/失败」清单，
        # 但这些信息必须留在日志里，否则缺页会静默通过。
        log.warning("效率报表有 %d 项未生成：%s", len(notes), "；".join(notes))

    path = save_workbook(wb, settings.output_dir, ctx.biz_date,
                         prefix=settings.efficiency.file_prefix or DEFAULT_PREFIX)
    log.info("efficiency workbook: %s | 效率页 %s ~ %s | 配送页 %s ~ %s | 各页行数 %s",
             path, start, end, d_start, d_end, summary)

    if send and not dry_run:
        period = f"{start:%Y-%m-%d} ~ {end:%Y-%m-%d}"
        d_period = f"{d_start:%Y-%m-%d} ~ {d_end:%Y-%m-%d}"
        cfg = settings.efficiency.mail or settings.mail
        subject = format_subject(cfg.subject or "[WH Efficiency Report] {date}",
                                 ctx.date_str(), period)
        html = build_efficiency_mail_body(body_rows, ctx.biz_date,
                                          period=period, delivery_period=d_period)
        send_mail(cfg, subject, html, [path])

    if engine is not None:
        engine.dispose()
    return str(path)
