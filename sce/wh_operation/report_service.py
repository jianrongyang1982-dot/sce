"""日报主流程：装配 handler → 取数 → 渲染 → 落盘 → 发送 → 归档清理。"""
from __future__ import annotations

import logging
from typing import Sequence

from openpyxl import Workbook

from sce.wh_operation.common.context import RunContext, build_context
from sce.logging_setup import setup_logging
from sce.wh_operation.db import create_db_engine
from sce.wh_operation.excel import styles as st
from sce.wh_operation.excel.base_handler import TableHandler
from sce.wh_operation.excel.container_receiving_handler import ContainerReceivingHandler
from sce.wh_operation.excel.excel_writer import cleanup_old, save_workbook
from sce.wh_operation.excel.inv_item_not_in_pick_loc_handler import InvItemNotInPickLocHandler
from sce.wh_operation.excel.no_picking_location_handler import NoPickingLocationHandler
from sce.wh_operation.excel.picking_data_handler import PickingDataHandler
from sce.wh_operation.excel.po_no_picking_location_handler import PoNoPickingLocationHandler
from sce.wh_operation.excel.store_return_handler import StoreReturnHandler
from sce.wh_operation.mail.daily_body import build_daily_mail_body
from sce.wh_operation.mail.mailer import send_mail
from sce.wh_operation.settings import Settings, format_subject, load_settings

log = logging.getLogger(__name__)

REGISTRY: dict[str, type[TableHandler]] = {
    "container_receiving": ContainerReceivingHandler,
    "store_return": StoreReturnHandler,
    "picking_data": PickingDataHandler,
    "no_picking_location": NoPickingLocationHandler,
    "po_no_picking_location": PoNoPickingLocationHandler,
    "inv_item_not_in_pick_loc": InvItemNotInPickLocHandler,
}


def build_handlers(settings: Settings) -> list[tuple[str, TableHandler]]:
    out: list[tuple[str, TableHandler]] = []
    for sheet in settings.sheets:
        if not sheet.enabled:
            log.info("sheet disabled: %s", sheet.key)
            continue
        cls = REGISTRY.get(sheet.key)
        if cls is None:
            log.warning("unknown sheet key: %s", sheet.key)
            continue
        out.append((sheet.name, cls()))
    return out


def run_daily_report(settings: Settings | None = None, dry_run: bool = False,
                     send: bool = True, sample: dict[str, list[dict]] | None = None) -> str:
    settings = settings or load_settings()
    st.configure(settings.style.font_name, settings.style.font_size,
                 enabled=settings.style.enabled, zebra=settings.style.zebra,
                 highlights=settings.style.highlight_rules,
                 lang=settings.style.lang)
    setup_logging()

    ctx = build_context(settings.timezone, settings.report_date_mode, dry_run=dry_run)
    engine = None
    if not dry_run:
        engine = create_db_engine(settings.db)
        ctx.engine = engine

    wb = Workbook()
    wb.remove(wb.active)
    summary: dict[str, int] = {}
    notes: list[str] = []
    #: handler.key -> 该页原始行；邮件正文按仓库汇总时直接复用，不再重查库
    data_map: dict[str, list[dict]] = {}

    for name, handler in build_handlers(settings):
        try:
            rows = sample.get(handler.key, []) if dry_run else handler.fetch(ctx)
        except Exception as exc:                       # 单表失败不阻断整体
            log.exception("fetch failed: %s", handler.key)
            notes.append(f"{name}：取数失败（{exc.__class__.__name__}）")
            summary[name] = 0
            data_map[handler.key] = []
            continue
        handler.build(wb, rows, ctx)
        summary[name] = len(rows)
        data_map[handler.key] = list(rows)
        log.info("sheet built: %s rows=%d", name, len(rows))

    if not wb.sheetnames:
        raise RuntimeError("所有 Sheet 均未生成，终止本次任务")

    path = save_workbook(wb, settings.output_dir, ctx.biz_date)
    cleanup_old(settings.output_dir, settings.retain_days)

    if send and not dry_run:
        subject = format_subject(settings.mail.subject, ctx.date_str())
        html = build_daily_mail_body(data_map, ctx.biz_date, path.name, notes)
        send_mail(settings.mail, subject, html, [path])

    if engine is not None:
        engine.dispose()
    return str(path)
