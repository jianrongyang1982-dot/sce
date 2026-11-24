"""
仓库运营日报/周报服务 — 报表任务模块 / 手动调试 CLI
(已合并进 sce 单一包, 模块路径为 sce.order_inventory)

调度已统一: 常驻调度由项目根目录 main.py -> sce.run (schedule 库) 负责,
本文件不再启动独立的常驻调度进程, 仅保留手动/调试用途。

全项目唯一配置 sce/config.yml (打包后为 exe 同级 config.yml), 由 sce.config
共享加载器统一读取。
  - 代码资源 (sql/ 等) 仍以 BASE_DIR 为基准: 开发 sce/order_inventory/,
    打包后 exe 同级 (build_exe.py 会把 config.yml 与 sql/ 复制过去)
  - 产物 (日志 + 全部报表 xlsx) 统一写 sce.paths.artifacts_dir():
    开发 sce/output/, 打包后 exe 同级 output/, 与 wh_operation 报表同目录
因此从任意工作目录启动都能正确定位资源, 不会污染项目根目录。
凭据: config.yml 只写 ${...} 占位符; 数据库口令与 SMTP 应用密码由本机 .env
(项目根 / exe 同级) 或同名系统环境变量注入; 切回 gmail_api 时用
sce/output/gmail_*.json 的 OAuth2 凭据。以上文件均不入库。

统一入口 (推荐):
  python main.py                     # 常驻, 同时调度 13 个同步服务 + 日报 + 周报
  python main.py --report daily      # 手动生成日报
  python main.py --report weekly     # 手动生成周报

手动调试 (本模块):
  python -m sce.order_inventory.main --help
  python -m sce.order_inventory.main --run-now --no-email
  python -m sce.order_inventory.main --test-db
"""
import argparse
import logging
import os
import sys
import time
from datetime import datetime, timedelta
from typing import Dict, List, Optional, Union

_HERE = os.path.dirname(os.path.abspath(__file__))
# 路径基准: 与 sce/engine.py 保持同一套规则
#   - 开发模式: 本文件所在目录 (sce/order_inventory/)
#   - 打包模式: exe 同级目录 (config.yml / sql/ 由 build_exe.py 复制到 dist/)
if getattr(sys, "frozen", False):
    BASE_DIR = os.path.dirname(os.path.abspath(sys.executable))
else:
    BASE_DIR = _HERE
PROJECT_ROOT = os.path.dirname(os.path.dirname(_HERE))
for _p in (PROJECT_ROOT, BASE_DIR):
    if _p not in sys.path:
        sys.path.insert(0, _p)


def _abs(path: str) -> str:
    """相对路径 -> 以 BASE_DIR 为基准的绝对路径 (统一走 sce.paths.abs_path)。"""
    return app_paths.abs_path(path, BASE_DIR)


from sce import config as app_config
from sce import paths as app_paths
from sce.logging_setup import setup_logging
from sce.order_inventory.db_client import DBClient
from sce.order_inventory.mail_body import build_daily_mail_body
from sce.order_inventory.mail_sender import MailSender
from sce.order_inventory.query_builder import QueryBuilder
from sce.order_inventory.report_generator import ReportGenerator
from sce.order_inventory.weekly_mail import build_weekly_mail_body

# 注意: 不再顶层导入任何调度器 (原 src/scheduler.py 基于 APScheduler, 已删除)。
# 常驻调度已统一到 sce.run 的 schedule 库, 仅 sce 依赖即可启动同步服务;
# 报表依赖 (openpyxl 等) 只在真正执行报表任务时才被导入。


def load_config(config_path: str = None) -> dict:
    """
    加载全项目唯一配置 -- 转发到 sce.config 共享加载器。

    默认路径 (不传 --config 时):
      开发模式  : sce/config.yml
      打包模式  : exe 同级目录的 config.yml
    显式传相对路径时按 BASE_DIR 解析; report/weekly.output_dir 与 logging.file
    等产物路径由 sce.config 统一解析到 sce.paths.artifacts_dir(), 不会散落到启动目录。
    config.yml 只写 ${...} 占位符, 由 sce.config 先加载 .env 再完成注入。
    """
    return app_config.load_config(
        config_path=config_path,
        base_dir=BASE_DIR,
        resolve_paths=True,
    )


def _email_ready(email_cfg: dict) -> bool:
    """是否具备发信条件。

    Gmail API 通道不需要 smtp_host（凭据在 email.gmail.*），只要求有收件人；
    provider=smtp 回退时仍沿用原来的 smtp_host 判断，行为不变。
    """
    cfg = email_cfg or {}
    if not cfg.get("to"):
        return False
    if str(cfg.get("provider") or "").strip().lower() == "gmail_api":
        return True
    return bool(cfg.get("smtp_host"))


def execute_sheet_sql(
    db: DBClient,
    query_builder: QueryBuilder,
    sheet_config: dict,
    sql_dir: str,
) -> Optional[Dict]:
    """
    执行单个 Sheet 的 SQL 查询

    Args:
        db: 数据库客户端
        query_builder: SQL 构建器
        sheet_config: Sheet 配置
        sql_dir: SQL 文件目录

    Returns:
        查询结果字典，或 None（静态 Sheet）
    """
    sheet_name = sheet_config.get("name", "")
    sql_file = sheet_config.get("sql_file")
    sheet_type = sheet_config.get("type", "")

    # 静态 Sheet 无需 SQL
    if sheet_type == "static_guide" or not sql_file:
        return None

    sql_path = os.path.join(sql_dir, sql_file)
    if not os.path.exists(sql_path):
        logging.warning(f"SQL file not found for sheet '{sheet_name}': {sql_path}")
        return None

    try:
        queries = query_builder.parse_sql_file(sql_path)
        if not queries:
            logging.warning(f"No queries found in {sql_path}")
            return None

        results = {}
        for query_name, sql in queries.items():
            logging.info(f"Executing [{sheet_name}] query '{query_name}' ...")
            try:
                rows = db.execute(sql)
                results[query_name] = rows
                logging.info(f"  -> {len(rows)} rows")
            except Exception as e:
                logging.error(f"  -> FAILED: {e}")
                results[query_name] = []

        return results

    except Exception as e:
        logging.error(f"Failed to execute SQL for sheet '{sheet_name}': {e}")
        return None


# Sheet 名称到 data_map key 的映射（与 report_generator.py 中的方法名对应）
_SHEET_KEY_MAP = {
    "汇总总览 Overview": "overview",
    "2 收货 Receiving": "container",
    "3 零售发货 Retail": "retail",
    "4 批发客户发货 Wholesale": "wholesale",
    "5 领用部门 Requisition": "requisition",
    "6 退货(门店) Store Return": "returns_store",
    "7 退货(批发) Wholesale Return": "returns_wholesale",
    "8 退货(部门) Requisition Return": "returns_dept",
    "9 库存 Inventory": "inventory",
    "10 呆滞库存 Slow-moving": "slow_moving",
    "12 配送差异 Delivery Discrepancy": "delivery_variance",
    "13 配送差异率 Delivery Discrepancy Rate": "delivery_diff_rate",
    "14 配送满足率 Fill Rate": "fill_rate",
    "15 配送满足率分析 Fill Rate Analysis": "fill_rate_analysis",
    "16 品牌配送满足率分析 Brand Fill Rate Analysis": "brand_fill_rate",
    "17 每周作业监控 Weekly Operations": "weekly_ops",
    "1 集装箱跟踪 Container Tracking": "container_tracking",
}


def _get_sheet_key(name: str) -> str:
    """将 Sheet 名称映射为 report_generator 使用的 key"""
    return _SHEET_KEY_MAP.get(name, name.lower().replace(" ", "_").replace("(", "").replace(")", ""))


# 周报页在 config.sheets 中的 type 标识
_WEEKLY_SHEET_TYPE = "weekly_ops"

# 周报工作簿页 2~5 的附加页（与日报同源 SQL，2026-11-18 新增）：
# 名称必须与 config.sheets 里的 name 完全一致，按此顺序出页。
_WEEKLY_EXTRA_SHEETS = (
    "9 库存 Inventory",
    "10 呆滞库存 Slow-moving",
    "13 配送差异率 Delivery Discrepancy Rate",
    "16 品牌配送满足率分析 Brand Fill Rate Analysis",
)


def _find_weekly_sheet(sheets_config: list) -> Optional[dict]:
    """在 config.sheets 里找出周报页（type = weekly_ops）"""
    for s in sheets_config or []:
        if s.get("type") == _WEEKLY_SHEET_TYPE:
            return s
    return None


def _find_sheet_by_name(sheets_config: list, name: str) -> Optional[dict]:
    """按 config.sheets 的 name 精确查找一页"""
    for s in sheets_config or []:
        if str(s.get("name") or "").strip() == name:
            return s
    return None


def run_weekly_job(config: dict, skip_email: bool = False, base_date=None):
    """
    执行周报任务 — 只跑 weekly_ops 这一页，产出**独立**的周报 Excel 并单独发一封邮件。

    与日报完全独立：不生成日报工作簿，也不需要日报任何数据。
    """
    logger = logging.getLogger(__name__)
    logger.info("=" * 60)
    logger.info("Weekly report job started")

    start_time = time.time()

    try:
        # 1. 数据库
        db = DBClient(config["database"])
        if not db.health_check():
            raise ConnectionError("Database health check failed")

        # 2. 查询构建器（周区间由基准日推算，与日报同口径）
        report_config = config.get("report", {}) or {}
        weekly_config = config.get("weekly", {}) or {}
        today_scope = report_config.get("today_scope", "current")
        app_tz = config.get("timezone") or config.get("schedule", {}).get("timezone", "Asia/Muscat")
        query_builder = QueryBuilder(today_scope=today_scope, base_date=base_date, tz_name=app_tz)
        date_params = query_builder.get_date_params()
        logger.info(
            f"Business timezone: {app_tz} | Weekly range: "
            f"{date_params['WEEKLY_START']} ~ {date_params['WEEKLY_END']}"
        )

        report_date_str = date_params["TODAY_DATE"]
        report_date_obj = datetime.strptime(report_date_str, "%Y-%m-%d").date()
        # 周报区间只从 WEEKLY_* 取：SQL 过滤、Excel 标题、邮件主题/正文三处同源，
        # 避免出现「标题写 11-02~11-08、数据却是 11-09~11-15」这类错位。
        week_start = datetime.strptime(date_params["WEEKLY_START"], "%Y-%m-%d").date()
        week_end = datetime.strptime(date_params["WEEKLY_END"], "%Y-%m-%d").date()

        # 3. 执行 SQL：周报页 + 4 个附加分析页（库存 / 呆滞 / 配送差异率 / 品牌满足率）
        sql_dir = _abs("sql")
        sheet_cfg = _find_weekly_sheet(config.get("sheets", []))
        if not sheet_cfg:
            raise RuntimeError("config.sheets 中找不到 type=weekly_ops 的页，无法生成周报")
        data = execute_sheet_sql(db, query_builder, sheet_cfg, sql_dir)
        if data is None:
            raise RuntimeError("周报 SQL 未取到数据（检查 sql/ 下的周报文件是否存在）")
        sheet_data_map = {_get_sheet_key(sheet_cfg.get("name", "")): data}

        # 附加页与日报同源 SQL（页 2~5）。这几页的时间窗各自独立（库存=当前时点、
        # 差异率/满足率=近 12 个自然月），不吃 WEEKLY_* 区间，所以直接复用日报的
        # sheet 配置执行即可。任一页取数失败只跳过该页（值为 None → 页面出「暂无数据」
        # 占位），不能让整份周报挂掉。
        for extra_name in _WEEKLY_EXTRA_SHEETS:
            extra_cfg = _find_sheet_by_name(config.get("sheets", []), extra_name)
            if not extra_cfg:
                logger.warning(f"周报附加页配置缺失，已跳过: {extra_name}")
                continue
            extra_data = execute_sheet_sql(db, query_builder, extra_cfg, sql_dir)
            if extra_data is None:
                logger.warning(f"周报附加页取数失败，已跳过: {extra_name}")
                continue
            sheet_data_map[_get_sheet_key(extra_cfg.get("name", ""))] = extra_data

        # 4. 生成独立周报 Excel
        output_dir = (weekly_config.get("output_dir")
                      or report_config.get("output_dir")
                      or str(app_paths.artifacts_dir()))
        generator = ReportGenerator(output_dir=output_dir, config=report_config)
        excel_path = generator.generate_weekly_report(
            sheet_data_map=sheet_data_map,
            report_date=report_date_obj,
            filename_template=weekly_config.get("filename_template"),
            week_range=(week_start, week_end),
        )
        logger.info(f"Weekly Excel generated: {excel_path}")

        # 5. 发送周报邮件（独立主题 + 独立正文 + 独立收件人，可覆盖）
        email_config = dict(config.get("email", {}) or {})
        to_list = weekly_config.get("to") or email_config.get("to")
        # 用 or 而不是 dict.get(default)：weekly.cc 在配置里是显式的空列表，
        # get() 会返回 []，导致顶层 email.cc 永远不生效（周报没有抄送）。
        cc_list = weekly_config.get("cc") or email_config.get("cc", [])

        if skip_email:
            logger.info("Skip email (--no-email). Weekly Excel path: %s", excel_path)
        elif _email_ready({**email_config, "to": to_list}):
            sender = MailSender(email_config)
            ok = sender.send_report(
                attachment_path=excel_path,
                report_date=f"{week_start:%Y-%m-%d} ~ {week_end:%Y-%m-%d}",
                to_override=to_list,
                cc_override=cc_list,
                subject_template=weekly_config.get(
                    "subject_template", "[Weekly WH Operations Report] {date}"
                ),
                # 周报正文 2026-11-12 起改为 HTML（英文 3 节 + 按仓库汇总小表），
                # body_is_html=True 时 mail_sender 会自动附一份由 HTML 反推的纯文本
                body_override=build_weekly_mail_body(data, week_start, week_end),
                body_is_html=True,
            )
            if ok:
                logger.info("Weekly email sent successfully")
            else:
                logger.error("Weekly email sending failed")
        else:
            logger.warning("Email not configured, skipping weekly email")

        # 6. 清理旧周报文件（只删周报，不碰日报）
        retention_days = int(weekly_config.get("retention_days", 30))
        if retention_days > 0:
            cleanup_old_files(output_dir, retention_days,
                              prefix=("Weekly_WH_Ops_Report", "Warehouse_Operations_Weekly_"))

        db.close()

        logger.info(f"Weekly job finished in {time.time() - start_time:.2f}s")
        logger.info("=" * 60)

    except Exception as e:
        logger.exception(f"Weekly job failed: {e}")
        raise



def run_daily_job(config: dict, skip_email: bool = False, base_date=None):
    """执行日报任务"""
    logger = logging.getLogger(__name__)
    logger.info("=" * 60)
    logger.info("Daily report job started")

    start_time = time.time()

    try:
        # 1. 初始化数据库连接
        db_config = config["database"]
        db = DBClient(db_config)
        if not db.health_check():
            raise ConnectionError("Database health check failed")

        # 2. 初始化查询构建器
        report_config = config.get("report", {})
        weekly_config = config.get("weekly", {}) or {}
        today_scope = report_config.get("today_scope", "current")
        # 业务时区：优先顶层 timezone，其次 schedule.timezone
        app_tz = config.get("timezone") or config.get("schedule", {}).get("timezone", "Asia/Muscat")
        query_builder = QueryBuilder(today_scope=today_scope, base_date=base_date, tz_name=app_tz)
        date_params = query_builder.get_date_params()
        logger.info(f"Business timezone: {app_tz} | Date params: {date_params}")

        # 报表基准日：与「今日」口径保持一致
        #   today_scope = current   -> 当天（20:00 定时任务）
        #   today_scope = yesterday -> T-1（凌晨定时任务）
        # 文件名、Sheet 标题、邮件主题均使用该日期，避免口径与标题不一致
        report_date_str = date_params["TODAY_DATE"]
        report_date_obj = datetime.strptime(report_date_str, "%Y-%m-%d").date()

        # 3. 执行各 Sheet SQL
        sql_dir = _abs("sql")
        sheets_config = config.get("sheets", [])
        # 周报已独立成单独文件/单独邮件，日报里是否还留一份由配置决定（默认保留）
        include_weekly = weekly_config.get("include_in_daily", True)
        sheet_data_map = {}

        for sheet_cfg in sheets_config:
            if not include_weekly and sheet_cfg.get("type") == _WEEKLY_SHEET_TYPE:
                logger.info("Skip weekly sheet in daily workbook (weekly.include_in_daily = false)")
                continue
            name = sheet_cfg.get("name", "")
            data = execute_sheet_sql(db, query_builder, sheet_cfg, sql_dir)
            if data is not None:
                key = _get_sheet_key(name)
                sheet_data_map[key] = data

        # 4. 生成 Excel
        output_dir = report_config.get("output_dir") or str(app_paths.artifacts_dir())
        generator = ReportGenerator(output_dir=output_dir, config=report_config)
        excel_path = generator.generate_full_report(
            sheet_data_map=sheet_data_map,
            report_date=report_date_obj,
        )
        logger.info(f"Excel generated: {excel_path}")

        # 5. 发送邮件
        #    正文为 5 节 HTML 数据表（Container / Outbound / Fulfillment /
        #    Discrepancy / Inventory），全部取自本轮 sheet_data_map，
        #    与附件同源同口径，不重查数据库。
        email_config = config.get("email", {})
        if skip_email:
            logger.info("Skip email (--no-email). Excel path: %s", excel_path)
        elif _email_ready(email_config):
            sender = MailSender(email_config)
            body_html = build_daily_mail_body(
                sheet_data_map,
                report_date_obj,
                os.path.basename(excel_path),
            )
            success = sender.send_report(
                attachment_path=excel_path,
                report_date=report_date_str,
                body_override=body_html,
                body_is_html=True,
            )
            if success:
                logger.info("Email sent successfully")
            else:
                logger.error("Email sending failed")
        else:
            logger.warning("Email not configured, skipping send")

        # 6. 清理旧文件（只删日报，周报由周报任务自己按自己的保留期清理）
        retention_days = report_config.get("retention_days", 7)
        if retention_days > 0:
            cleanup_old_files(output_dir, retention_days,
                              prefix=("Logistics_Orders_Inventory_Report", "Warehouse_Operations_Daily_"))

        # 7. 关闭数据库
        db.close()

        elapsed = time.time() - start_time
        logger.info(f"Job finished in {elapsed:.2f}s")
        logger.info("=" * 60)

    except Exception as e:
        logger.exception(f"Job failed: {e}")
        raise


def cleanup_old_files(directory: str, days: int, prefix: Optional[Union[str, tuple]] = None):
    """
    清理超过保留天数的旧文件

    Args:
        directory: 目录
        days: 保留天数
        prefix: 只清理文件名以此开头的文件；可传 str，也可传 tuple（如同时匹配
                新前缀 "Weekly_WH_Ops_Report" 与历史前缀 "Warehouse_Operations_Weekly_"）。
                日报与周报共用一个输出目录时必须传，否则会互相删掉对方的文件。
    """
    if not os.path.exists(directory):
        return

    cutoff = datetime.now() - timedelta(days=days)
    count = 0
    for filename in os.listdir(directory):
        if prefix and not filename.startswith(prefix):
            continue
        filepath = os.path.join(directory, filename)
        if os.path.isfile(filepath):
            mtime = datetime.fromtimestamp(os.path.getmtime(filepath))
            if mtime < cutoff:
                try:
                    os.remove(filepath)
                    count += 1
                except Exception as e:
                    logging.warning(f"Failed to remove old file {filepath}: {e}")

    if count > 0:
        logging.info(f"Cleaned up {count} old files (>{days} days, prefix={prefix or '*'})")


def main():
    parser = argparse.ArgumentParser(description="Warehouse Daily / Weekly Report Service")
    parser.add_argument(
        "--config", "-c",
        default=None,
        help="Path to the single config file "
             "(default: sce/config.yml; frozen: config.yml next to main.exe)",
    )
    parser.add_argument(
        "--run-now", "-r",
        action="store_true",
        help="Run the job immediately and exit (do not start scheduler)",
    )
    parser.add_argument(
        "--weekly", "-w",
        action="store_true",
        help="Run the WEEKLY report job (separate Excel + separate email) instead of the daily one",
    )
    parser.add_argument(
        "--base-date", "-d",
        default=None,
        help="报表基准日 YYYY-MM-DD（默认取业务时区的今天）。用于补生成历史日期；"
             "周报的周区间由它推算（上周一~上周日）",
    )
    parser.add_argument(
        "--test-email", "-t",
        action="store_true",
        help="Test email channel only (Gmail OAuth2 credentials / SMTP connection)",
    )
    parser.add_argument(
        "--test-db",
        action="store_true",
        help="Test database connection only",
    )
    parser.add_argument(
        "--no-email",
        action="store_true",
        help="Generate Excel only, do not send email (use with --run-now)",
    )
    args = parser.parse_args()

    # 加载唯一配置 (不传 --config 时由 sce.config 定位默认路径)
    config = load_config(args.config)
    cfg_display = args.config or app_config.default_config_path()

    # 设置日志
    setup_logging(config)
    logger = logging.getLogger(__name__)
    logger.info(f"Config loaded from {cfg_display}")
    # 占位符未解析说明 .env 缺失或变量名写错; 只告警, 具体功能会在使用时报错
    missing_vars = app_config.unresolved_vars()
    if missing_vars:
        logger.warning("以下占位符未被替换(请检查 .env / 系统环境变量): %s",
                       ", ".join(sorted(missing_vars)))

    # 基准日（可选）
    base_date = None
    if args.base_date:
        try:
            base_date = datetime.strptime(args.base_date, "%Y-%m-%d").date()
        except ValueError:
            logger.error(f"Invalid --base-date: {args.base_date} (expected YYYY-MM-DD)")
            sys.exit(2)
        logger.info(f"Base date overridden: {base_date}")

    # 测试模式
    if args.test_db:
        db = DBClient(config["database"])
        if db.health_check():
            print("Database connection: OK")
        else:
            print("Database connection: FAILED")
            sys.exit(1)
        db.close()
        return

    if args.test_email:
        email_config = config.get("email", {})
        sender = MailSender(email_config)
        if sender.test_connection():
            print("Email channel check: OK")
        else:
            print("Email channel check: FAILED (详见 report.log)")
            sys.exit(1)
        return

    # 立即执行模式
    if args.run_now:
        if args.weekly:
            run_weekly_job(config, skip_email=args.no_email, base_date=base_date)
        else:
            run_daily_job(config, skip_email=args.no_email, base_date=base_date)
        return

    # ------------------------------------------------------------------
    # 常驻调度已统一到项目根 main.py -> sce.run (schedule 库)。
    # 本模块不再启动独立的调度进程 (原基于 APScheduler 的 scheduler.py 已删除),
    # 避免出现两个调度器各自跑一套任务。
    # 日报/周报时间请在 sce/run.py 的 SCHEDULE_CONFIG 中配置。
    # ------------------------------------------------------------------
    schedule_config = config.get("schedule", {})
    weekly_config = config.get("weekly", {}) or {}
    logger.info("常驻调度已统一, 本模块不再启动独立调度进程。")
    print()
    print("=" * 70)
    print("常驻调度已统一到项目根目录 main.py (sce.run / schedule 库)。")
    print()
    print("  启动统一入口:  python main.py")
    print("  手动生成日报:  python main.py --report daily")
    print("  手动生成周报:  python main.py --report weekly")
    print("  本模块立即跑:  python -m sce.order_inventory.main --run-now --no-email")
    print()
    print("日报/周报时间请在 sce/run.py 的 SCHEDULE_CONFIG 里配置")
    print(f"  (参考 config.yml: 日报 cron='{schedule_config.get('cron', '0 20 * * *')}', "
          f"周报 cron='{weekly_config.get('cron', '0 9 * * 1')}')")
    print("=" * 70)


if __name__ == "__main__":
    main()
