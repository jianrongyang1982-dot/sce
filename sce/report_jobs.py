# -*- coding: utf-8 -*-
"""
报表任务桥接层 -- 把 sce.order_inventory 的日报/周报接入 sce 的 schedule 调度。

设计要点:
  1) 延迟导入 sce.order_inventory.main, 使 sce 单独运行/打包时不强依赖
     openpyxl 等报表依赖 (报表任务真正要跑时才 import)。
  2) config 与 logging 只初始化一次, 避免每次任务重复 addHandler 导致日志重复输出。
  3) 任务异常向上抛, 由 run.py 的 run_task() 统一捕获, 不影响其他调度任务。
"""
import os
import sys

_APP_DIR = os.path.dirname(os.path.abspath(__file__))
_PROJECT_ROOT = os.path.dirname(_APP_DIR)
if _PROJECT_ROOT not in sys.path:
    sys.path.insert(0, _PROJECT_ROOT)

_initialized = False
_config = None


def _ensure_ready():
    """首次调用时加载报表配置并初始化日志 (幂等)。"""
    global _initialized, _config
    if _initialized:
        return _config
    from sce.logging_setup import setup_logging
    from sce.order_inventory import main as report_main
    _config = report_main.load_config()
    setup_logging(_config)  # 只执行一次, 防止 handler 叠加
    _initialized = True
    return _config


def run_daily(skip_email=False, base_date=None):
    """生成日报 (Excel, 可选发邮件)。"""
    from sce.order_inventory import main as report_main
    cfg = _ensure_ready()
    report_main.run_daily_job(cfg, skip_email=skip_email, base_date=base_date)


def run_weekly(skip_email=False, base_date=None):
    """生成周报 (独立 Excel + 独立邮件)。"""
    from sce.order_inventory import main as report_main
    cfg = _ensure_ready()
    report_main.run_weekly_job(cfg, skip_email=skip_email, base_date=base_date)


def available() -> bool:
    """报表子系统是否可用 (用于 --list 提示, 不触发数据库/邮件)。"""
    try:
        from sce.order_inventory import main as report_main  # noqa: F401
        return True
    except Exception:
        return False


# ----------------------------------------------------------------------------
# wh_operation (sce/wh_operation, 配置段仍叫 wms_daily) 桥接函数
#   与上面的日报/周报共用同一个 schedule 实例、同一份 sce/config.yml。
#   延迟导入: 不跑这两个任务时, 不会加载 openpyxl / wh_operation 子系统。
# ----------------------------------------------------------------------------
def _wms_settings():
    """读取唯一配置 sce/config.yml（含顶层 database/email 与 wms_daily 段）。"""
    from sce.wh_operation import settings as wms_settings
    return wms_settings.load_settings()


def run_wms_daily(skip_email=False, dry_run=False):
    """生成 6 页明细日报（独立 Excel，可选发邮件）。"""
    _ensure_ready()
    from sce.wh_operation import report_service
    if dry_run:
        from sce.wh_operation.sample_data import SAMPLE
    else:
        SAMPLE = None
    st = _wms_settings()
    return report_service.run_daily_report(
        st, dry_run=dry_run, send=not skip_email, sample=SAMPLE
    )


def run_wms_efficiency(skip_email=False, dry_run=False):
    """生成 4 页作业效率报表（MTD 区间，独立 Excel，可选发邮件）。"""
    _ensure_ready()
    from sce.wh_operation import efficiency_service
    if dry_run:
        from sce.wh_operation.sample_data import SAMPLE
    else:
        SAMPLE = None
    st = _wms_settings()
    return efficiency_service.run_efficiency_report(
        st, dry_run=dry_run, send=not skip_email, sample=SAMPLE
    )


def run_wms_check():
    """只读部署预检：库连通/登录/依赖表/时区/发信，不发送邮件。"""
    from sce.wh_operation.preflight import run_preflight
    report = run_preflight(_wms_settings())
    print(report.render())
    return report.ok


REPORT_TASKS = {
    "daily": ("Warehouse_Daily_Report", run_daily),
    "weekly": ("Warehouse_Weekly_Report", run_weekly),
    "wms_daily": ("WMS_Daily_Detail_Report", run_wms_daily),
    "wms_efficiency": ("WMS_Efficiency_Report", run_wms_efficiency),
}
