# -*- coding: utf-8 -*-
"""全项目统一日志出口：主日志 report.log + SQL 错误专用日志 sql_error.log。

两个文件都落在全项目唯一产物目录 sce.paths.artifacts_dir()，与报表 xlsx 同目录：
  - 开发模式: sce/output/report.log、sce/output/sql_error.log
  - 打包模式: exe 同级目录 output/ 下同名两文件
主日志由所有模块共用同一个 RotatingFileHandler；sql_error.log 使用独立 handler
与独立轮转，propagate=False，绝不回流到 report.log 或控制台。
配置仍来自唯一 sce/config.yml 的 logging 段, 不新增任何配置项。

调用方 (已收敛为直接 import 本模块, 不再经过转发薄壳):
  - sce.run / sce.report_jobs / sce.order_inventory.main / sce.wh_operation.cli
    / sce.wh_operation.report_service 调用 setup_logging(),
    走 root logger (文件 + 控制台)。
  - sce.engine.write_log() 调用 write_line(), 走 file-only logger,
    保持原「只写文件、不打印」的行为, 且复用同一个 handler 避免轮转冲突。
  - sce.wh_operation.db._write_sql_error_log() 调用 write_sql_error_line(),
    只写 sql_error.log：执行失败的完整 SQL + 真实报错。
  - 时区与路径基准分别复用 sce.timezone / sce.paths, 本模块不再自行实现。

幂等: 重复调用不会叠加 handler, 也不会产生重复日志行。
"""
from __future__ import annotations

import logging
import logging.handlers
import sys
from datetime import datetime
from pathlib import Path

from sce import config as app_config
from sce import paths as app_paths
from sce import timezone as app_timezone

_DEFAULT_FILE = "report.log"
SQL_ERROR_FILE = "sql_error.log"
_DEFAULT_FORMAT = "%(asctime)s [%(levelname)s] %(message)s"
FILE_LOGGER_NAME = "sce.file"
SQL_ERROR_LOGGER_NAME = "sce.sql_error"

_initialized = False
_file_handler: logging.Handler | None = None
_sql_error_handler: logging.Handler | None = None


def base_dir() -> Path:
    """兼容查询入口: 返回全项目唯一产物目录 sce.paths.artifacts_dir()。

    开发 = sce/output/, 打包 = exe 同级 output/；日志与所有报表 xlsx 同目录。
    保留此函数名供既有调用与排障脚本使用。
    """
    return app_paths.artifacts_dir()


def resolve_log_file(cfg: dict | None = None) -> Path:
    """把 config.yml 的 logging.file 解析到统一产物目录（绝对路径原样保留）。"""
    lc = (cfg or {}).get("logging") or {}
    return app_paths.artifacts_path(lc.get("file") or _DEFAULT_FILE)


def log_file_path(cfg: dict | None = None) -> Path:
    """对外查询: 当前主日志文件路径 (供运维/排障核对)。"""
    return resolve_log_file(cfg)


def resolve_sql_error_log_file() -> Path:
    """SQL 错误专用日志固定为产物目录下的 sql_error.log。"""
    return app_paths.artifacts_path(SQL_ERROR_FILE)


def sql_error_log_path() -> Path:
    """对外查询: SQL 错误日志路径 (供运维/排障核对)。"""
    return resolve_sql_error_log_file()


def _install_log_timezone(tz_name: str) -> None:
    """日志时间戳按业务时区输出 (默认 Asia/Muscat = GMT+4)。

    时区解析统一走 sce.timezone.resolve_tzinfo()（含 3.8 backports 兼容与
    GMT+4 固定偏移回退）；仍无法解析时静默保留机器本地时间，
    不让日志配置成为启动阻塞点。
    """
    tz = app_timezone.resolve_tzinfo(tz_name)
    if tz is None:
        return

    def _converter(secs, _tz=tz):
        return datetime.fromtimestamp(secs, _tz).timetuple()

    logging.Formatter.converter = staticmethod(_converter)


def setup_logging(config: dict | None = None) -> logging.Logger:
    """幂等初始化 root logger 并返回它。

    config 可由调用方传入 (order_inventory.main 已加载好的配置), 不传则
    由 sce.config 读取唯一配置。
    """
    global _initialized, _file_handler, _sql_error_handler
    if (_initialized and _file_handler is not None
            and _sql_error_handler is not None):
        return logging.getLogger()

    cfg = config if config is not None else app_config.load_config(resolve_paths=False)
    lc = cfg.get("logging") or {}
    level = getattr(logging, str(lc.get("level", "INFO")).upper(), logging.INFO)
    fmt = logging.Formatter(lc.get("format") or _DEFAULT_FORMAT)
    log_file = resolve_log_file(cfg)
    log_file.parent.mkdir(parents=True, exist_ok=True)

    _install_log_timezone(cfg.get("timezone", "Asia/Muscat"))

    fh = logging.handlers.RotatingFileHandler(
        str(log_file),
        maxBytes=int(lc.get("max_bytes", 10485760)),
        backupCount=int(lc.get("backup_count", 7)),
        encoding="utf-8",
    )
    fh.setFormatter(fmt)
    fh._sce_unified = True  # type: ignore[attr-defined]

    console = logging.StreamHandler(
        stream=sys.stdout if sys.stdout is not None else sys.stderr
    )
    console.setFormatter(fmt)
    console._sce_unified = True  # type: ignore[attr-defined]

    root = logging.getLogger()
    root.setLevel(level)
    # 只移除本模块装过的 handler, 不动第三方/宿主程序配置的 handler
    for h in list(root.handlers):
        if getattr(h, "_sce_unified", False):
            root.removeHandler(h)
    root.addHandler(fh)
    root.addHandler(console)

    # file-only logger 复用同一个文件 handler: 记录只经过一次, 不会重复,
    # 且由同一个 RotatingFileHandler 负责轮转, 不存在两个进程/句柄互相覆盖。
    fl = logging.getLogger(FILE_LOGGER_NAME)
    fl.setLevel(level)
    fl.propagate = False
    for h in list(fl.handlers):
        fl.removeHandler(h)
    fl.addHandler(fh)

    # SQL 错误专用日志：独立文件、独立轮转、不回流主日志与控制台。
    err_path = resolve_sql_error_log_file()
    err_path.parent.mkdir(parents=True, exist_ok=True)
    eh = logging.handlers.RotatingFileHandler(
        str(err_path),
        maxBytes=int(lc.get("max_bytes", 10485760)),
        backupCount=int(lc.get("backup_count", 7)),
        encoding="utf-8",
    )
    eh.setFormatter(fmt)
    el = logging.getLogger(SQL_ERROR_LOGGER_NAME)
    el.setLevel(level)
    el.propagate = False
    for h in list(el.handlers):
        el.removeHandler(h)
    el.addHandler(eh)

    for noisy in ("urllib3", "pymysql"):
        logging.getLogger(noisy).setLevel(logging.WARNING)

    _file_handler = fh
    _sql_error_handler = eh
    _initialized = True
    return root


def write_line(msg: str, level: int = logging.INFO) -> None:
    """只写主日志 report.log、不打印控制台 (engine.write_log 的等价替代)。"""
    if not _initialized or _file_handler is None:
        setup_logging()
    logging.getLogger(FILE_LOGGER_NAME).log(level, msg)


def write_sql_error_line(msg: str, level: int = logging.ERROR) -> None:
    """只写 SQL 错误专用日志 sql_error.log；不进 report.log、不进控制台。"""
    if not _initialized or _sql_error_handler is None:
        setup_logging()
    logging.getLogger(SQL_ERROR_LOGGER_NAME).log(level, msg)
