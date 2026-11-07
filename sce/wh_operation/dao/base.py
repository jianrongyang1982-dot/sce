"""SQL 加载与执行。SQL 以 .sql 文件维护，命名绑定由 db.Engine 适配成 pymysql。"""
from __future__ import annotations

import logging
from functools import lru_cache
from pathlib import Path
from typing import Any, Mapping

from sce.wh_operation.db import Engine

log = logging.getLogger(__name__)

SQL_DIR = Path(__file__).resolve().parent.parent / "sql"


@lru_cache(maxsize=32)
def load_sql(name: str) -> str:
    path = SQL_DIR / name
    if not path.exists():
        raise FileNotFoundError(f"SQL 文件不存在: {path}")
    return path.read_text(encoding="utf-8")


def query(engine: Engine, sql_name: str, params: Mapping[str, Any] | None = None,
          *, log_sql: bool = False) -> list[dict]:
    """执行 SQL 并返回 dict 列表（列名保持 SQL 中的别名）。

    log_sql=True: 把参数插值后的完整 SQL 写入主日志 report.log。
    由调用方显式开启，目前仅效率报表 4 张使用；日报与预检默认关闭。
    无论 log_sql 开关，执行失败的 SQL 都会带上 SQL 文件名以 [SQL-ERROR]
    写入独立 sql_error.log（error_label），便于定位 1054 / 1064 这类报错。
    """
    sql = load_sql(sql_name)
    log.debug("executing %s params=%s", sql_name, dict(params or {}))
    return engine.run(sql, dict(params or {}) or None,
                      sql_label=sql_name if log_sql else None,
                      error_label=sql_name)
