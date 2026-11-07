"""数据库适配层：复用 sce.engine.make_connection（pymysql），不引入 SQLAlchemy。

原 dd 代码用 SQLAlchemy create_engine + text(":named")。迁入 sce 后统一走项目
已有的连接工厂，本模块负责保持原来的调用形态：
  - Engine.connect() / Engine.dispose() / Engine.run()
  - 命名绑定 :pickDate -> %(pickDate)s；同时把 SQL 里 DATE_FORMAT 的 % 转义成 %%
    （pymysql 在传参时会把 %Y / %m 当成格式符，必须转义）
  - Result.keys() / fetchall() / scalar()，兼容 dao/base.py 与 preflight.py
  - 执行失败的 SQL 以 [SQL-ERROR] 标签写入独立 sql_error.log（含完整 SQL 与真实报错）
"""
from __future__ import annotations

import json
import logging
import re
import time
from typing import Any, Mapping

from pymysql.cursors import DictCursor

from sce.engine import make_connection
from sce.wh_operation.settings import DbConfig

log = logging.getLogger(__name__)

_BIND_RE = re.compile(r"(?<![:\w]):([A-Za-z_][A-Za-z0-9_]*)\b")
_TOKEN_RE = re.compile(r"__SCE_BIND_([A-Za-z_][A-Za-z0-9_]*)__")


def _to_pymysql(sql: str, params: Mapping[str, Any] | None):
    """把 :name 绑定转成 pymysql 的 %(name)s；有参数时把 SQL 原有 % 转义。"""
    if not params:
        return sql, None
    names = set(params.keys())

    def stage(m):
        name = m.group(1)
        # 只处理确实传了值的绑定名，避免误伤时间格式串里的冒号
        return f"__SCE_BIND_{name}__" if name in names else m.group(0)

    staged = _BIND_RE.sub(stage, sql).replace("%", "%%")
    final = _TOKEN_RE.sub(lambda m: f"%({m.group(1)})s", staged)
    return final, dict(params)


# 把「本次实际执行的完整 SQL」写入主日志 sce/output/report.log。
# 由 dao/base.py::query(log_sql=True) 显式开启，目前仅效率报表 4 张使用；
# 走 sce.logging_setup.write_line() 的 file-only logger，不往控制台刷 SQL。
SQL_LOG_TAG = "[SQL]"
# 失败的 SQL 走 write_sql_error_line()，写独立 sce/output/sql_error.log，
# 与上面的成功审计不同文件、不同 handler，不受 log_sql 开关影响。
SQL_ERROR_TAG = "[SQL-ERROR]"


def _render_sql(cur, stmt: str, binds: dict | None) -> str:
    """用 pymysql 的 mogrify 还原参数插值后真正发给 MySQL 的 SQL 文本。"""
    try:
        out = cur.mogrify(stmt, binds) if binds else cur.mogrify(stmt)
        return out.decode("utf-8", "replace") if isinstance(out, bytes) else str(out)
    except Exception as exc:  # noqa: BLE001 - 渲染失败不能影响取数
        return f"<参数插值失败: {exc}>\n{stmt}"


def _write_sql_log(label: str, stmt: str, binds: dict | None, cur,
                   *, rendered: str | None = None, rows: int | None = None,
                   elapsed: float | None = None) -> None:
    """BEGIN 段记录完整 SQL，DONE 段记录返回行数与耗时；日志异常一律吞掉。"""
    try:
        from sce.logging_setup import write_line
        if rendered is not None:
            params = json.dumps({k: str(v) for k, v in (binds or {}).items()},
                               ensure_ascii=False, sort_keys=True)
            write_line(f"{SQL_LOG_TAG} BEGIN {label} params={params}\n"
                       f"{rendered}\n"
                       f"{SQL_LOG_TAG} END-SQL {label}")
        else:
            tail = f" elapsed={elapsed:.3f}s" if elapsed is not None else ""
            write_line(f"{SQL_LOG_TAG} DONE  {label} rows={rows}{tail}")
    except Exception:  # noqa: BLE001 - 日志失败绝不能影响报表生成
        pass


def _write_sql_error_log(label: str, stmt: str, binds: dict | None, cur,
                         exc: Exception, *, elapsed: float | None = None) -> None:
    """执行失败的 SQL 写入独立 sql_error.log（与成功 SQL 审计不同文件）。

    记录参数插值后的完整 SQL 与真实报错，便于把 1054 / 1064 这类错误
    整段复制到 MySQL 客户端复现；日志失败绝不能盖掉原始异常。
    """
    try:
        from sce.logging_setup import write_sql_error_line
        params = json.dumps({k: str(v) for k, v in (binds or {}).items()},
                           ensure_ascii=False, sort_keys=True)
        text = str(exc)
        first = text.splitlines()[0] if text else ""
        reason = f"{type(exc).__name__}: {first[:300]}" if first else type(exc).__name__
        tail = f" elapsed={elapsed:.3f}s" if elapsed is not None else ""
        write_sql_error_line(
            f"{SQL_ERROR_TAG} BEGIN label={label} params={params} error={reason}{tail}\n"
            f"{_render_sql(cur, stmt, binds)}\n"
            f"{SQL_ERROR_TAG} END-SQL label={label}",
            logging.ERROR,
        )
    except Exception:  # noqa: BLE001 - 日志失败不能影响原始异常向上抛
        pass


class _Result:
    def __init__(self, rows, keys):
        self._rows = rows
        self._keys = keys

    def keys(self):
        return self._keys

    def fetchall(self):
        return self._rows

    def scalar(self):
        if not self._rows:
            return None
        first = self._rows[0]
        return next(iter(first.values())) if isinstance(first, dict) else first[0]


class _Conn:
    """一次连接的轻量包装；with 退出即关闭，避免连接泄漏。"""

    def __init__(self, db_cfg: dict):
        self._conn = make_connection(db_cfg, cursor_class=DictCursor)

    def __enter__(self):
        return self

    def __exit__(self, *exc):
        self.close()

    def close(self):
        try:
            self._conn.close()
        except Exception:  # noqa: BLE001
            pass

    def execute(self, sql: str, params: Mapping[str, Any] | None = None,
                *, sql_label: str | None = None,
                error_label: str | None = None) -> _Result:
        stmt, binds = _to_pymysql(sql, params)
        log.debug("executing sql params=%s", binds)
        with self._conn.cursor() as cur:
            if sql_label:
                _write_sql_log(sql_label, stmt, binds, cur,
                               rendered=_render_sql(cur, stmt, binds))
            started = time.perf_counter()
            try:
                cur.execute(stmt, binds)
                rows = cur.fetchall()
            except Exception as exc:  # noqa: BLE001 - 记录后原样抛给调用方
                _write_sql_error_log(error_label or sql_label or "ad-hoc",
                                     stmt, binds, cur, exc,
                                     elapsed=time.perf_counter() - started)
                raise
            keys = [d[0] for d in (cur.description or [])]
            if sql_label:
                _write_sql_log(sql_label, stmt, binds, cur, rows=len(rows),
                               elapsed=time.perf_counter() - started)
        dict_rows = [dict(r) if isinstance(r, dict) else dict(zip(keys, r)) for r in rows]
        return _Result(dict_rows, keys)


class Engine:
    """连接持有者：每次 connect() 开一条连接，退出 with 时关闭。"""

    def __init__(self, db_cfg: dict):
        self._db_cfg = db_cfg

    def connect(self) -> _Conn:
        return _Conn(self._db_cfg)

    def run(self, sql: str, params: Mapping[str, Any] | None = None,
            *, sql_label: str | None = None,
            error_label: str | None = None) -> list[dict]:
        with self.connect() as conn:
            return list(conn.execute(sql, params, sql_label=sql_label,
                                     error_label=error_label).fetchall())

    def dispose(self) -> None:
        # 连接随 with 块关闭，这里保留接口以兼容原 report_service / preflight
        pass


def create_db_engine(cfg: DbConfig) -> Engine:
    """按统一配置构造 Engine；连接参数交给 sce.engine.make_connection。"""
    # 连接参数的唯一字段清单由 DbConfig.as_dict() 维护，不再在这里手抄一遍。
    return Engine(cfg.as_dict())
