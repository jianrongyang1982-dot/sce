# -*- coding: utf-8 -*-
"""
DBSyncMiddleware 引擎核心 -- 文件驱动的数据库同步中间件 (OceanBase)
功能:
  1) 通过 sce.config 读取唯一配置 config.yml 连接 OceanBase (MySQL 协议兼容, pymysql 驱动)
  2) 扫描 services/ 目录下所有 .py 模块, 动态加载 SERVICE 字典
  3) 每个服务执行 4 步同步 (同一事务):
        pre_sql  (锁定/预处理, 多语句顺序执行)
        extract  (抽取数据, field_map 取列)
        insert   (批量 upsert: INSERT ... ON DUPLICATE KEY UPDATE)
        mark_sql (主档打标, 避免下次重复读取)
  4) 全项目统一日志 (sce.logging_setup) + 控制台输出
  5) 调度由 run.py 通过 schedule 库管理, 本模块只负责执行
"""
import os
import sys
import datetime
import traceback

import pymysql

# ----------------------------------------------------------------------------
# 路径定位: 兼容 PyInstaller 打包后的运行环境
#   - 非打包 (开发模式): APP_DIR = engine.py 所在目录 (sce/)
#   - 打包 (frozen):     APP_DIR = main.exe 所在目录 (dist/)
#     config.yml 和 services/ 放在 exe 同级目录, 方便用户修改
# ----------------------------------------------------------------------------
if getattr(sys, "frozen", False):
    # PyInstaller 打包后: exe 所在目录
    APP_DIR = os.path.dirname(os.path.abspath(sys.executable))
else:
    # 开发模式: engine.py 所在目录 (sce/)
    APP_DIR = os.path.dirname(os.path.abspath(__file__))
if APP_DIR not in sys.path:
    sys.path.insert(0, APP_DIR)

# ----------------------------------------------------------------------------
# 读取唯一配置 sce/config.yml -- 统一走 sce.config 共享加载器
#   - 开发模式: sce/config.yml (与本模块同目录)
#   - 打包模式: exe 同级目录的 config.yml
#   同步引擎只消费 database / timezone 两段;
#   email / report / sheets / weekly / schedule 由 sce.order_inventory 消费;
#   logging 由 sce.logging_setup 统一消费 (同步引擎与报表写同一个文件)。
#   database.password 写 ${DB_PASSWORD} 占位符, 由 sce.config 从 .env /
#   系统环境变量注入真实值; 本模块拿到的已是注入后的结果。
# ----------------------------------------------------------------------------
try:
    from sce import config as app_config  # noqa: E402
except ImportError:  # 兼容以顶层模块方式 import engine 的老用法
    import config as app_config  # noqa: E402

CONFIG_PATH = app_config.default_config_path()
_cfg = app_config.load_config(resolve_paths=False)
DATABASE = _cfg.get("database", {}) if _cfg else {}
TIMEZONE = _cfg.get("timezone", "Asia/Muscat") if _cfg else "Asia/Muscat"


# ----------------------------------------------------------------------------
# 日志 -- 全项目统一写 sce/output/report.log (打包后 exe 同级 output/report.log)
#   write_log(): 只写文件 (file-only logger), 保持原有「不打印」行为
#   log()      : print 控制台 + write_log 写文件, 两者不会重复
# ----------------------------------------------------------------------------
def write_log(msg: str) -> None:
    try:
        # 延迟导入: 兼容以顶层模块方式 import engine 的老用法, 也避免循环依赖
        from sce.logging_setup import write_line
        write_line(msg)
    except Exception:
        pass  # 日志失败不能影响同步主流程 (与原实现一致的容错)


def log(msg: str) -> None:
    """同时输出到控制台和统一日志文件。"""
    print(msg)
    write_log(msg)


# ----------------------------------------------------------------------------
# SQL 工具
# ----------------------------------------------------------------------------
def split_sql(text: str):
    """按分号切分 SQL, 忽略引号内的分号。"""
    statements = []
    buf = []
    in_s = False   # single-quote
    in_d = False   # double-quote
    for c in text:
        if c == "'" and not in_d:
            in_s = not in_s
            buf.append(c)
        elif c == '"' and not in_s:
            in_d = not in_d
            buf.append(c)
        elif c == ";" and not in_s and not in_d:
            s = "".join(buf).strip()
            if s:
                statements.append(s)
            buf = []
        else:
            buf.append(c)
    s = "".join(buf).strip()
    if s:
        statements.append(s)
    return statements


# ----------------------------------------------------------------------------
# 数据库连接 (同步引擎与报表子系统共用同一工厂, 消除重复连接逻辑)
# ----------------------------------------------------------------------------
def make_connection(db_cfg, cursor_class=None, max_execution_time=None):
    """
    统一的 OceanBase (MySQL 协议兼容) 连接工厂。
    供 sce 同步引擎与 sce.order_inventory 报表子系统共用,
    避免两处各自维护一份 pymysql.connect 与 timezone/timeout 逻辑。

    参数:
        db_cfg              : 数据库连接配置 dict (host/port/user/password/...).
                              来源为唯一配置 sce/config.yml 的 `database`,
                              同步引擎与报表子系统现在共用同一段。
        cursor_class        : 游标类, 默认 pymysql.cursors.Cursor (元组行);
                              报表侧传 DictCursor 以返回字典行。
        max_execution_time  : 可选, 设置 SESSION MAX_EXECUTION_TIME (毫秒),
                              用于同步侧硬性超时; 报表侧不传, 仅保留软超时,
                              避免长查询被中断 (与原 DBClient 行为一致)。
    """
    session_tz = db_cfg.get("session_time_zone", "+04:00")
    init_cmd = f"SET time_zone='{session_tz}'"
    if max_execution_time:
        init_cmd += f", MAX_EXECUTION_TIME={int(max_execution_time)}"

    timeout_ms = int(db_cfg.get("query_timeout", 60000))
    conn = pymysql.connect(
        host=db_cfg.get("host", "127.0.0.1"),
        port=int(db_cfg.get("port", 3306)),
        user=db_cfg.get("user", ""),
        password=db_cfg.get("password", ""),
        database=db_cfg.get("database") or None,
        charset=db_cfg.get("charset", "utf8mb4"),
        cursorclass=cursor_class if cursor_class is not None else pymysql.cursors.Cursor,
        autocommit=False,
        connect_timeout=int(db_cfg.get("connect_timeout", 15)),
        read_timeout=timeout_ms // 1000,
        write_timeout=timeout_ms // 1000,
        init_command=init_cmd,
    )
    return conn


def get_connection():
    """
    连接 OceanBase (MySQL 协议兼容), 供同步引擎使用。
    - 时区: init_command 设 session_time_zone (+04:00)
    - 超时: SET SESSION MAX_EXECUTION_TIME (来自唯一配置 config.yml 的 query_timeout)
    - 密码: 取 sce.config 注入后的 database.password (来自 .env / 环境变量)
    - 复用 make_connection 工厂, 报表侧 DBClient 也走同一工厂。
    """
    db = DATABASE
    met = int(db["query_timeout"]) if db.get("query_timeout") else None
    return make_connection(db, max_execution_time=met)


# ----------------------------------------------------------------------------
# 服务加载器: 扫描 services/ 目录, 动态 import 每个模块, 收集 SERVICE 字典
# ----------------------------------------------------------------------------
# ----------------------------------------------------------------------------
# 服务缓存: 同一进程内只扫描一次 services/, 后续复用,
# 避免常驻调度下每次执行任务都重扫 + 重打 13 行加载日志 (日志里的"重复"来源)
# ----------------------------------------------------------------------------
_SERVICES_CACHE = None


def load_services(force=False):
    """
    递归扫描 services/ 目录 (含任意层级子目录, 例如 services/dbsync/) 下所有 .py 模块,
    动态加载 SERVICE 字典。
    返回: list[dict], 每个 dict 为一个服务定义。

    加载方式: 统一用 exec 从 .py 文件加载 (开发模式与 PyInstaller 打包模式一致),
              避免 importlib 对目录层级的限制, 因此服务文件可放在子文件夹中。

    缓存: 首次加载后缓存, 同进程内后续调用直接复用 (force=True 可强制重扫)。
           常驻调度时每个任务只会复用缓存, 不再重复刷出加载日志。
    """
    global _SERVICES_CACHE
    if not force and _SERVICES_CACHE is not None:
        return _SERVICES_CACHE

    services_dir = os.path.join(APP_DIR, "services")
    if not os.path.isdir(services_dir):
        log(f"[load_services] services/ 目录不存在: {services_dir}")
        return []

    result = []
    seen = set()
    # 递归遍历 services 目录及任意子目录 (如 services/dbsync/)
    for root, dirs, files in os.walk(services_dir):
        # 跳过缓存目录及以下划线开头的目录
        dirs[:] = [d for d in dirs if d != "__pycache__" and not d.startswith("_")]
        for fname in sorted(files):
            if not fname.endswith(".py") or fname.startswith("_"):
                continue
            fpath = os.path.join(root, fname)
            rel = os.path.relpath(fpath, services_dir)
            if rel in seen:
                continue
            seen.add(rel)
            try:
                ns = {}
                with open(fpath, "r", encoding="utf-8") as f:
                    exec(compile(f.read(), fpath, "exec"), ns)
                svc = ns.get("SERVICE")
            except Exception as e:
                log(f"[load_services] 加载 {rel} 失败: {e}")
                write_log(traceback.format_exc())
                continue

            if not svc or not isinstance(svc, dict):
                log(f"[load_services] {rel}: 无 SERVICE 字典, 跳过")
                continue
            svc.setdefault("name", fname[:-3])
            svc.setdefault("enabled", True)
            result.append(svc)
            log(f"[load_services] 已加载服务: {svc['name']} (unit={svc.get('business_unit','')})")

    _SERVICES_CACHE = result
    return result


# ----------------------------------------------------------------------------
# 核心: 单服务同步 (4 步, 单事务)
# ----------------------------------------------------------------------------
def run_service(conn, svc, log_fn=log):
    """
    执行一个服务的 4 步同步, 全部在同一事务内。
    pre_sql -> extract -> insert(upsert) -> mark_sql -> commit
    任一失败 -> rollback。

    参数:
        conn   : pymysql 连接 (调用方管理开闭)
        svc    : 服务字典 (含 pre_sql/extract_sql/field_map/target_table/mark_sql/post_sql)
        log_fn : 日志函数

    返回: (ok: bool, msg: str, rows: int)
    """
    name = svc.get("name", "?")
    target_table = (svc.get("target_table") or "").strip()
    field_map = svc.get("field_map") or {}
    pre_sql = (svc.get("pre_sql") or "").strip()
    extract_sql = (svc.get("extract_sql") or "").strip()
    mark_sql = (svc.get("mark_sql") or "").strip()
    post_sql = (svc.get("post_sql") or "").strip()

    log_fn(f"[服务] {name} 开始")

    if not target_table:
        return False, "target_table 为空", 0
    if not field_map or not isinstance(field_map, dict):
        return False, "field_map 为空或非字典", 0
    if not extract_sql:
        return False, "extract_sql 为空", 0

    src_cols = list(field_map.keys())
    tgt_cols = list(field_map.values())

    cur = conn.cursor()
    try:
        # ---- (1) pre_sql: 锁定/预处理 (多语句顺序执行) ----
        if pre_sql:
            for s in split_sql(pre_sql):
                cur.execute(s)
                write_log(f"  [{name}][pre_sql] {s}")
                write_log(f"  [{name}][pre_sql 影响行数] {cur.rowcount}")
            log_fn(f"  [{name}][pre_sql] 已执行")

        # ---- (2) extract: 抽取数据 ----
        cur.execute(extract_sql)
        rows = cur.fetchall()
        n = len(rows)
        write_log(f"  [{name}][extract_sql] {extract_sql}")
        write_log(f"  [{name}][抽取] 共 {n} 行")

        col_names_in_result = [d[0] for d in cur.description] if cur.description else src_cols

        col_idx = {}
        for alias in src_cols:
            if alias in col_names_in_result:
                col_idx[alias] = col_names_in_result.index(alias)
            else:
                lower_map = {c.lower(): i for i, c in enumerate(col_names_in_result)}
                if alias.lower() in lower_map:
                    col_idx[alias] = lower_map[alias.lower()]
                else:
                    return False, f"抽取结果中找不到列 '{alias}'", 0

        log_fn(f"  [{name}][抽取] 共 {n} 行")

        # ---- (3) insert: 批量 upsert ----
        place = ", ".join(["%s"] * len(tgt_cols))
        cols_sql = ", ".join(f"`{c}`" for c in tgt_cols)
        sql = f"INSERT INTO `{target_table}` ({cols_sql}) VALUES ({place})"
        upd = ", ".join(f"`{c}`=VALUES(`{c}`)" for c in tgt_cols)
        sql += f" ON DUPLICATE KEY UPDATE {upd}"

        data = [tuple(row[col_idx[alias]] for alias in src_cols) for row in rows]
        if data:
            cur.executemany(sql, data)
        write_log(f"  [{name}][写入] {sql}")
        write_log(f"  [{name}][写入] {target_table} 影响行数 {cur.rowcount}")
        log_fn(f"  [{name}][写入] {target_table} 影响行数 {cur.rowcount}")

        # ---- (4) mark_sql: 主档打标 ----
        if mark_sql:
            for s in split_sql(mark_sql):
                cur.execute(s)
                write_log(f"  [{name}][mark_sql] {s}")
                write_log(f"  [{name}][mark_sql 影响行数] {cur.rowcount}")
            log_fn(f"  [{name}][mark_sql] 已对主档打状态")

        # ---- (5) post_sql: 可选 ----
        if post_sql:
            for s in split_sql(post_sql):
                cur.execute(s)
                write_log(f"  [{name}][post_sql] {s}")
                write_log(f"  [{name}][post_sql 影响行数] {cur.rowcount}")
            log_fn(f"  [{name}][post_sql] 已执行")

        # ---- 事务提交 ----
        conn.commit()
        log_fn(f"[服务] {name} 完成, 成功同步 {n} 行")
        return True, f"成功同步 {n} 行", n

    except Exception as e:
        try:
            conn.rollback()
        except Exception:
            pass
        err_msg = f"{name} 失败: {e} (已回滚本服务所有表变更)"
        log_fn(f"[服务] {err_msg}")
        write_log(traceback.format_exc())
        return False, f"执行异常: {e}", 0
    finally:
        try:
            cur.close()
        except Exception:
            pass


# ----------------------------------------------------------------------------
# 执行入口: 按服务名执行 (供 run.py 调度器调用)
# ----------------------------------------------------------------------------
def execute_service(svc_name):
    """
    按服务名查找并执行同步 (供 schedule 库的 job 回调使用)。
    每次调用独立建连接、执行、关连接。
    """
    try:
        services = load_services()
        svc = next((s for s in services if s.get("name") == svc_name), None)
        if not svc:
            log(f"[执行] 服务 {svc_name} 未找到")
            return False
        if not svc.get("enabled", True):
            log(f"[执行] 服务 {svc_name} 已禁用, 跳过")
            return False
        conn = get_connection()
        try:
            ok, msg, n = run_service(conn, svc)
            log(f"[执行] {svc_name}: {'成功' if ok else '失败'} - {msg}")
            return ok
        finally:
            try:
                conn.close()
            except Exception:
                pass
    except Exception as e:
        log(f"[执行] 服务 {svc_name} 异常: {e}")
        write_log(traceback.format_exc())
        return False


def run_by_name(svc_name):
    """手动执行指定服务 (与 execute_service 相同, 保留命名便于命令行)。"""
    return execute_service(svc_name)


def run_all():
    """手动执行所有 enabled 服务。"""
    services = load_services()
    enabled = [s for s in services if s.get("enabled", True)]
    if not enabled:
        log("[手动] 无 enabled 服务")
        return False
    conn = get_connection()
    try:
        for svc in enabled:
            run_service(conn, svc)
    finally:
        try:
            conn.close()
        except Exception:
            pass
    return True
