# -*- coding: utf-8 -*-
"""纯 SQL 作业 (Daily SQL Job)

用途
    把「只需要跑一段 UPDATE / INSERT ... SELECT 脚本」的维护性任务纳入统一调度，
    与 13 个同步服务、4 个报表任务共用同一个 schedule 实例与同一份 config.yml。

与「同步服务」的区别
    同步服务 (services/**.py 的 SERVICE 字典) 是 pre_sql -> extract -> upsert ->
    mark_sql 的抽取链路，必须有 target_table / field_map / extract_sql；
    本模块只执行现成的 SQL 脚本，不做抽取、不写目标表，因此不适合塞进 SERVICE。

脚本约定
    位置: services/dbsync/<作业名>.sql   (与同步服务模块同目录，便于一起维护)
    多条语句: 按分号切分 (复用 engine.split_sql，忽略引号内的分号)
    注释: -- 行注释 / /* */ 块注释在切分前统一剔除，不会被当成空语句执行
    事务: 全部语句在同一事务内，任一失败整批回滚，避免「只填了一半」
    幂等: 由脚本自身保证 (各段用 WHERE <列> IS NULL 限定)，重复执行安全

安全
    拒绝执行 DROP / TRUNCATE —— 定时作业误伤整表不可恢复；
    需要此类操作请人工在数据库端执行。

用法
    python main.py --sql-job dwd_category_fill            # 正式执行并提交
    python main.py --sql-job dwd_category_fill --dry-run  # 试跑后回滚
"""
from __future__ import annotations

import os
import time
import traceback

from sce import engine

# SQL 脚本所在目录 (相对 engine.APP_DIR): 开发 = sce/services/dbsync, 打包 = exe/services/dbsync
SQL_JOB_SUBDIR = ("services", "dbsync")

# 定时作业禁止执行的语句类型 (整表不可恢复, 必须人工处理)
FORBIDDEN_PREFIXES = ("DROP", "TRUNCATE", "RENAME")


def _job_dir() -> str:
    return os.path.join(engine.APP_DIR, *SQL_JOB_SUBDIR)


def sql_job_path(name: str) -> str:
    """返回某个作业的 .sql 绝对路径 (不校验是否存在)。"""
    return os.path.join(_job_dir(), f"{name}.sql")


def list_sql_jobs() -> list:
    """列出 services/dbsync 下所有 .sql 作业名 (不含扩展名)，按名称排序。"""
    d = _job_dir()
    if not os.path.isdir(d):
        return []
    return sorted(
        f[:-4] for f in os.listdir(d)
        if f.lower().endswith(".sql") and not f.startswith("_")
    )


def _strip_comments(text: str) -> str:
    """剔除 SQL 注释，保留引号内内容 (含反斜杠转义)。

    只做「去注释」，不改动 SQL 语义；目的是避免注释块被 split_sql 切成
    一条「只有注释、没有语句」的空 SQL，执行时报 1065 Query was empty。
    """
    out = []
    i, n = 0, len(text)
    in_single = in_double = False
    while i < n:
        c = text[i]
        nxt = text[i + 1] if i + 1 < n else ""

        if in_single:
            out.append(c)
            if c == "\\" and i + 1 < n:          # 反斜杠转义: 原样带出下一个字符
                out.append(text[i + 1])
                i += 2
                continue
            if c == "'":
                in_single = False
            i += 1
            continue

        if in_double:
            out.append(c)
            if c == "\\" and i + 1 < n:
                out.append(text[i + 1])
                i += 2
                continue
            if c == '"':
                in_double = False
            i += 1
            continue

        if c == "'":
            in_single = True
            out.append(c)
            i += 1
            continue
        if c == '"':
            in_double = True
            out.append(c)
            i += 1
            continue
        if c == "-" and nxt == "-":              # -- 行注释
            while i < n and text[i] != "\n":
                i += 1
            continue
        if c == "/" and nxt == "*":              # /* */ 块注释
            i += 2
            while i + 1 < n and not (text[i] == "*" and text[i + 1] == "/"):
                i += 1
            i += 2
            continue

        out.append(c)
        i += 1
    return "".join(out)


def _first_keyword(stmt: str) -> str:
    """取语句首个关键字 (跳过空白与括号)，用于安全校验与日志。"""
    s = stmt.strip().lstrip("( \t\r\n")
    return s.split(None, 1)[0].upper() if s else ""


def _brief(stmt: str, limit: int = 110) -> str:
    """单行摘要: 压掉换行与多余空格，便于日志阅读。"""
    flat = " ".join(stmt.split())
    return flat if len(flat) <= limit else flat[:limit] + " ..."


def run_sql_job(name: str, dry_run: bool = False) -> bool:
    """执行 services/dbsync/<name>.sql 中的全部语句。

    Args:
        name    : 作业名 (文件名去掉 .sql)
        dry_run : True 时执行后回滚，用于上线前确认影响行数

    Returns:
        True 表示成功 (dry_run 也返回 True 表示试跑无异常)
    """
    path = sql_job_path(name)
    if not os.path.isfile(path):
        engine.log(f"[SQL作业] 脚本不存在: {path}")
        return False

    try:
        with open(path, "r", encoding="utf-8-sig") as f:
            raw = f.read()
    except OSError as e:
        engine.log(f"[SQL作业] {name}: 读取脚本失败: {e}")
        return False

    statements = [s.strip() for s in engine.split_sql(_strip_comments(raw)) if s.strip()]
    if not statements:
        engine.log(f"[SQL作业] {name}: 脚本中没有可执行语句 ({path})")
        return False

    for stmt in statements:
        kw = _first_keyword(stmt)
        if kw in FORBIDDEN_PREFIXES:
            engine.log(f"[SQL作业] {name}: 拒绝执行 {kw} 语句 (定时作业只允许 DML)，已中止")
            return False

    engine.log(f"[SQL作业] {name} 开始 | 语句 {len(statements)} 条 | {'试跑(将回滚)' if dry_run else '正式执行'}")
    engine.write_log(f"[SQL作业] {name} 脚本: {path}")

    conn = None
    cur = None
    started = time.time()
    total_rows = 0
    try:
        conn = engine.get_connection()
        cur = conn.cursor()
        for idx, stmt in enumerate(statements, 1):
            t_stmt = time.time()
            cur.execute(stmt)
            rc = cur.rowcount
            affected = rc if isinstance(rc, int) and rc > 0 else 0
            total_rows += affected
            engine.log(f"  [{name}] {idx}/{len(statements)} 影响 {rc} 行 "
                       f"({time.time() - t_stmt:.2f}s) | {_brief(stmt)}")
            engine.write_log(f"  [{name}] {idx}/{len(statements)} SQL: {stmt}")

        if dry_run:
            conn.rollback()
            engine.log(f"[SQL作业] {name} 试跑完成，已回滚 | 模拟影响 {total_rows} 行 | "
                       f"耗时 {time.time() - started:.2f}s")
        else:
            conn.commit()
            engine.log(f"[SQL作业] {name} 完成，已提交 | 影响 {total_rows} 行 | "
                       f"耗时 {time.time() - started:.2f}s")
        return True

    except Exception as e:
        if conn is not None:
            try:
                conn.rollback()
            except Exception:
                pass
        engine.log(f"[SQL作业] {name} 执行失败，已回滚: {e}")
        engine.write_log(traceback.format_exc())
        return False

    finally:
        if cur is not None:
            try:
                cur.close()
            except Exception:
                pass
        if conn is not None:
            try:
                conn.close()
            except Exception:
                pass
