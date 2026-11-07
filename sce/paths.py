# -*- coding: utf-8 -*-
"""全项目统一的路径基准工具（只依赖标准库）。

基准分两类：

  A. 代码 / 资源基准（保持各自语义，不强行合并）
       1. 配置 / 同步引擎     : ``sce/``                  (sce.config / sce.engine / sce.run)
       2. 15 页日报/周报 SQL  : ``sce/order_inventory/``
       3. 6+4 页明细/效率 SQL : ``sce/wh_operation/``
     打包后三者都收敛到 exe 同级，但开发模式互不相同，故只统一
     「frozen 判定」与「相对路径解析」，各模块仍自己决定资源指向哪里。

  B. 产物基准（全项目唯一，已合并）
       日志 report.log / sql_error.log 与所有报表 xlsx 一律写 ``artifacts_dir()``：
       开发 = ``sce/output/``，打包 = exe 同级 ``output/``。
       config.yml 的 report/weekly.output_dir、logging.file、
       wms_daily.output_dir 全部相对该目录解析。

engine.py / run.py / report_jobs.py / cli.py 里的 ``sys.path.insert`` 属于
解释器搜索路径注入，不是路径基准解析，不在本模块职责内。

刻意保留的例外（勿再次「合并」）：
  engine.py / run.py / order_inventory/main.py 开头的
  ``getattr(sys, "frozen", False)`` 位于 import ``sce.*`` **之前** 的 bootstrap
  阶段 —— 此刻 sys.path 尚未注入、``sce`` 包可能还不可导入，且 engine.py 还兼容
  以顶层模块 ``import engine`` 方式加载。若改用本模块的 is_frozen()，
  会引入启动期循环依赖并破坏 PyInstaller 入口，故这三处保持零依赖的内联判定。
  本模块 ``is_frozen()`` 内的同名调用是唯一实现，不算重复。
"""
from __future__ import annotations

import os
import sys
from pathlib import Path

__all__ = ["is_frozen", "frozen_dir", "app_dir", "abs_path", "resolve",
           "artifacts_dir", "artifacts_path"]


def is_frozen() -> bool:
    """是否运行在 PyInstaller 打包环境。"""
    return bool(getattr(sys, "frozen", False))


def frozen_dir() -> Path | None:
    """打包后 exe 同级目录；开发模式返回 None。"""
    if not is_frozen():
        return None
    return Path(sys.executable).resolve().parent


def app_dir(module_file: str | Path) -> Path:
    """「基准就是本模块所在目录」的场景：开发取该模块目录，打包取 exe 同级。

    适用于 ``sce.config.default_config_path()``、``sce.wh_operation.settings.BASE_DIR``。
    """
    frozen = frozen_dir()
    if frozen is not None:
        return frozen
    return Path(module_file).resolve().parent


def abs_path(path: str, base_dir: str | Path) -> str:
    """相对路径 -> 以 base_dir 为基准的绝对路径字符串；绝对路径原样返回。"""
    if not path or os.path.isabs(path):
        return path
    return os.path.normpath(os.path.join(str(base_dir), path))


def resolve(path: str | Path, base_dir: str | Path) -> Path:
    """``abs_path`` 的 pathlib 版本（通用相对路径解析）。"""
    p = Path(path)
    if not p.is_absolute():
        p = (Path(base_dir) / p).resolve()
    return p


def artifacts_dir() -> Path:
    """全项目唯一产物目录：日志 report.log / sql_error.log + 所有报表 xlsx。

    开发模式 = ``sce/output/``（本模块所在目录的 output 子目录）；
    PyInstaller 打包 = exe 同级 ``output/``。
    """
    frozen = frozen_dir()
    if frozen is not None:
        return frozen / "output"
    return Path(__file__).resolve().parent / "output"


def artifacts_path(path: str | Path | None) -> Path:
    """以 ``artifacts_dir()`` 为基准解析产物相对路径；绝对路径原样返回。"""
    p = Path(path or ".")
    if p.is_absolute():
        return p
    return (artifacts_dir() / p).resolve()
