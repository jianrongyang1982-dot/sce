# -*- coding: utf-8 -*-
"""日志兼容模块（内部已无调用方）。

全项目统一日志入口是 ``sce.logging_setup``。``cli.py`` 与 ``report_service.py``
已改为直接 ``from sce.logging_setup import setup_logging``；本模块仅保留
``setup_logging(log_dir=None, level=...)`` 这一历史签名，供外部老代码或打包
hidden import 兼容，不再自建 handler、不再创建日志目录。
"""
from __future__ import annotations

import logging
from pathlib import Path

from sce.logging_setup import setup_logging as _setup_unified


def setup_logging(log_dir: Path | None = None, level: int = logging.INFO) -> None:
    """委托全项目统一日志入口（幂等）；log_dir / level 仅为历史兼容保留。"""
    _setup_unified()
