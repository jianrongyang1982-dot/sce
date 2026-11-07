# -*- coding: utf-8 -*-
"""时区兼容层（实现已统一到 sce.timezone）。

保留本模块路径只是为了兼容既有 import 与打包声明；实际实现搬到
``sce/timezone.py``，那里同时提供 ``ZoneInfo`` 与 ``resolve_tzinfo()``。
新代码建议直接 ``from sce.timezone import ZoneInfo``。
"""
from sce.timezone import ZoneInfo

__all__ = ["ZoneInfo"]
