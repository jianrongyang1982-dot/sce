# -*- coding: utf-8 -*-
"""全项目统一时区入口（只依赖标准库 + tzdata）。

合并前存在三套实现，行为互不一致：
  - ``sce/logging_setup._install_log_timezone``  直接 ``from zoneinfo import ZoneInfo``，
    解析失败静默退回机器本地时间；
  - ``sce/order_inventory/query_builder.resolve_tzinfo``  额外对 GMT+4 家族
    回退固定偏移 +04:00；
  - ``sce/wh_operation/common/tz.py``  额外做了 Python 3.8 的 backports 兼容。

现在统一到本模块：
  - ``ZoneInfo``        : 业务代码一律从这里导入（3.9+ 标准库，3.8 回退 backports）；
  - ``resolve_tzinfo()`` : 解析失败时对 GMT+4 家族回退固定偏移，否则返回 None，
                          调用方再决定是退回本地时间还是报错。

注意：Windows 没有系统时区库，由 requirements.txt 的 tzdata 提供；打包成 EXE
后同样依赖 tzdata 数据文件。GMT+4 回退保证即使 tzdata 缺失，Asia/Muscat
（无夏令时）的日期计算仍然正确。
"""
from __future__ import annotations

import logging
from datetime import timedelta, timezone as fixed_timezone

try:                                    # Python >= 3.9
    from zoneinfo import ZoneInfo
except ModuleNotFoundError as exc:      # Python <= 3.8
    if exc.name != "zoneinfo":
        raise
    try:
        from backports.zoneinfo import ZoneInfo
    except ModuleNotFoundError:
        raise RuntimeError(
            "当前 Python 缺少时区支持：需要 Python 3.9+，"
            "或在 3.8 上安装 backports.zoneinfo（pip install 'backports.zoneinfo; python_version<\"3.9\"'）"
        ) from None

logger = logging.getLogger(__name__)

# GMT+4 时区的常见别名（该区无夏令时，等价固定偏移 +04:00）
_GMT4_ALIASES = {
    "asia/muscat", "asia/dubai", "asia/riyadh", "asia/qatar", "asia/bahrain",
    "gmt+4", "utc+4", "etc/gmt-4", "+04:00", "+0400",
}

__all__ = ["ZoneInfo", "resolve_tzinfo"]


def resolve_tzinfo(tz_name: str | None):
    """解析时区名 -> tzinfo 对象。

    Returns:
        tzinfo；无法解析且不属于 GMT+4 家族时返回 None（调用方回退系统本地时间）。
    """
    if not tz_name:
        return None
    try:
        return ZoneInfo(tz_name)
    except Exception:
        if tz_name.strip().lower() in _GMT4_ALIASES:
            logger.debug("Timezone '%s' -> fixed offset +04:00 (tzdata not available)", tz_name)
            return fixed_timezone(timedelta(hours=4))
        logger.warning("Timezone '%s' unavailable, fallback to system local time", tz_name)
        return None
