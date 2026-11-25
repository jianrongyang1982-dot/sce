"""
SQL 查询构建与解析模块
"""
import calendar
import logging
import os
import re
from datetime import datetime, timedelta
from typing import Dict, List, Tuple, Optional

from sce.timezone import resolve_tzinfo   # 全项目统一时区入口（含 GMT+4 回退）

logger = logging.getLogger(__name__)


class QueryBuilder:
    """SQL 查询构建器 — 提供时间维度相关的动态参数替换"""

    def __init__(self, today_scope: str = "current", base_date=None, tz_name: str = "Asia/Muscat"):
        """
        Args:
            today_scope: "current" = 当天截至当前, "yesterday" = T-1 自然日
            base_date: 基准日期（date 对象）。指定后以该日期作为"今日"计算所有时段，
                       用于手工补生成历史日期的报表；为 None 时取系统当前日期。
            tz_name: 业务时区，默认 "Asia/Muscat"（= GMT+4，阿曼/迪拜，无夏令时）。
                     即使机器时区被改动，日期计算仍按该时区，避免跨零点偏移。
        """
        self.today_scope = today_scope
        self.tz_name = tz_name
        self.now = self._resolve_now(tz_name)
        if base_date is not None:
            # 保留当前时分秒，只替换日期部分
            self.now = datetime.combine(base_date, self.now.time())
        self._date_params = self._build_date_params()

    @staticmethod
    def _resolve_now(tz_name: Optional[str]) -> datetime:
        """按指定时区取当前时间（naive datetime，便于后续 strftime / combine）"""
        tz = resolve_tzinfo(tz_name)
        if tz is None:
            return datetime.now()
        return datetime.now(tz).replace(tzinfo=None)

    def _build_date_params(self) -> Dict[str, str]:
        """构建时间维度参数字典"""
        now = self.now
        today = now.date()

        if self.today_scope == "yesterday":
            today_date = today - timedelta(days=1)
            today_end = today_date
        else:
            today_date = today
            today_end = today

        # 本周一
        weekday = today.weekday()  # Monday=0
        this_week_start = today - timedelta(days=weekday)
        this_week_end = today_end

        # 上周
        last_week_start = this_week_start - timedelta(days=7)
        last_week_end = this_week_start - timedelta(days=1)

        # 周报统计区间（与 report_generator.weekly_range 严格同口径）：
        #   基准日是周日 -> 本周一 ~ 本周日（周报固定在周日 22:00 发送，本周刚好走完）
        #   其它日子   -> 上一个完整周（上周一 ~ 上周日）
        # 单列 WEEKLY_* 而不复用 LAST_WEEK_*：日报 4~12 页的 WoW「上周」列依赖
        # LAST_WEEK，两者在周日会差一周，混用会把日报的对比列改错。
        if today.weekday() == 6:
            weekly_start = today - timedelta(days=6)
            weekly_end = today
        else:
            weekly_start = today - timedelta(days=today.weekday() + 7)
            weekly_end = weekly_start + timedelta(days=6)

        # 本月
        this_month_start = today.replace(day=1)
        this_month_end = today_end
        # 完整自然月（月初 1 号 ~ 月末最后一天），供日报「月汇总总览」使用。
        # 注意 THIS_MONTH_END 仍是「今天」(MTD)，不能改，否则日报各明细页的
        # 本月累计口径会被撑到月末。两者刻意分开。
        month_start = this_month_start
        month_end = today.replace(day=calendar.monthrange(today.year, today.month)[1])

        # 上月
        if today.month == 1:
            last_month_start = today.replace(year=today.year - 1, month=12, day=1)
        else:
            last_month_start = today.replace(month=today.month - 1, day=1)

        # 上月最后一天
        if today.month == 1:
            last_month_end = today.replace(year=today.year - 1, month=12, day=31)
        else:
            next_month_start = today.replace(month=today.month, day=1)
            last_month_end = next_month_start - timedelta(days=1)

        # 滚动 30 天（含当天）起始日：today_date - 29 天 ~ today_date，含首尾共 30 天。
        # 与 wms_daily.efficiency.last_n_days = 30 同口径，供「集装箱跟踪」页按
        # 单据首次验收日 Receive_Date 过滤（见 sheet_16_container_tracking.sql）。
        last_30_start = today_date - timedelta(days=29)

        # 近12个月起始
        month_12_start = (today.replace(day=1) - timedelta(days=1)).replace(day=1)
        for _ in range(10):
            month_12_start = (month_12_start - timedelta(days=1)).replace(day=1)

        return {
            "TODAY_DATE": today_date.strftime("%Y-%m-%d"),
            "TODAY_DATETIME": now.strftime("%Y-%m-%d %H:%M:%S"),
            "THIS_WEEK_START": this_week_start.strftime("%Y-%m-%d"),
            "THIS_WEEK_END": this_week_end.strftime("%Y-%m-%d"),
            "LAST_WEEK_START": last_week_start.strftime("%Y-%m-%d"),
            "LAST_WEEK_END": last_week_end.strftime("%Y-%m-%d"),
            "WEEKLY_START": weekly_start.strftime("%Y-%m-%d"),
            "WEEKLY_END": weekly_end.strftime("%Y-%m-%d"),
            "THIS_MONTH_START": this_month_start.strftime("%Y-%m-%d"),
            "THIS_MONTH_END": this_month_end.strftime("%Y-%m-%d"),
            "MONTH_START": month_start.strftime("%Y-%m-%d"),
            "MONTH_END": month_end.strftime("%Y-%m-%d"),
            "LAST_MONTH_START": last_month_start.strftime("%Y-%m-%d"),
            "LAST_MONTH_END": last_month_end.strftime("%Y-%m-%d"),
            "LAST_30_START": last_30_start.strftime("%Y-%m-%d"),
            "MONTH_12_START": month_12_start.strftime("%Y-%m-%d"),
            "CURRENT_YEAR": str(today.year),
            "CURRENT_MONTH": str(today.month).zfill(2),
        }

    def substitute_params(self, sql: str) -> str:
        """替换 SQL 中的占位符变量"""
        for key, value in self._date_params.items():
            placeholder = f"{{{{{key}}}}}"
            sql = sql.replace(placeholder, f"'{value}'")
        return sql

    def parse_sql_file(self, file_path: str) -> Dict[str, str]:
        """
        解析 SQL 文件，支持多查询标记
        标记格式: -- @query:name
        返回: {query_name: sql_text}
        """
        if not os.path.exists(file_path):
            logger.warning(f"SQL file not found: {file_path}")
            return {}

        with open(file_path, "r", encoding="utf-8") as f:
            content = f.read()

        # 替换变量
        content = self.substitute_params(content)

        # 解析 @query 标记
        queries = {}
        pattern = r"--\s*@query:(\w+)\s*\n(.*?)\n(?=--\s*@query:|\Z)"
        matches = list(re.finditer(pattern, content, re.DOTALL))

        if not matches:
            # 没有标记，整个文件作为一个查询
            queries["default"] = content.strip()
        else:
            for match in matches:
                name = match.group(1).strip()
                sql = match.group(2).strip()
                queries[name] = sql

        return queries

    def get_date_params(self) -> Dict[str, str]:
        """获取时间参数（用于日志或调试）"""
        return self._date_params.copy()
