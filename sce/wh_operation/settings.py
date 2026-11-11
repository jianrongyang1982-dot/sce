"""配置适配层：从全项目唯一配置 sce/config.yml 读出 wms_daily 段。

原 dd 项目自带 config/config.yaml + .env + ${VAR} 替换，迁入 sce 后全部废弃：
  - database / timezone / email : 复用顶层已有段（与同步引擎、sce.order_inventory 共用）
  - wms_daily.*                 : 本子系统专有参数（6 页明细日报 + 4 页效率报表）
  - 调度时间                     : 统一在 sce/run.py 的 SCHEDULE_CONFIG，不在本文件

保留原有 dataclass 结构，使 report_service / efficiency_service / mailer /
preflight 等下游代码无需改动即可工作。
"""
from __future__ import annotations

import os
import sys
from dataclasses import dataclass, field
from pathlib import Path

from sce import config as app_config
from sce import paths as app_paths
from sce.mail.gmail_client import GmailConfig, load_gmail_config

# 包内资源基准（SQL 等）：本包 sce/wh_operation/（打包后为 exe 同级目录）。
# 注意: 产物目录不再以 BASE_DIR 为基准，统一走 sce.paths.artifacts_dir()，
#       与日志、15 页日报/周报共用同一个 sce/output/。
BASE_DIR = app_paths.app_dir(__file__)


@dataclass
class DbConfig:
    host: str
    port: int
    user: str
    password: str
    database: str
    charset: str = "utf8mb4"
    query_timeout: int = 60000
    pool_size: int = 2
    session_time_zone: str = "+04:00"

    def as_dict(self) -> dict:
        """交给 sce.engine.make_connection 的连接参数（唯一字段清单）。

        wh_operation/db.py::create_db_engine 直接消费本方法，避免在那里
        再手抄一遍字段；后续 database 段新增参数只需改这一处。
        """
        return {
            "host": self.host,
            "port": self.port,
            "user": self.user,
            "password": self.password,
            "database": self.database,
            "charset": self.charset,
            "query_timeout": self.query_timeout,
            "session_time_zone": self.session_time_zone,
            "connect_timeout": 10,
        }


@dataclass
class StyleConfig:
    enabled: bool = False       # 配色主题总开关；False = 朴素表格
    theme: str = "warehouse"
    lang: str = "en_cn"         # 表头/标题语言：en_cn（英上中下）| cn_en | en | zh
    font_name: str = "Microsoft YaHei"
    font_size: int = 10
    zebra: bool = False
    freeze_panes: bool = True
    auto_filter: bool = True
    total_row: bool = True
    highlight_rules: bool = False
    print_setup: bool = True
    sheet_tab_colors: bool = False


@dataclass
class SheetConfig:
    key: str
    name: str
    enabled: bool = True
    group_by_owner: bool = False


@dataclass
class MailConfig:
    host: str
    port: int
    use_ssl: bool
    username: str
    password: str
    sender: str
    to: list[str] = field(default_factory=list)
    cc: list[str] = field(default_factory=list)
    subject: str = "仓库运营日报 {date}"
    use_tls: bool = False       # 仅 use_ssl=False 时生效（STARTTLS）
    # email.provider = gmail_api 时非空：走统一 Gmail API OAuth2 通道，
    # host/port/password 等 SMTP 字段不再参与发信（仅保留作回退配置）。
    gmail: GmailConfig | None = None


@dataclass
class EfficiencyConfig:
    enabled: bool = True
    hour: int = 21
    minute: int = 0
    date_range: str = "MTD"
    last_n_days: int = 28
    low_rate_threshold: float | None = None
    file_prefix: str = "WH_Efficiency_Report"
    # 配送数据（Delivery Data）页独立窗口：固定最近 N 天（含当天），
    # 不跟随 date_range —— 派车数据只需看最近一个月的执行情况。
    delivery_days: int = 30
    mail: MailConfig | None = None


@dataclass
class Settings:
    timezone: str
    db: DbConfig
    hour: int
    minute: int
    report_date_mode: str
    output_dir: Path
    owner_filter: str
    retain_days: int
    sheets: list[SheetConfig]
    style: StyleConfig
    mail: MailConfig
    efficiency: EfficiencyConfig


def _mail_from(email_cfg: dict, subject: str | None,
               to=None, cc=None) -> MailConfig:
    """由顶层 email 段构造 MailConfig（账号/口令/收件人唯一来源）。

    wms_daily.mail.* / wms_daily.efficiency.mail.* 只允许覆盖 subject / to / cc，
    发信通道（Gmail OAuth2 凭据或 SMTP 账号）一律继承顶层 email，
    避免在配置文件里出现第二份口令。
    """
    return MailConfig(
        host=email_cfg.get("smtp_host", ""),
        port=int(email_cfg.get("smtp_port", 465)),
        use_ssl=bool(email_cfg.get("use_ssl", True)),
        username=email_cfg.get("smtp_user", ""),
        password=email_cfg.get("smtp_password", ""),
        sender=email_cfg.get("from_address") or email_cfg.get("smtp_user", ""),
        to=list(to or email_cfg.get("to") or []),
        cc=list(cc or email_cfg.get("cc") or []),
        subject=subject or email_cfg.get("subject_template") or "仓库运营日报 {date}",
        use_tls=bool(email_cfg.get("use_tls", False)),
        gmail=load_gmail_config(email_cfg),
    )


def format_subject(template: str, date_str: str, period_str: str | None = None) -> str:
    """主题模板可能含 {date} 或 {period}，两个占位符都提供，避免 KeyError。"""
    return template.format(date=date_str, period=period_str or date_str)


def load_settings(path: str | Path | None = None) -> Settings:
    """读取唯一配置 sce/config.yml（由 sce.config 统一定位/解析）。"""
    raw = app_config.load_config(str(path) if path else None, resolve_paths=False)
    db_raw = raw.get("database") or {}
    email_raw = raw.get("email") or {}
    wd = raw.get("wms_daily") or {}
    eff = wd.get("efficiency") or {}
    style_raw = wd.get("style") or {}
    mail_raw = wd.get("mail") or {}
    eff_mail_raw = eff.get("mail") or {}

    # 产物统一落 sce.paths.artifacts_dir()（开发 sce/output/，打包 exe 同级 output/），
    # 与日志、15 页日报/周报同目录；REPORT_OUTPUT_DIR 仅作运维显式覆盖。
    # 注意: 不能用「相对 wh_operation/BASE_DIR」的写法——打包态 BASE_DIR 是 exe 同级，
    #       而开发态是 sce/wh_operation/，同一相对串会指向两个不同位置。
    output_raw = os.environ.get("REPORT_OUTPUT_DIR") or wd.get("output_dir") or "."
    output_dir = (Path(output_raw).resolve() if os.path.isabs(output_raw)
                  else app_paths.artifacts_path(output_raw))

    mail_cfg = _mail_from(
        email_raw, mail_raw.get("subject"),
        mail_raw.get("to"), mail_raw.get("cc"),
    )
    # 效率报表是独立的一封邮件，主题沿用原 dd 模板（{period} 为 MTD 区间），
    # 收件人按统一配置继承顶层 email.to。
    eff_mail = _mail_from(
        email_raw, eff_mail_raw.get("subject") or "作业效率报表 {period}",
        eff_mail_raw.get("to"), eff_mail_raw.get("cc"),
    )

    return Settings(
        timezone=raw.get("timezone", "Asia/Muscat"),
        db=DbConfig(
            host=db_raw.get("host", ""),
            port=int(db_raw.get("port", 3306)),
            user=db_raw.get("user", ""),
            password=db_raw.get("password", ""),
            database=db_raw.get("database", ""),
            charset=db_raw.get("charset", "utf8mb4"),
            query_timeout=int(db_raw.get("query_timeout", 60000)),
            pool_size=int(db_raw.get("pool_size", 2)),
            session_time_zone=db_raw.get("session_time_zone", "+04:00"),
        ),
        hour=int(wd.get("hour", 21)),
        minute=int(wd.get("minute", 0)),
        report_date_mode=wd.get("report_date_mode", "CURRENT_DAY"),
        output_dir=output_dir,
        owner_filter=wd.get("owner_filter", "W01"),
        retain_days=int(wd.get("retain_days", 90)),
        sheets=[SheetConfig(**s) for s in wd.get("sheets", [])],
        style=StyleConfig(**{k: v for k, v in style_raw.items()
                             if k in StyleConfig.__dataclass_fields__}),
        mail=mail_cfg,
        efficiency=EfficiencyConfig(
            enabled=bool(eff.get("enabled", True)),
            hour=int(wd.get("hour", 21)),
            minute=int(wd.get("minute", 0)),
            date_range=eff.get("date_range", "MTD"),
            last_n_days=int(eff.get("last_n_days", 28)),
            low_rate_threshold=eff.get("low_rate_threshold"),
            file_prefix=eff.get("file_prefix") or "WH_Efficiency_Report",
            delivery_days=int(eff.get("delivery_days") or 30),
            mail=eff_mail,
        ),
    )
