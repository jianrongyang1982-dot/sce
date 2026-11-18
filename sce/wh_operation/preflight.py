"""部署预检：--check 调用的体检项。

设计原则：
- 只读，不写数据、不发邮件；
- 每项独立判定，一项失败不影响其余项继续检查；
- 失败项给出「下一步该做什么」，而不是只抛异常。

OceanBase 白名单拦截的特征值得单独识别：客户端 IP 不在租户白名单时，
obproxy 会把来源 IP 打码成 `xxx.xxx.xxx.xxx` 返回 1045，与「密码错误」的
报错文本几乎一样，但处理方式完全不同，因此这里按报错内容分流提示。
"""
from __future__ import annotations

import re
import socket
import smtplib
import ssl
from dataclasses import dataclass, field
from pathlib import Path

from sce.wh_operation.db import create_db_engine
from sce.wh_operation.settings import MailConfig, Settings

SQL_DIR = Path(__file__).resolve().parent / "sql"

# 从 SQL 文件里抽取真实表名，避免维护一份会和 SQL 漂移的硬编码清单。
# 只认 FROM/JOIN 后紧跟的标识符，`FROM (` 这类派生表自然被跳过。
_TABLE_RE = re.compile(r"\b(?:from|join)\s+([A-Za-z_][A-Za-z0-9_]*(?:\.[A-Za-z_][A-Za-z0-9_]*)?)", re.I)

# 判断数据是否实时的关键日期列（表名, 列名）
#
# 注意：前两条 operatedate 是源项目 dd/app/preflight.py 原样迁入的硬编码。
# 生产库 imimportsum / umuntreadsum 是「单据主表」，只有 sheetdate(date) 与
# checkdate(timestamp)，没有 operatedate —— operatedate 属于作业明细表
# (iminstockitem / iminstock / imchecksum)。这两条会稳定报 1054，
# 按用户要求**刻意保留**，用于让列名错误在预检输出中显性可见（带真实报错），
# 不做静默删除；同时这两条 1054 会以 [SQL-ERROR] 落到独立 sql_error.log，
# 属预期记录。真正的新鲜度以同表的 sheetdate / checkdate 两行为准。
# 报表 SQL 使用的是 iminstockitem.operatedate，不受此处影响。
FRESHNESS_COLUMNS = [
    ("imimportsum", "sheetdate"),
    ("imimportsum", "checkdate"),
    ("umuntreadsum", "sheetdate"),
    ("umuntreadsum", "checkdate"),
    ("imchecksum", "operatedate"),
    ("iminstock", "operatedate"),
    ("hmoutstocksitem", "pickdate"),
]

_WHITELIST_MARK = "xxx.xxx.xxx.xxx"


@dataclass
class Check:
    name: str
    ok: bool
    detail: str = ""
    hint: str = ""


@dataclass
class Report:
    items: list[Check] = field(default_factory=list)

    def add(self, name: str, ok: bool, detail: str = "", hint: str = "") -> None:
        self.items.append(Check(name, ok, detail, hint))

    @property
    def ok(self) -> bool:
        return all(i.ok for i in self.items)

    def render(self) -> str:
        lines = []
        for i, c in enumerate(self.items, 1):
            mark = "OK  " if c.ok else "FAIL"
            lines.append(f"[{mark}] {i}. {c.name}" + (f" — {c.detail}" if c.detail else ""))
            if not c.ok and c.hint:
                for ln in c.hint.splitlines():
                    lines.append(f"        {ln}")
        lines.append("")
        lines.append("结论：" + ("全部通过，可以正式运行。" if self.ok else "存在未通过项，见上方提示。"))
        return "\n".join(lines)


def discover_tables(sql_dir: Path = SQL_DIR) -> list[str]:
    """扫描 sce/wh_operation/sql/*.sql，返回去重后的表名（保持原始大小写，按出现顺序）。"""
    seen: dict[str, str] = {}
    for path in sorted(sql_dir.glob("*.sql")):
        text_sql = path.read_text(encoding="utf-8")
        # 去掉行注释，避免注释里的表名混进来
        text_sql = re.sub(r"--[^\n]*", "", text_sql)
        for name in _TABLE_RE.findall(text_sql):
            seen.setdefault(name.lower(), name)
    return list(seen.values())


def _source_ip(s: Settings) -> str | None:
    """探测服务端看到的本机来源 IP。

    白名单拦截时 obproxy 会把来源 IP 打码，拿不到真实地址。这里故意用一个
    不存在的租户名登录一次 —— 该路径不做白名单校验，报错里会回显真实来源 IP，
    正好是用户要加进白名单的那个地址。
    """
    cluster = s.db.user.split("#", 1)[1] if "#" in s.db.user else None
    probe_user = f"_preflight_probe@nonexistent_tenant#{cluster}" if cluster else "_preflight_probe"
    try:
        import pymysql

        pymysql.connect(
            host=s.db.host, port=s.db.port, user=probe_user, password="x",
            charset="utf8mb4", connect_timeout=8,
        ).close()
    except Exception as exc:  # noqa: BLE001
        m = re.search(r"@'([0-9]{1,3}(?:\.[0-9]{1,3}){3})'", str(exc))
        if m:
            return m.group(1)
    return None


def _fmt_exc(exc: Exception) -> str:
    first = str(exc).splitlines()[0]
    return f"{type(exc).__name__}: {first[:180]}"


def check_config(s: Settings, rep: Report) -> None:
    from sce import config as app_config

    problems = []
    if not s.db.password or str(s.db.password).startswith("${"):
        problems.append("database.password 为空或 ${DB_PASSWORD} 未注入（检查 .env / 系统环境变量）")
    # Gmail API 通道不使用 smtp_password（凭据在 email.gmail.*），
    # 此时 password 为空是正常的，不应误报「配置未生效」。
    if (not s.mail.password or str(s.mail.password).startswith("${")) and s.mail.gmail is None:
        problems.append("email.smtp_password 为空或 ${SMTP_PASSWORD} 未注入（检查 .env / 系统环境变量）")
    if not s.mail.to:
        problems.append("email.to 收件人为空")
    channel = ("Gmail API OAuth2" if s.mail.gmail is not None
               else f"SMTP {s.mail.host}:{s.mail.port}")
    # 环境标识写进体检结论: 只看库地址容易误判「连的是测试库还是生产库」。
    info = app_config.profile_info()
    prof = info.get("profile") or "prod"
    db_note = f"库 {s.db.database}@{s.db.host}:{s.db.port}"
    if info.get("override"):
        db_note += (f"（profile={prof}，覆盖层 {Path(info['override']).name}"
                    + ("，[!] 仍指向生产库" if info.get("same_db") else "") + "）")
    detail = ("；".join(problems)
              or f"{db_note}，发信 {channel}，收件人 {len(s.mail.to)} 个")

    # 「系统环境变量优先」是既定约定，但陈旧的同名变量会悄悄顶掉 .env 里的
    # 真实凭据，症状只是「口令明明对却报 535 / 连接被关闭」。只报键名，绝不回显值。
    # 注意: 这里不用 ⚠ 等非 GBK 字符——Windows 默认代码页下会抛 UnicodeEncodeError
    # 使体检命令直接崩溃, 故用纯 ASCII 的 [!] 标记。
    conflicts = app_config.dotenv_conflicts()
    if conflicts:
        detail += (f"；[!] 凭据来源冲突：{', '.join(sorted(conflicts))} 与本机 .env 的值不一致，"
                   "当前生效的是系统环境变量（.env 不覆盖已存在变量）；"
                   "如非有意覆盖，请删除/修正同名变量并重开终端")
    rep.add(
        "配置加载",
        not problems,
        detail,
        "检查唯一配置 sce/config.yml 的 database / email 段是否填写完整。",
    )


def check_output_dir(s: Settings, rep: Report) -> None:
    try:
        s.output_dir.mkdir(parents=True, exist_ok=True)
        probe = s.output_dir / ".write_probe"
        probe.write_text("ok", encoding="utf-8")
        probe.unlink()
        rep.add("输出目录可写", True, str(s.output_dir))
    except Exception as exc:  # noqa: BLE001
        rep.add("输出目录可写", False, _fmt_exc(exc), "检查磁盘空间与目录权限。")


def check_tcp(s: Settings, rep: Report) -> bool:
    try:
        with socket.create_connection((s.db.host, s.db.port), timeout=8) as sock:
            peer = sock.getpeername()
        rep.add("数据库端口可达", True, f"{s.db.host}:{s.db.port} → {peer[0]}")
        return True
    except Exception as exc:  # noqa: BLE001
        rep.add("数据库端口可达", False, _fmt_exc(exc),
                "网络层不通。确认本机到该地址的路由 / VPN / 安全组是否放通该端口。")
        return False


def check_db(s: Settings, rep: Report) -> None:
    engine = None
    try:
        engine = create_db_engine(s.db)
        with engine.connect() as conn:
            rep.add("数据库登录", True, f"用户 {s.db.user}")

            tz = conn.execute("SELECT @@session.time_zone",
                              error_label="preflight.timezone").scalar()
            rep.add("会话时区", str(tz) == s.db.session_time_zone,
                    f"当前 {tz}，期望 {s.db.session_time_zone}",
                    "会话时区不一致会导致按日期过滤的边界偏移，检查 db.py 的 connect 事件监听。")

            tables = discover_tables()
            missing = []
            for tbl in tables:
                try:
                    conn.execute(f"SELECT 1 FROM {tbl} LIMIT 0",
                                 error_label=f"preflight.table.{tbl}")
                except Exception:  # noqa: BLE001
                    missing.append(tbl)
            rep.add("依赖表可读", not missing,
                    f"{len(tables) - len(missing)}/{len(tables)} 可读"
                    + (f"，缺：{', '.join(missing)}" if missing else ""),
                    "缺表多为库名/权限问题：业务表在 iscewmsdb，主数据表在 iscemdmdb（需跨库读权限）。")

            stale = []
            for tbl, col in FRESHNESS_COLUMNS:
                try:
                    val = conn.execute(f"SELECT MAX({col}) FROM {tbl}",
                                       error_label=f"preflight.freshness.{tbl}.{col}").scalar()
                    stale.append(f"{tbl}.{col}={val}")
                except Exception as exc:  # noqa: BLE001
                    # 不要吞掉异常：列不存在(1054)、权限、超时都要能在预检输出里看到原因。
                    stale.append(f"{tbl}.{col} 读取失败：{_fmt_exc(exc)}")
            rep.add("数据新鲜度", True, "；".join(stale),
                    "若最新日期明显落后于今天，说明取数指向了备库或同步延迟，需核对数据源。")
    except Exception as exc:  # noqa: BLE001
        msg = str(exc)
        if _WHITELIST_MARK in msg:
            ip = _source_ip(s)
            ip_line = f"本机在库侧显示的来源 IP：{ip}\n" if ip else ""
            hint = (
                "1045 且来源 IP 被打码成 xxx.xxx.xxx.xxx。obproxy 在「路由到租户但认证被拒」时\n"
                "会隐藏来源 IP，最常见原因是租户白名单未放通，其次是口令/账号被锁。\n"
                + ip_line +
                "排查顺序：\n"
                "  1) 先确认白名单 —— 在 sys 租户执行（需 root@sys）：\n"
                "       SHOW VARIABLES LIKE 'ob_tcp_invited_nodes';   -- 需在目标租户内查看\n"
                "       ALTER TENANT roc SET VARIABLES ob_tcp_invited_nodes='%';   -- 临时全放开\n"
                "  2) 若该 IP 已在白名单仍失败，则是口令问题：核对授权码/密码、账号是否被锁、\n"
                "     以及是否连到了错误的租户（当前 user 形如 用户名@租户名#集群名）。\n"
                "  3) 交叉验证最快：在已知可用的机器上用同一账号登录一次，能通即说明是本机 IP 被拦。\n"
                "注意：走 NAT 出口时 IP 会变，宜用 CIDR 段而非单 IP。"
            )
            rep.add("数据库登录", False, "1045 且来源 IP 被打码 → 优先怀疑租户白名单", hint)
        else:
            rep.add("数据库登录", False, msg.splitlines()[0][:180],
                    "核对 user 形如 用户名@租户名#集群名、口令、以及账号是否被锁。")
    finally:
        if engine is not None:
            engine.dispose()


def _mail_key(m: MailConfig) -> tuple:
    """判断两份邮件配置是否指向同一个发信通道（同通道只验一次，不重复登录）。"""
    return (m.host, m.port, m.use_ssl, m.use_tls, m.username, m.password,
            m.gmail.fingerprint() if m.gmail is not None else None)


def _check_gmail(m: MailConfig, rep: Report, label: str) -> None:
    """Gmail API 只读体检：校验凭据 / 刷新 token / tokeninfo 验真，不发邮件。"""
    from sce.mail.gmail_client import check_credentials

    if not m.to:
        rep.add(label, False, "收件人为空", "填写 sce/config.yml 的 email.to。")
        return
    try:
        info = check_credentials(m.gmail)
        rep.add(
            label, True,
            f"Gmail API OAuth2 user={info['email']} scopes={info['scope']} "
            f"token={info['token_file']}",
            "access_token 过期会自动用 refresh_token 刷新并回写；若同意屏幕仍是"
            "「测试」状态，refresh_token 仅 7 天有效，需发布正式版或重新授权。",
        )
    except Exception as exc:  # noqa: BLE001
        rep.add(
            label, False, _fmt_exc(exc),
            "检查 email.gmail.client_secret_file / token_file 是否存在、client_id 是否一致；"
            "缺少 token 时执行 python -m sce.mail.gmail_auth 做一次性浏览器授权。",
        )


def check_smtp(s: Settings, rep: Report) -> None:
    """只登录不发送，避免预检本身产生邮件。

    两份报表可以各自配一套邮件账号，所以 mail 与 efficiency.mail 都要验。
    只验第一套正是「日报发得出去、效率报表报 connect() first」那次事故的漏点。
    provider=smtp 时对 SMTP 服务器真实 login + NOOP；gmail_api 时改走 OAuth2 凭据体检，都不发信。
    """
    targets = [("邮件服务登录", s.mail)]
    eff = s.efficiency.mail
    if eff is not None and _mail_key(eff) != _mail_key(s.mail):
        targets.append(("效率报表邮件登录", eff))

    for label, m in targets:
        if m.gmail is not None:
            _check_gmail(m, rep, label)
            continue
        missing = [k for k in ("host", "username", "password") if not getattr(m, k)]
        if missing:
            rep.add(label, False, "配置缺少 " + "/".join(missing),
                    "wms_daily.efficiency.mail 只需写 to/subject，其余字段会自动继承顶层 email 段；"
                    "若仍报缺字段，检查 sce/config.yml 的 email 段是否完整。")
            continue
        from sce.wh_operation.mail.mailer import _looks_placeholder

        if _looks_placeholder(m.password):
            rep.add(label, False, f"email.smtp_password 仍是占位符「{m.password}」",
                    "把 ${SMTP_PASSWORD} 的真实值写进本机 .env（项目根 / exe 同级）或设置同名系统环境变量；"
                    "Gmail 应用密码为 16 位且不含空格，不是账号登录密码。")
            continue
        if not m.to:
            rep.add(label, False, "收件人为空", "填写 sce/config.yml 的 email.to。")
            continue
        try:
            if m.use_ssl:
                ctx = ssl.create_default_context()
                smtp = smtplib.SMTP_SSL(m.host, m.port, timeout=20, context=ctx)
            else:
                smtp = smtplib.SMTP(m.host, m.port, timeout=20)
            with smtp:
                smtp.ehlo()
                if not m.use_ssl and m.use_tls and smtp.has_extn("starttls"):
                    smtp.starttls()
                    smtp.ehlo()
                # 与生产发送器共用单机制认证，让 535 原样暴露，
                # 而不是被 smtplib 多机制回退覆盖成 SMTPServerDisconnected。
                from sce.wh_operation.mail.mailer import _authenticate
                _authenticate(smtp, m)
                smtp.noop()
            rep.add(label, True, f"{m.host}:{m.port} ssl={m.use_ssl} user={m.username}",
                    "登录成功但收不到信时，检查发件人被收件方拦截或进入垃圾箱。")
        except smtplib.SMTPAuthenticationError as exc:
            from sce.wh_operation.mail.mailer import password_hint, server_text

            rep.add(label, False,
                    f"认证失败 {exc.smtp_code} {server_text(exc)}（{password_hint(m)}）",
                    "① 先检查是否有同名系统环境变量覆盖了本机 .env（--wms-check 第 1 项会给出"
                    "「凭据来源冲突」告警；.env 不覆盖已存在的环境变量），删除/修正后重开终端；"
                    "② 用应用专用密码/客户端授权码，不是登录密码（Gmail 应用密码 16 位、不含空格）；"
                    "③ 账号需开启两步验证与 SMTP 服务，应用密码未被撤销；"
                    "④ 连续失败多次会被临时锁定，等 15–30 分钟再试。")
        except Exception as exc:  # noqa: BLE001
            rep.add(label, False, _fmt_exc(exc),
                    "检查 host/port 与 SSL 组合是否正确（465 用 SSL，587 用 STARTTLS）。")


def run_preflight(s: Settings) -> Report:
    rep = Report()
    check_config(s, rep)
    check_output_dir(s, rep)
    if check_tcp(s, rep):
        check_db(s, rep)
    else:
        rep.add("数据库登录", False, "跳过（端口不可达）")
    check_smtp(s, rep)
    return rep
