"""邮件发送：HTML 正文 + Excel 附件。"""
from __future__ import annotations

import logging
import re
import smtplib
import time
from email.message import EmailMessage
from email.utils import formataddr, formatdate
from html import unescape as _unescape
from pathlib import Path
from typing import Sequence

from sce.mail.gmail_client import send_raw_message
from sce.wh_operation.settings import MailConfig

log = logging.getLogger(__name__)

_XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


def html_to_text(body: str) -> str:
    """把 HTML 正文压成可读纯文本，作为 multipart/alternative 的 text/plain 部分。

    只做去标签 + 实体反转义 + 空行压缩；表格按「单元格用 | 分隔、行换行」铺平，
    保证不支持 HTML 的客户端（或纯文本预览）也能看到同样的数字。
    """
    text = re.sub(r"(?is)<(script|style)[^>]*>.*?</\1>", "", body)
    text = re.sub(r"(?i)<br\s*/?>", " ", text)
    text = re.sub(r"(?i)</t[dh]>", " | ", text)
    text = re.sub(r"(?i)</tr>", "\n", text)
    text = re.sub(r"(?i)</(div|p|h2|h3|table)>", "\n", text)
    text = re.sub(r"<[^>]+>", "", text)
    text = _unescape(text)
    out: list[str] = []
    blank = False
    for raw in text.splitlines():
        line = raw.strip(" |").strip()
        if not line:
            if not blank and out:
                out.append("")
            blank = True
            continue
        out.append(line)
        blank = False
    return "\n".join(out).strip() + "\n"

# 仅「建连」阶段的重试次数与退避基数（秒）。部分邮箱服务商对同账号短时间
# 连续建连会限流，两次重试（5s、10s）足以覆盖绝大多数瞬时网络故障。
# 认证失败与投递失败都不重试：前者重试只会加速风控锁定，后者可能重复发信。
_CONNECT_ATTEMPTS = 3
_CONNECT_WAIT = 5


def build_message(cfg: MailConfig, subject: str, html_body: str,
                  attachments: Sequence[Path] = ()) -> EmailMessage:
    msg = EmailMessage()
    msg["Subject"] = subject
    msg["From"] = cfg.sender or cfg.username
    msg["To"] = ", ".join(cfg.to)
    if cfg.cc:
        msg["Cc"] = ", ".join(cfg.cc)
    msg["Date"] = formatdate(localtime=True)
    # 正文为数据表时，纯文本部分从 HTML 反推，避免纯文本客户端只看到一句提示。
    msg.set_content(html_to_text(html_body) if "<" in html_body
                    else "请使用支持 HTML 的邮件客户端查看本报表。")
    msg.add_alternative(html_body, subtype="html")

    for path in attachments:
        data = Path(path).read_bytes()
        msg.add_attachment(data, maintype="application", subtype=_XLSX_MIME, filename=Path(path).name)
    return msg


# sce/config.yml 里的占位符。用户忘记替换时口令非空，会一路走到 535，
# 而 535 的报错文本不会告诉你是"没填"还是"填错"。
_PLACEHOLDERS = {
    "change_me", "changeme", "your_password", "yourpassword", "your_auth_code",
    "auth_code", "password", "passwd", "xxx", "xxxx", "todo", "test", "123456",
}


def _looks_placeholder(p: str) -> bool:
    s = p.strip().lower()
    return s in _PLACEHOLDERS or (s.startswith("<") and s.endswith(">")) or set(s) == {"*"}


def server_text(exc: smtplib.SMTPResponseException) -> str:
    """取服务器返回的原文。服务商的中文提示可能是 GBK，逐编码尝试。"""
    raw = exc.smtp_error
    if isinstance(raw, bytes):
        for enc in ("utf-8", "gbk", "latin-1"):
            try:
                return raw.decode(enc).strip()
            except UnicodeDecodeError:
                continue
        return raw.decode("utf-8", "replace").strip()
    return str(raw).strip()


def password_hint(cfg: MailConfig) -> str:
    """口令的「指纹」诊断：只说形状，不泄露内容。"""
    p = cfg.password
    bits = [f"账号 {cfg.username}", f"口令长度 {len(p)}"]
    if p != p.strip():
        bits.append("首尾含空白字符（复制时容易带上）")
    if _looks_placeholder(p):
        bits.append("仍是模板占位符，没有替换成真实授权码")
    elif "gmail.com" in cfg.host and len(p) != 16:
        bits.append("Gmail 应用专用密码应为 16 位小写字母（去掉空格），长度不符")
    elif "163.com" in cfg.host and len(p) != 16:
        bits.append("163 客户端授权码是 16 位字母，长度不符")
    return "，".join(bits)


def _validate(cfg: MailConfig) -> None:
    """建连前先查配置。

    没有这一步，host 为空时 `SMTP_SSL("", port)` 不会报错也不会连接，
    真正的异常要到 login() 才抛 `please run connect() first`，完全看不出根因。
    """
    # 首尾空白常见于复制口令时带上了 \r 或空格，
    # 复制应用密码/授权码时也容易多带空格；这些都是纯字母，trim 一定安全。
    for field_name in ("username", "password"):
        v = getattr(cfg, field_name)
        if v and v != v.strip():
            log.warning("%s 首尾有空白字符（多为复制口令时带入），已自动去掉",
                        field_name.upper() if field_name == "password" else field_name)
            setattr(cfg, field_name, v.strip())

    missing = [k for k in ("host", "username", "password") if not getattr(cfg, k)]
    if missing:
        raise ValueError(
            "邮件配置缺少 " + "/".join(missing)
            + "。检查 sce/config.yml 的 email 段；wms_daily.*.mail 只需写 to/subject，"
              "其余字段会自动继承顶层 email 段"
        )
    if _looks_placeholder(cfg.password):
        raise ValueError(
            f"email.smtp_password 仍是占位符「{cfg.password}」，不是真实口令。"
            "把 ${SMTP_PASSWORD} 的真实值写进本机 .env（项目根 / exe 同级），"
            "或设置同名系统环境变量（Gmail 应用密码为 16 位且不含空格，不是账号登录密码）"
        )
    if not cfg.to:
        raise ValueError("收件人列表为空，请检查 sce/config.yml 的 email.to")


def _close_quietly(smtp: smtplib.SMTP | None) -> None:
    """关掉一条可能已经半死的连接，不影响主异常。"""
    if smtp is None:
        return
    try:
        smtp.close()
    except Exception:  # noqa: BLE001
        pass


def _connect(cfg: MailConfig) -> smtplib.SMTP:
    """只建连 + EHLO(/STARTTLS)，**不登录**。失败时由调用方重试。

    刻意把「建连」与「认证」拆成两段：网络抖动可重试；认证被拒重试只会
    加速邮箱风控锁定，而且必须让服务端真实的 5xx 响应码暴露出来。
    """
    if cfg.use_ssl:
        smtp = smtplib.SMTP_SSL(cfg.host, cfg.port, timeout=30)
    else:
        smtp = smtplib.SMTP(cfg.host, cfg.port, timeout=30)
    try:
        smtp.ehlo_or_helo_if_needed()
        if not cfg.use_ssl and cfg.use_tls and smtp.has_extn("starttls"):
            smtp.starttls()
            smtp.ehlo()
    except BaseException:
        _close_quietly(smtp)
        raise
    return smtp


def _authenticate(smtp: smtplib.SMTP, cfg: MailConfig) -> None:
    """认证一次，让服务端真实的 535 原样抛出；绝不换机制、绝不重试。

    smtplib.login() 会依次尝试 CRAM-MD5 / PLAIN / LOGIN，并吞掉中间的
    SMTPAuthenticationError、只抛 last_exception。Gmail 在第一次
    「535 5.7.8 Username and Password not accepted」后立刻关闭连接，
    于是第二次 AUTH 抛出 SMTPServerDisconnected，把真正的 535 覆盖掉；
    上层便误判成可重试的瞬时网络故障（白等 5s / 10s / 3 次）。
    这里把服务端声明的机制收敛到一种，让 535 直接落到调用方。
    """
    auths = (smtp.esmtp_features.get("auth") or "").split()
    preferred = [m for m in ("CRAM-MD5", "PLAIN", "LOGIN") if m in auths]
    if preferred:
        # 只保留一种机制：login() 就不会在 535 之后再发第二次 AUTH。
        smtp.esmtp_features["auth"] = preferred[0]
    smtp.login(cfg.username, cfg.password)


def send_mail(cfg: MailConfig, subject: str, html_body: str,
              attachments: Sequence[Path] = ()) -> None:
    # Gmail API OAuth2 通道（email.provider = gmail_api）：凭据刷新 / 投递由
    # 统一模块负责，下面整段 SMTP 建连重试逻辑完全不参与。
    # 不重试投递，避免半途失败时重复发信。
    if cfg.gmail is not None:
        if not cfg.to:
            raise ValueError("收件人列表为空，请检查 sce/config.yml 的 email.to")
        msg = build_message(cfg, subject, html_body, attachments)
        recipients = list(cfg.to) + list(cfg.cc)
        log.info("sending mail via Gmail API to %s, attachments=%s",
                 recipients, [Path(a).name for a in attachments])
        message_id = send_raw_message(cfg.gmail, msg.as_bytes())
        log.info("mail sent via Gmail API: %s id=%s", subject, message_id)
        return

    _validate(cfg)
    msg = build_message(cfg, subject, html_body, attachments)

    recipients = list(cfg.to) + list(cfg.cc)
    log.info("sending mail to %s, attachments=%s", recipients, [Path(a).name for a in attachments])

    # 只有「建连」阶段重试：这一阶段失败一定没发出去，重试不会重复投递。
    # 「认证」与「投递」都不重试：认证被拒重试只会加速风控锁定，投递半途
    # 失败时无法判断服务端是否已收下、重试可能发两封。
    smtp = None
    last: Exception | None = None
    for attempt in range(1, _CONNECT_ATTEMPTS + 1):
        try:
            smtp = _connect(cfg)
            break
        except (smtplib.SMTPException, OSError) as exc:
            last = exc
            if attempt >= _CONNECT_ATTEMPTS:
                break
            wait = _CONNECT_WAIT * attempt
            log.warning("邮件连接失败（第 %d/%d 次，%s: %s），%d 秒后重试",
                        attempt, _CONNECT_ATTEMPTS, type(exc).__name__, exc, wait)
            time.sleep(wait)

    if smtp is None:
        raise RuntimeError(
            f"邮件连接失败（已重试 {_CONNECT_ATTEMPTS} 次）：{type(last).__name__}: {last}"
        ) from last

    # 认证失败一律立即终止，并把服务端真实响应码写进异常，避免再出现
    # 「535 被显示成 Connection unexpectedly closed」这种误导性报错。
    try:
        _authenticate(smtp, cfg)
    except smtplib.SMTPAuthenticationError as exc:
        _close_quietly(smtp)
        raise RuntimeError(
            f"邮件登录被拒（{exc.smtp_code} {server_text(exc)}）。"
            f"当前配置：{password_hint(cfg)}。"
            "排查顺序：① 检查是否有同名系统环境变量覆盖了本机 .env"
            "（--wms-check 会给出凭据来源冲突告警；.env 不覆盖已存在的环境变量）；"
            "② .env 里的 SMTP_PASSWORD 是否为应用专用密码/授权码"
            "（不是登录密码，Gmail 应用密码为 16 位且不含空格）；"
            "③ 邮箱是否已开启 SMTP 服务、两步验证与应用密码是否已被撤销；"
            "④ 若连续失败多次，邮箱服务商可能临时锁定，等 15–30 分钟再试"
        ) from exc
    except (smtplib.SMTPException, OSError) as exc:
        _close_quietly(smtp)
        raise RuntimeError(
            f"邮件认证阶段异常（{type(exc).__name__}: {exc}）。"
            "若服务端在 AUTH 后立即断开，通常是账号/口令被拒（Gmail 535 5.7.8）"
            "或风控限流；同样先检查同名系统环境变量是否覆盖了 .env。认证失败不会重试。"
        ) from exc

    try:
        smtp.send_message(msg, to_addrs=recipients)
    finally:
        try:
            smtp.quit()
        except Exception:  # noqa: BLE001
            _close_quietly(smtp)
    log.info("mail sent: %s", subject)


def build_html(title: str, biz_date: str, summary: dict[str, int], notes: Sequence[str] = ()) -> str:
    """邮件正文：各 Sheet 行数概览 + 备注。

    2026-11-12 起日报正文改用 `mail/daily_body.py::build_daily_mail_body()`
    （按仓库汇总的三节数据型正文，含明细表）；本函数保留作「只要行数、不要明细」
    的极简摘要/回退用途，当前没有调用点。
    """
    rows = "".join(
        f'<tr><td style="padding:6px 12px;border-bottom:1px solid #e3e8ef;">{name}</td>'
        f'<td style="padding:6px 12px;border-bottom:1px solid #e3e8ef;text-align:right;">{cnt}</td></tr>'
        for name, cnt in summary.items()
    )
    note_html = "".join(f"<li>{n}</li>" for n in notes)
    return f"""<html><body style="font-family:'Microsoft YaHei',Arial,sans-serif;color:#1a1a1a;">
<h2 style="color:#1F3864;margin:0 0 4px 0;">{title}</h2>
<p style="color:#5A6472;margin:0 0 16px 0;">统计日期：{biz_date}　|　时区：Asia/Muscat (UTC+4)</p>
<table style="border-collapse:collapse;font-size:14px;min-width:360px;">
<tr><th style="text-align:left;padding:8px 12px;background:#2F5597;color:#fff;">报表</th>
<th style="text-align:right;padding:8px 12px;background:#2F5597;color:#fff;">数据行数</th></tr>
{rows}
</table>
{f'<ul style="color:#5A6472;font-size:13px;margin-top:16px;">{note_html}</ul>' if note_html else ''}
<p style="color:#8C96A3;font-size:12px;margin-top:20px;">本邮件由系统自动发送，请勿直接回复。</p>
</body></html>"""
