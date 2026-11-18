"""
邮件发送模块 — SMTP 邮件发送封装
"""
import logging
import os
import re
import smtplib
from datetime import datetime
from email.mime.application import MIMEApplication
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from html import unescape as html_lib_unescape
from typing import List, Optional

from sce.mail.gmail_client import (
    check_credentials,
    load_gmail_config,
    send_raw_message,
)

logger = logging.getLogger(__name__)


class MailSender:
    """SMTP 邮件发送器"""

    def __init__(self, config: dict):
        self.smtp_host = config.get("smtp_host", "")
        self.smtp_port = int(config.get("smtp_port", 587))
        self.smtp_user = config.get("smtp_user", "")
        self.smtp_password = config.get("smtp_password", "")
        self.use_tls = config.get("use_tls", True)
        self.use_ssl = config.get("use_ssl", False)
        self.from_address = config.get("from_address", self.smtp_user)
        # 兜底用 `or []` 而非 get(key, [])：YAML 里写成 `cc:`（空值）时解析为 None，
        # dict.get 的默认值不生效，send_report 里 `for x in cc_list` 会直接 TypeError。
        self.to_list: List[str] = config.get("to") or []
        self.cc_list: List[str] = config.get("cc") or []
        self.subject_template = config.get("subject_template", "[仓库日报] 运营统计日报 - {date}")
        # email.provider = gmail_api 时走统一 Gmail API OAuth2 通道；
        # 为 None 时保留原 smtplib 逻辑（回退用）。
        self.gmail = load_gmail_config(config)

    def send_report(
        self,
        attachment_path: str,
        report_date: Optional[str] = None,
        extra_body: Optional[str] = None,
        to_override: Optional[List[str]] = None,
        cc_override: Optional[List[str]] = None,
        subject_template: Optional[str] = None,
        body_override: Optional[str] = None,
        body_is_html: bool = False,
    ) -> bool:
        """
        发送报表邮件

        Args:
            attachment_path: Excel 附件路径
            report_date: 报表日期，默认今天。周报传 "2026-10-19 ~ 2026-10-25"
                         这样的区间字符串（会原样填进 {date} 占位符）
            extra_body: 额外邮件正文内容
            to_override: 临时指定收件人列表（覆盖 config 中的 to）
            cc_override: 临时指定抄送列表（覆盖 config 中的 cc）
            subject_template: 主题模板，覆盖 config 中的 subject_template。
                              日报不传（用配置里的），周报传 "[物流运营周报] {date}"
            body_override: 完全替换邮件正文（周报用），不传则用内置日报正文
            body_is_html: body_override 是否为 HTML（日报五节数据表用）。
                          为 True 时按 multipart/alternative 发送：纯文本回退 + HTML 正文。

        Returns:
            发送是否成功
        """
        if not report_date:
            report_date = datetime.now().strftime("%Y-%m-%d")

        if not os.path.exists(attachment_path):
            logger.error(f"Attachment not found: {attachment_path}")
            return False

        # 收件人：优先使用调用方指定的，否则用配置
        to_list = [x for x in (to_override or self.to_list) if x]
        cc_list = [x for x in (cc_override if cc_override is not None else self.cc_list) if x]

        if not to_list:
            logger.error("No recipients configured")
            return False

        # 构建邮件
        msg = MIMEMultipart()
        msg["From"] = self.from_address
        msg["To"] = ", ".join(to_list)
        if cc_list:
            msg["Cc"] = ", ".join(cc_list)

        subject = (subject_template or self.subject_template).format(date=report_date)
        msg["Subject"] = subject

        # 邮件正文
        if body_override and body_is_html:
            # HTML 正文 + 纯文本回退（老客户端 / 反垃圾策略更友好）
            # 纯文本部分由 HTML 反推，保证两种形态内容一致（不再回落到旧中文模板）
            alt = MIMEMultipart("alternative")
            alt.attach(MIMEText(self._html_to_text(body_override), "plain", "utf-8"))
            alt.attach(MIMEText(body_override, "html", "utf-8"))
            msg.attach(alt)
        else:
            body = body_override if body_override else self._build_body(report_date, extra_body)
            msg.attach(MIMEText(body, "plain", "utf-8"))

        # 附件
        filename = os.path.basename(attachment_path)
        with open(attachment_path, "rb") as f:
            attachment = MIMEApplication(f.read(), _subtype="vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        attachment.add_header(
            "Content-Disposition",
            f"attachment; filename=\"{filename}\"",
        )
        msg.attach(attachment)

        # Gmail API OAuth2 通道：provider=gmail_api 时优先，下面的 SMTP 段不执行。
        # 刻意不重试投递：半途失败时无法确认服务端是否已收下，重试可能发两封。
        if self.gmail is not None:
            try:
                message_id = send_raw_message(self.gmail, msg.as_bytes())
                logger.info(
                    "Email sent via Gmail API: id=%s subject='%s', "
                    "to=%d, cc=%d, attachment=%s",
                    message_id, subject, len(to_list), len(cc_list), filename,
                )
                return True
            except Exception as e:
                logger.error("Gmail API send failed: %s", e)
                return False

        # SMTP 发送（provider=smtp 回退分支）
        for attempt in range(1, 4):
            try:
                if self.use_ssl:
                    server = smtplib.SMTP_SSL(self.smtp_host, self.smtp_port, timeout=60)
                else:
                    server = smtplib.SMTP(self.smtp_host, self.smtp_port, timeout=60)

                if self.use_tls:
                    server.starttls()

                if self.smtp_user and self.smtp_password:
                    server.login(self.smtp_user, self.smtp_password)

                recipients = to_list + cc_list
                server.sendmail(self.from_address, recipients, msg.as_string())
                server.quit()

                logger.info(
                    f"Email sent successfully: subject='{subject}', "
                    f"to={len(to_list)}, cc={len(cc_list)}, "
                    f"attachment={filename}"
                )
                return True

            except Exception as e:
                logger.warning(f"Email send attempt {attempt} failed: {e}")
                if attempt == 3:
                    logger.error(f"Email send failed after 3 attempts: {e}")
                    return False

        return False

    @staticmethod
    def _html_to_text(body: str) -> str:
        """把 HTML 正文压成可读纯文本，作为 multipart/alternative 的 text/plain 部分。

        只做去标签 + 实体反转义 + 空行压缩，表格按「单元格用 | 分隔、行换行」铺平，
        保证不支持 HTML 的客户端也能看到同样的数字。
        """
        text = re.sub(r"(?is)<(script|style)[^>]*>.*?</\1>", "", body)
        text = re.sub(r"(?i)<br\s*/?>", " ", text)
        text = re.sub(r"(?i)</t[dh]>", " | ", text)
        text = re.sub(r"(?i)</tr>", "\n", text)
        text = re.sub(r"(?i)</(div|p|h2|h3|table)>", "\n", text)
        text = re.sub(r"<[^>]+>", "", text)
        text = html_lib_unescape(text)
        lines = [ln.rstrip() for ln in text.splitlines()]
        out, blank = [], False
        for ln in lines:
            ln = ln.strip(" |").strip()
            if not ln:
                if not blank and out:
                    out.append("")
                blank = True
                continue
            out.append(ln)
            blank = False
        return "\n".join(out).strip() + "\n"

    def _build_body(self, report_date: str, extra_body: Optional[str] = None) -> str:
        """构建邮件正文"""
        lines = [
            "各位同事，",
            "",
            f"附件为 {report_date} 仓库运营统计日报，数据统计口径如下：",
            "- 今日 / 本周 / 上周 / 本月 / 上月",
            "- 按品牌维度拆分",
            "- 含近 12 个月月度统计与日均指标",
            "",
            "数据来源：DWD_Outbound（单据类型 9123000、9123008）",
            f"生成时间：{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}",
            "",
        ]
        if extra_body:
            lines.append(extra_body)
            lines.append("")
        lines.append("如有疑问请联系数据团队。")
        return "\n".join(lines)

    def test_connection(self) -> bool:
        """只读体检：Gmail 校验 OAuth 凭据（不发信）；SMTP 校验建连（不登录）。"""
        if self.gmail is not None:
            try:
                info = check_credentials(self.gmail)
                logger.info("Gmail credentials OK: user=%s scopes=%s",
                            info["email"], info["scope"])
                return True
            except Exception as e:
                logger.error("Gmail credential check failed: %s", e)
                return False
        try:
            if self.use_ssl:
                server = smtplib.SMTP_SSL(self.smtp_host, self.smtp_port, timeout=60)
            else:
                server = smtplib.SMTP(self.smtp_host, self.smtp_port, timeout=60)
            if self.use_tls:
                server.starttls()
            server.quit()
            logger.info("SMTP connection test passed")
            return True
        except Exception as e:
            logger.error(f"SMTP connection test failed: {e}")
            return False
