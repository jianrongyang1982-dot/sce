# -*- coding: utf-8 -*-
"""统一发信通道。

顶层 email 段的 provider 决定走哪条路：
  - ``gmail_api``：Google OAuth2 + Gmail API（本项目当前使用），见 gmail_client
  - ``smtp``     ：传统 smtplib 口令登录（保留作回退），见各报表模块内的原实现

Google 依赖一律延迟导入，模块顶层不 import google.*，保证未安装依赖时
配置加载 / --list / 报表生成等不涉及发信的路径仍可正常工作。
"""
from sce.mail.gmail_client import (  # noqa: F401
    GMAIL_SEND_SCOPE,
    GmailConfig,
    check_credentials,
    is_gmail,
    load_gmail_config,
    send_raw_message,
)

__all__ = [
    "GMAIL_SEND_SCOPE",
    "GmailConfig",
    "is_gmail",
    "load_gmail_config",
    "send_raw_message",
    "check_credentials",
]
