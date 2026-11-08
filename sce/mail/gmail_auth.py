# -*- coding: utf-8 -*-
"""一次性 OAuth 授权：生成 / 重建 gmail_token.json（兜底工具，不参与日常调度）。

使用场景：
  - 首次接入 Gmail 发信；
  - token 被撤销、refresh_token 过期（同意屏幕仍是「测试」状态时 7 天过期）；
  - 更换了 client_secret 导致 client_id 不匹配。

用法（在能打开浏览器的本机执行，只需一次）：
    .venv/Scripts/python.exe -m sce.mail.gmail_auth
    .venv/Scripts/python.exe -m sce.mail.gmail_auth --config D:/path/to/config.yml

authorization 走 http://localhost 回环端口，与 client_secret 中
installed.redirect_uris = ["http://localhost"] 一致；prompt=consent +
access_type=offline 确保每次都能拿到 refresh_token。
"""
from __future__ import annotations

import argparse
import sys
from pathlib import Path

from sce import config as app_config
from sce.mail import gmail_client as gc


def run_auth(config_path: str | None = None) -> Path:
    raw = app_config.load_config(config_path)
    email_cfg = raw.get("email") or {}
    if not gc.is_gmail(email_cfg):
        raise SystemExit(
            "当前 config.yml 的 email.provider 不是 gmail_api，无需 OAuth 授权。")
    cfg = gc.load_gmail_config(email_cfg)
    assert cfg is not None

    if not cfg.client_secret_file.exists():
        raise SystemExit(f"找不到 client_secret：{cfg.client_secret_file}")

    try:
        from google_auth_oauthlib.flow import InstalledAppFlow
    except ImportError as exc:
        raise SystemExit(
            "缺少 google-auth-oauthlib，请先执行 pip install -r requirements.txt"
        ) from exc

    flow = InstalledAppFlow.from_client_secrets_file(
        str(cfg.client_secret_file), list(cfg.scopes))
    creds = flow.run_local_server(
        port=0,
        prompt="consent",
        access_type="offline",
        authorization_prompt_message="请在浏览器中登录并授权 Gmail 发信…",
        success_message="授权完成，可以关闭本页。",
    )
    cfg.token_file.parent.mkdir(parents=True, exist_ok=True)
    cfg.token_file.write_text(creds.to_json(), encoding="utf-8")
    return cfg.token_file


def main() -> None:
    p = argparse.ArgumentParser(description="Gmail OAuth2 一次性授权")
    p.add_argument("--config", default=None,
                   help="显式指定 config.yml；默认用 sce/config.yml")
    args = p.parse_args()
    token = run_auth(args.config)
    print(f"token 已写入：{Path(token).resolve()}")
    print("授权完成。可用 --wms-check 或 --test-email 做只读体检。")


if __name__ == "__main__":
    sys.exit(main())
