# -*- coding: utf-8 -*-
"""Gmail API + OAuth2 发信通道（全项目唯一实现）。

为什么不是 SMTP：
    Gmail 不再接受账号密码登录 SMTP；本项目使用 Google Cloud 的 OAuth2
    「桌面应用」客户端凭据（client_secret）+ 一次用户授权得到的 token.json，
    之后由 refresh_token 自动续期 access_token，适合 20:00 无人值守的定时任务。

两套发送器（order_inventory / wh_operation）都调用本模块，避免各自维护
一份 OAuth 刷新逻辑；邮件 MIME 的构建仍留在各自模块，本模块只负责「把一封
已构建好的 RFC2822 消息投递出去」与「只读凭据体检」。

凭据文件位置：
    默认 sce/output/gmail_client_secret.json 与 sce/output/gmail_token.json，
    相对路径统一以 sce.paths.artifacts_dir() 解析（打包态 = exe 同级 output/）；
    可在 config.yml 的 email.gmail.* 写绝对路径覆盖。
    这两个文件含密钥/refresh_token，**不应提交版本库，也不打进 exe**。

Google 依赖一律延迟导入：未安装时只有真正发信/体检才报清晰错误，
不影响配置加载、报表生成、--list 等路径。
"""
from __future__ import annotations

import base64
import json
import urllib.parse
import urllib.request
from dataclasses import dataclass
from pathlib import Path
from typing import Any

from sce import paths as _paths

GMAIL_SEND_SCOPE = "https://www.googleapis.com/auth/gmail.send"
_MAIL_FULL_SCOPE = "https://mail.google.com/"
_PROVIDER_GMAIL = "gmail_api"
_DEFAULT_CLIENT_SECRET = "gmail_client_secret.json"
_DEFAULT_TOKEN = "gmail_token.json"
_TOKENINFO_URL = "https://oauth2.googleapis.com/tokeninfo"


@dataclass(frozen=True)
class GmailConfig:
    client_secret_file: Path
    token_file: Path
    scopes: tuple[str, ...]
    user_id: str = "me"

    def fingerprint(self) -> tuple:
        """供预检判断「两份邮件配置是否指向同一套凭据」。"""
        return (str(self.client_secret_file), str(self.token_file),
                tuple(self.scopes), self.user_id)


def is_gmail(email_cfg: dict | None) -> bool:
    """顶层 email.provider 是否指定 Gmail API 通道。"""
    return str((email_cfg or {}).get("provider") or "").strip().lower() == _PROVIDER_GMAIL


def load_gmail_config(email_cfg: dict | None):
    """由顶层 email 段构造 GmailConfig；provider != gmail_api 时返回 None。"""
    if not is_gmail(email_cfg):
        return None
    g = dict((email_cfg or {}).get("gmail") or {})
    scopes = tuple(g.get("scopes") or [GMAIL_SEND_SCOPE])
    return GmailConfig(
        client_secret_file=_paths.artifacts_path(
            g.get("client_secret_file") or _DEFAULT_CLIENT_SECRET),
        token_file=_paths.artifacts_path(g.get("token_file") or _DEFAULT_TOKEN),
        scopes=scopes,
        user_id=g.get("user_id") or "me",
    )


def _google():
    """延迟导入 Google 依赖，缺失时给出可直接执行的修复命令。"""
    try:
        from google.auth.transport.requests import Request
        from google.oauth2.credentials import Credentials
        from googleapiclient.discovery import build
        return Credentials, Request, build
    except ImportError as exc:  # pragma: no cover - 仅在缺依赖的环境触发
        raise RuntimeError(
            "Gmail API 依赖未安装：google-auth / google-auth-oauthlib / "
            "google-api-python-client。请在运行环境中执行 "
            "`pip install -r requirements.txt`；本项目 .venv 已装好，"
            "用 .venv/Scripts/python.exe 运行即可。"
        ) from exc


def _read_json(path: Path, label: str) -> dict:
    if not path.exists():
        raise FileNotFoundError(
            f"{label}不存在：{path}。Gmail OAuth2 需要 client_secret（客户端凭据）"
            f"与 token.json（一次浏览器授权后生成）；可用 `python -m sce.mail.gmail_auth` "
            f"重新授权，或把已有 token 放到该路径。"
        )
    try:
        return json.loads(path.read_text(encoding="utf-8"))
    except (OSError, ValueError) as exc:
        raise RuntimeError(f"{label}读取/解析失败：{path}（{exc}）") from exc


def _secret_client_id(secret: dict) -> str:
    for kind in ("installed", "web"):
        block = secret.get(kind)
        if isinstance(block, dict):
            return str(block.get("client_id") or "")
    return ""


def get_credentials(cfg: GmailConfig):
    """加载 token；过期则用 refresh_token 刷新并回写；返回可用 Credentials。

    token.json 自带的 scopes 优先于配置：已授权 token 可能是用 mail.google.com
    全能 scope 签发的，强行按 gmail.send 构造 Credentials 会造成 scope mismatch。
    """
    Credentials, Request, _ = _google()
    secret = _read_json(cfg.client_secret_file, "OAuth 客户端凭据")
    tok = _read_json(cfg.token_file, "OAuth token")

    cid = _secret_client_id(secret)
    tid = str(tok.get("client_id") or "")
    if cid and tid and tid != cid:
        raise RuntimeError(
            "token.json 的 client_id 与 client_secret 不匹配，刷新会被 Google 拒绝。\n"
            f"  token.client_id        = {tid}\n"
            f"  client_secret.client_id= {cid}\n"
            "请改用签发该 token 的 client_secret，或执行 "
            "`python -m sce.mail.gmail_auth` 用当前凭据重新授权。"
        )
    if not tok.get("refresh_token"):
        raise RuntimeError(
            f"token.json 缺少 refresh_token（{cfg.token_file}），无人值守任务无法续期。"
            "执行 `python -m sce.mail.gmail_auth` 重新授权（会带 prompt=consent）。"
        )

    scopes = list(tuple(tok.get("scopes") or ()) or cfg.scopes)
    creds = Credentials.from_authorized_user_file(str(cfg.token_file), scopes)

    if not creds.valid:
        if not (creds.expired and creds.refresh_token):
            raise RuntimeError(
                "OAuth token 已失效且无法刷新，执行 `python -m sce.mail.gmail_auth` 重新授权。"
            )
        creds.refresh(Request())
        # 合并回写，保留 token.json 原有的 scopes / 其它字段
        tok.update(json.loads(creds.to_json()))
        cfg.token_file.write_text(
            json.dumps(tok, ensure_ascii=False, indent=2), encoding="utf-8")
    return creds


def _tokeninfo(access_token: str) -> dict:
    """用 Google tokeninfo 真实校验 access_token 并取回授权邮箱与 scope。

    刻意不用 Gmail users.getProfile：gmail.send 这个最小权限 scope 不允许读
    用户资料，会稳定 403，被误判成「登录失败」。
    """
    data = urllib.parse.urlencode({"access_token": access_token}).encode("ascii")
    req = urllib.request.Request(
        _TOKENINFO_URL, data=data,
        headers={"Content-Type": "application/x-www-form-urlencoded"})
    with urllib.request.urlopen(req, timeout=15) as resp:
        return json.loads(resp.read().decode("utf-8"))


def check_credentials(cfg: GmailConfig) -> dict[str, Any]:
    """只读体检：不发信。返回授权邮箱、scope、凭据路径等信息。"""
    creds = get_credentials(cfg)
    tok = _read_json(cfg.token_file, "OAuth token")
    scopes = tuple(tok.get("scopes") or ())
    if not any(s in scopes for s in (GMAIL_SEND_SCOPE, _MAIL_FULL_SCOPE)):
        raise RuntimeError(
            "token 缺少发信权限（需 gmail.send 或 mail.google.com）。"
            f"当前 scopes={scopes}。请执行 `python -m sce.mail.gmail_auth` 重新授权。"
        )
    info = _tokeninfo(creds.token)
    return {
        "email": info.get("email") or "",
        "scope": info.get("scope") or " ".join(scopes),
        "expires_in": info.get("expires_in", ""),
        "user_id": cfg.user_id,
        "token_file": str(cfg.token_file),
        "client_secret_file": str(cfg.client_secret_file),
    }


def send_raw_message(cfg: GmailConfig, raw: bytes) -> str:
    """投递一封已构建好的 RFC2822 消息，返回 Gmail message id。"""
    _, _, build = _google()
    creds = get_credentials(cfg)
    service = build("gmail", "v1", credentials=creds, cache_discovery=False)
    body = {"raw": base64.urlsafe_b64encode(raw).decode("ascii")}
    result = service.users().messages().send(
        userId=cfg.user_id, body=body).execute()
    return str(result.get("id") or "")
