# -*- coding: utf-8 -*-
"""
sce 统一配置加载器 -- 全项目唯一配置源 sce/config.yml

同步引擎 (sce.engine) 与报表子系统 (sce.order_inventory) 共用本模块, 保证:
  1) 配置文件定位一致
       开发模式 : sce/config.yml (与本文件同目录)
       打包模式 : exe 同级目录的 config.yml
  2) 统一用 PyYAML 解析 (合并后的配置含 sheets 列表, 旧的简易解析器不支持)
  3) 配置与凭据分离: config.yml 只写 ${DB_PASSWORD} / ${SMTP_PASSWORD} 占位符,
     真实值由本机 .env 注入 (不入库), 也可直接用系统环境变量覆盖。
     .env 由本模块在 load_config() 时自动加载, 全程只读一次且不覆盖已有环境变量。
  4) 产物相对路径 (report/weekly.output_dir / logging.file / wms_daily.output_dir)
     统一以 sce.paths.artifacts_dir() 为基准: 开发 sce/output/, 打包 exe 同级 output/

安全约定:
  - config.yml 是可提交模板, 不含任何口令 / 密钥 / token;
  - .env / .env.* / credentials.json / gmail_*.json 一律由 .gitignore 忽略,
    绝不提交、绝不打进 exe;
  - .env 查找顺序: app_dir/.env -> app_dir 父目录/.env -> 当前工作目录/.env,
    即开发态读项目根 .env, 打包态读 exe 同级 .env。

环境 profile (dev / prod) -- 2026-11-18 新增
--------------------------------------------
config.yml 是**基准配置**, 描述生产环境; 差异用同目录的覆盖层
``config.<profile>.yml`` 表达, 加载时深合并到基准之上:

    config.yml                     基准 (prod 口径, 可提交)
    config.dev.yml                 仅写与生产不同的键 (如 database.host)
    config.<其它名>.yml            同理, 便于临时连某个库排查

profile 由 ``SCE_ENV`` 环境变量决定, 命令行 ``--env dev`` 会在 import
engine **之前**把它写进环境变量 (engine 在模块级就调用 load_config)。
不设或设为 prod / production 时不加载任何覆盖层, 行为与旧版完全一致。

合并规则: dict 递归合并, list 与标量整体替换 (不做元素级合并)。
指定了 profile 但对应覆盖层文件不存在 -> 直接抛 FileNotFoundError,
**绝不静默回落生产库** (否则 --env dev 会拿生产库当测试库跑)。
"""
import os
import re
import sys
from pathlib import Path
from typing import List, Optional, Set

import yaml

try:
    from sce import paths as _paths
except ImportError:  # 兼容以顶层模块方式 import config 的老用法 (见 engine.py)
    import paths as _paths

_ENV_PATTERN = re.compile(r"\$\{([A-Za-z_][A-Za-z0-9_]*)\}")
_KEY_PATTERN = re.compile(r"[A-Za-z_][A-Za-z0-9_]*")

# 最近一次 load_config 中未能解析到的 ${ENV_VAR} 名
UNRESOLVED: Set[str] = set()

# ---- 环境 profile -----------------------------------------------------------
# 默认 prod: 不设 SCE_ENV 时行为与旧版完全一致 (只读 config.yml, 无覆盖层)。
DEFAULT_PROFILE = "prod"
# 这些值视为「生产 / 不覆盖」, 不加载 config.<name>.yml
_NO_OVERRIDE_PROFILES = {"", "prod", "production"}
# 最近一次 load_config 的 profile 快照 (仅诊断用, 不含任何口令)
_PROFILE_INFO: dict = {"profile": DEFAULT_PROFILE, "base": "", "override": "",
                       "same_db": False, "loaded": []}

_DOTENV_LOADED = False
_DOTENV_FILES: List[str] = []
# 与 .env 值不一致、因而被「系统环境变量优先」顶掉的同名键名。
# 只存键名, 绝不存值 -- 供 --wms-check / 常驻调度启动自检显性告警。
_DOTENV_CONFLICTS: Set[str] = set()


def dotenv_candidates() -> List[Path]:
    """本机 .env 的查找顺序 (开发: sce/ -> 项目根 -> cwd; 打包: exe 同级 -> cwd)。

    打包态**不再**上探 ``base.parent``：exe 同级目录的父级通常是开发者的项目根，
    那里的 .env 属于另一套部署（且值往往与 dist/.env 不同）。把它排进候选链会
    先入为主地判出「凭据来源冲突」，更糟的是在 dist/.env 缺失时静默用开发口令
    顶替，把发信失败伪装成「口令明明是对的」。
    """
    base = _paths.app_dir(__file__)
    seq: List[Path] = [base / ".env"]
    if not _paths.is_frozen():
        seq.append(base.parent / ".env")
    seq.append(Path.cwd() / ".env")

    out: List[Path] = []
    for p in seq:
        try:
            rp = p.resolve()
        except OSError:
            continue
        if rp not in out:
            out.append(rp)
    return out


def dotenv_files() -> List[str]:
    """本次实际读到过的 .env 路径 (仅诊断用, 不含任何值)。"""
    return list(_DOTENV_FILES)


def dotenv_conflicts() -> Set[str]:
    """与 .env 值不一致的同名系统环境变量键名集合 (仅键名, 不含任何值)。

    出现在这里意味着 .env 里的值并未生效, 当前用的是系统环境变量。典型症状:
    .env 的口令明明是对的, 发信却报 535 / Connection unexpectedly closed。
    """
    return set(_DOTENV_CONFLICTS)


def _load_dotenv() -> None:
    """把本机 .env 注入 os.environ; 只读一次, 不覆盖已存在的非空环境变量。

    标准库实现, 不引入 python-dotenv 依赖。支持 KEY=VALUE / export KEY=VALUE /
    单双引号 / # 注释; 值内不做 ${...} 展开。读取失败时静默跳过, 由后续
    unresolved_vars() 与常驻调度启动自检给出明确报错。

    「系统环境变量优先」是既定约定, 便于运维显式覆盖; 但陈旧的残留变量会
    悄悄顶掉 .env 里的真实凭据, 且报错只显示认证被拒, 极难定位。因此这里
    在值不一致时登记键名 (绝不登记值), 由 dotenv_conflicts() 显性告警。
    """
    global _DOTENV_LOADED, _DOTENV_FILES
    if _DOTENV_LOADED:
        return
    _DOTENV_LOADED = True
    for path in dotenv_candidates():
        if not path.is_file():
            continue
        try:
            lines = path.read_text(encoding="utf-8-sig").splitlines()
        except (OSError, UnicodeError):
            continue
        _DOTENV_FILES.append(str(path))
        for raw in lines:
            line = raw.strip()
            if not line or line.startswith("#"):
                continue
            if line.startswith("export "):
                line = line[7:].lstrip()
            if "=" not in line:
                continue
            key, val = line.split("=", 1)
            key = key.strip()
            if not _KEY_PATTERN.fullmatch(key):
                continue
            val = val.strip()
            if len(val) >= 2 and val[0] == val[-1] and val[0] in ("'", '"'):
                val = val[1:-1]
            else:
                val = re.split(r"\s+#", val, maxsplit=1)[0].rstrip()
            existing = os.environ.get(key)
            if not existing:
                os.environ[key] = val
            elif existing != val:
                _DOTENV_CONFLICTS.add(key)


def default_config_path() -> str:
    """返回唯一配置文件路径 (开发: sce/config.yml; 打包: exe 同级 config.yml)。"""
    return str(_paths.app_dir(__file__) / "config.yml")


def current_profile() -> str:
    """当前环境标识 (SCE_ENV 环境变量, 小写; 未设则为 prod)。

    只认环境变量而不读命令行: ``sce/engine.py`` 在**模块级**就调用
    load_config(), 命令行参数那时还没解析。``sce/run.py`` 会在 import
    engine 之前先把 ``--env`` 写进 ``SCE_ENV``。
    """
    raw = (os.environ.get("SCE_ENV") or "").strip().lower()
    return raw or DEFAULT_PROFILE


def profile_config_path(profile: Optional[str] = None,
                        base_dir: Optional[str] = None) -> Optional[str]:
    """返回 profile 覆盖层路径; prod/空 返回 None (表示不加载覆盖层)。

    覆盖层固定命名为 ``config.<profile>.yml``, 与基准 config.yml 同目录,
    便于「一个目录 = 一套部署」。
    """
    name = (profile or current_profile()).strip().lower()
    if name in _NO_OVERRIDE_PROFILES:
        return None
    base = base_dir or os.path.dirname(default_config_path())
    return os.path.join(base, f"config.{name}.yml")


def profile_info() -> dict:
    """最近一次 load_config 的 profile 快照 (供启动横幅 / 体检展示)。

    返回键: profile 环境名, base 基准配置路径, override 覆盖层路径(可为空),
    same_db 覆盖层是否与基准连同一个库 (true 说明 dev 仍指向生产, 需告警),
    loaded 实际加载过的文件列表。
    """
    return dict(_PROFILE_INFO)


def _deep_merge(base, override):
    """深合并: dict 递归, list 与标量整体替换 (不做元素级合并)。

    list 整体替换是刻意的: ``email.to`` / ``sheets`` 这类列表若做元素级合并,
    覆盖层删不掉基准里的条目, 会出现「dev 想只发给自己却仍然发给 12 个人」。
    """
    if not isinstance(base, dict) or not isinstance(override, dict):
        return override
    out = dict(base)
    for key, val in override.items():
        if key in out and isinstance(out[key], dict) and isinstance(val, dict):
            out[key] = _deep_merge(out[key], val)
        else:
            out[key] = val
    return out


def unresolved_vars() -> Set[str]:
    """返回最近一次 load_config 中未能解析到的 ${ENV_VAR} 名集合。"""
    return set(UNRESOLVED)


def _resolve_env(obj):
    """递归替换 ${ENV_VAR}; 未设置时保留占位符原文并登记到 UNRESOLVED。

    config.yml 的 database.password / email.smtp_password 就是
    ${DB_PASSWORD} / ${SMTP_PASSWORD}, 由 load_config() 先加载 .env
    再调用本函数完成注入; 环境变量缺失时原样保留, 便于启动自检报错。
    """
    if isinstance(obj, str):
        def _sub(m):
            key = m.group(1)
            val = os.environ.get(key)
            if val:
                return val
            UNRESOLVED.add(key)
            return m.group(0)
        return _ENV_PATTERN.sub(_sub, obj)
    if isinstance(obj, dict):
        return {k: _resolve_env(v) for k, v in obj.items()}
    if isinstance(obj, list):
        return [_resolve_env(v) for v in obj]
    return obj


def _abs(path: str, base_dir: str) -> str:
    """相对路径 -> 绝对路径 (统一走 sce.paths.abs_path, 消除重复实现)。"""
    return _paths.abs_path(path, base_dir)


def load_config(config_path: Optional[str] = None,
                base_dir: Optional[str] = None,
                resolve_paths: bool = True,
                profile: Optional[str] = None) -> dict:
    """
    加载统一配置。

    Args:
        config_path   : 显式指定配置文件; None 时用 default_config_path()。
                        相对路径依次尝试 base_dir -> 当前工作目录 ->
                        默认配置所在目录, 兼容 --config config.yml 这类写法。
        base_dir      : 显式 --config 相对路径的候选基准 (报表模块目录)；
                        同步引擎调用时不需要, 传 None 即可。
        resolve_paths : 是否把 report/weekly.output_dir 与 logging.file
                        解析为绝对路径，基准统一为 sce.paths.artifacts_dir()
                        (仅报表侧需要)。
        profile       : 环境标识 (dev / 任意名); None 时取 current_profile()
                        (即 SCE_ENV 环境变量)。prod/空 不加载覆盖层。

    Returns:
        配置 dict (口令为 .env / 环境变量注入后的真实值; 未解析的占位符原样保留)。
    """
    global UNRESOLVED, _PROFILE_INFO
    UNRESOLVED = set()
    _load_dotenv()

    if config_path:
        if os.path.isabs(config_path):
            path = config_path
        else:
            # 相对路径: 调用方基准 -> 当前工作目录 -> 默认配置所在目录
            # (报表 BASE_DIR 是 sce/order_inventory/, 而唯一配置在 sce/, 故需回退)
            candidates = []
            for base in (base_dir, os.getcwd(), os.path.dirname(default_config_path())):
                if not base:
                    continue
                p = os.path.normpath(os.path.join(base, config_path))
                if p not in candidates:
                    candidates.append(p)
            path = next((p for p in candidates if os.path.isfile(p)), candidates[0])
    else:
        path = default_config_path()

    if not os.path.exists(path):
        raise FileNotFoundError(f"Config file not found: {path}")

    with open(path, "r", encoding="utf-8") as f:
        cfg = yaml.safe_load(f) or {}

    # ---- 环境覆盖层: config.<profile>.yml 深合并到基准 config.yml 之上 ----
    prof = (profile or current_profile()).strip().lower() or DEFAULT_PROFILE
    ov_path = profile_config_path(prof, os.path.dirname(os.path.abspath(path)))
    same_db = False
    if ov_path:
        if not os.path.isfile(ov_path):
            # 绝不静默回落: --env dev 找不到覆盖层时若继续用基准配置,
            # 就是把生产库当测试库跑, 且没有任何提示。
            raise FileNotFoundError(
                f"环境 profile '{prof}' 的覆盖配置不存在: {ov_path}\n"
                f"  可选: 新建该文件 (只写与 {os.path.basename(path)} 不同的键), "
                f"或改用 --env prod 连生产库。"
            )
        with open(ov_path, "r", encoding="utf-8") as f:
            override = yaml.safe_load(f) or {}
        if not isinstance(override, dict):
            raise ValueError(f"覆盖配置格式错误 (顶层必须是 mapping): {ov_path}")
        base_host = str((cfg.get("database") or {}).get("host") or "").strip()
        cfg = _deep_merge(cfg, override)
        new_host = str((cfg.get("database") or {}).get("host") or "").strip()
        # 覆盖层没改库地址 = 仍是生产库。启动横幅会显性告警, 避免「以为在测试」。
        same_db = bool(base_host) and base_host == new_host
        _PROFILE_INFO = {"profile": prof, "base": path, "override": ov_path,
                         "same_db": same_db, "loaded": [path, ov_path]}
    else:
        _PROFILE_INFO = {"profile": prof, "base": path, "override": "",
                         "same_db": False, "loaded": [path]}

    # 凭据注入: .env 已在上面加载, 这里把 config.yml 的 ${...} 换成真实值。
    cfg = _resolve_env(cfg) or {}

    if resolve_paths:
        # 日志与全部报表产物共用唯一基准 sce.paths.artifacts_dir()，
        # 不再按调用方的 base_dir 解析，避免两套报表产物散落到不同包目录。
        # 绝对值配置仍优先保留（_paths.abs_path 遇到绝对路径原样返回）。
        art = str(_paths.artifacts_dir())
        report_cfg = cfg.get("report") or {}
        report_cfg["output_dir"] = _paths.abs_path(
            report_cfg.get("output_dir") or ".", art
        )
        weekly_cfg = cfg.get("weekly") or {}
        weekly_cfg["output_dir"] = (
            _paths.abs_path(weekly_cfg["output_dir"], art)
            if weekly_cfg.get("output_dir") else report_cfg["output_dir"]
        )
        log_cfg = cfg.get("logging") or {}
        log_cfg["file"] = _paths.abs_path(log_cfg.get("file") or "report.log", art)

    return cfg
