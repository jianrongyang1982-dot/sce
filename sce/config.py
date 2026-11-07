# -*- coding: utf-8 -*-
"""
sce 统一配置加载器 -- 全项目唯一配置源 sce/config.yml

同步引擎 (sce.engine) 与报表子系统 (sce.order_inventory) 共用本模块, 保证:
  1) 配置文件定位一致
       开发模式 : sce/config.yml (与本文件同目录)
       打包模式 : exe 同级目录的 config.yml
  2) 统一用 PyYAML 解析 (合并后的配置含 sheets 列表, 旧的简易解析器不支持)
  3) 凭据直接以明文写在 config.yml 的 database.password / email.smtp_password,
     不再需要环境变量注入; ${ENV_VAR} 替换逻辑仅作向后兼容保留, 对明文无副作用
  4) 产物相对路径 (report/weekly.output_dir / logging.file / wms_daily.output_dir)
     统一以 sce.paths.artifacts_dir() 为基准: 开发 sce/output/, 打包 exe 同级 output/

注意: config.yml 含明文口令, 应限制文件访问权限, 不要提交到公开版本库。
"""
import os
import re
import sys
from typing import Optional, Set

import yaml

try:
    from sce import paths as _paths
except ImportError:  # 兼容以顶层模块方式 import config 的老用法 (见 engine.py)
    import paths as _paths

_ENV_PATTERN = re.compile(r"\$\{([A-Za-z_][A-Za-z0-9_]*)\}")

# 最近一次 load_config 中未解析到的 ${ENV_VAR} 名 (兼容保留; 当前明文配置恒为空)
UNRESOLVED: Set[str] = set()


def default_config_path() -> str:
    """返回唯一配置文件路径 (开发: sce/config.yml; 打包: exe 同级 config.yml)。"""
    return str(_paths.app_dir(__file__) / "config.yml")


def unresolved_vars() -> Set[str]:
    """最近一次加载中未能解析的占位符变量名集合 (明文配置下恒为空)。"""
    return set(UNRESOLVED)


def _resolve_env(obj):
    """递归替换 ${ENV_VAR}; 未设置时保留占位符原文并登记到 UNRESOLVED。

    兼容保留: 当前 config.yml 的口令已改为明文, 不含 ${...}, 本函数对配置无影响。
    若以后有人重新引入占位符, 原有行为仍可用。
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
                resolve_paths: bool = True) -> dict:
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

    Returns:
        配置 dict (口令为 config.yml 中的明文; 若含 ${...} 则兼容替换为环境变量)。
    """
    global UNRESOLVED
    UNRESOLVED = set()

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

    # 兼容层: 当前配置为明文, 不含 ${...}, 此调用等价于原样返回。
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
