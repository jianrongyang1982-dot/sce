"""wh_operation 手工入口：--check / --dry-run / --once / --only / --no-mail。

常驻调度已统一到项目根目录 main.py -> sce.run（schedule 库），本模块只负责
一次性执行、离线出表和只读预检，不启动任何调度进程。

  python -m sce.wh_operation.cli --check       部署预检（只读）
  python -m sce.wh_operation.cli --dry-run     样例数据离线出表，不连库不发信
  python -m sce.wh_operation.cli --once        立即执行一次并发送
  python -m sce.wh_operation.cli --once --only efficiency --no-mail
"""
from __future__ import annotations

import argparse
import logging
import os
import sys
from pathlib import Path

_PROJECT_ROOT = Path(__file__).resolve().parents[2]   # wh_operation -> sce -> Project
if str(_PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(_PROJECT_ROOT))

from sce.logging_setup import setup_logging                      # noqa: E402
from sce.wh_operation.efficiency_service import run_efficiency_report  # noqa: E402
from sce.wh_operation.report_service import run_daily_report     # noqa: E402
from sce.wh_operation.sample_data import SAMPLE                  # noqa: E402
from sce.wh_operation.settings import load_settings             # noqa: E402

log = logging.getLogger(__name__)


def parse_args() -> argparse.Namespace:
    p = argparse.ArgumentParser(description="仓库运营明细日报 / 作业效率报表（sce.wh_operation）")
    p.add_argument("--config", default=None, help="唯一配置路径，默认 sce/config.yml")
    p.add_argument("--once", action="store_true", help="立即执行一次后退出")
    p.add_argument("--dry-run", action="store_true", help="用样例数据离线生成，不连库不发信")
    p.add_argument("--only", choices=["daily", "efficiency", "both"], default="both",
                   help="--once/--dry-run 时指定只跑哪一封")
    p.add_argument("--no-mail", action="store_true", help="只生成文件，不发送邮件")
    p.add_argument("--check", action="store_true",
                   help="部署预检：库连通/登录/依赖表/时区/发信，只读不发送")
    return p.parse_args()


def main() -> None:
    os.environ.setdefault("TZ", "Asia/Muscat")
    args = parse_args()

    settings = load_settings(args.config)
    setup_logging()

    if args.check:
        from sce.wh_operation.preflight import run_preflight
        report = run_preflight(settings)
        print(report.render())
        raise SystemExit(0 if report.ok else 1)

    if args.dry_run:
        log.info("dry-run 模式：使用 sample_data.py 的样例数据，不连接数据库")
        if args.only in ("daily", "both"):
            print("daily      ->", run_daily_report(settings, dry_run=True, send=False, sample=SAMPLE))
        if args.only in ("efficiency", "both"):
            print("efficiency ->", run_efficiency_report(settings, dry_run=True, send=False, sample=SAMPLE))
        return

    if args.once:
        if args.only in ("daily", "both"):
            print("daily      ->", run_daily_report(settings, send=not args.no_mail))
        if args.only in ("efficiency", "both"):
            print("efficiency ->", run_efficiency_report(settings, send=not args.no_mail))
        return

    print("常驻调度已统一到项目根目录 main.py (sce.run / schedule 库)。")
    print("本模块只提供一次性执行 / 只读预检 / 离线出表：--once / --check / --dry-run")
    print("手动执行也可： python main.py --wms-daily / --wms-efficiency")


if __name__ == "__main__":
    main()
