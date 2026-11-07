# -*- coding: utf-8 -*-
"""
项目统一入口 -- 单一进程调度「数据同步」+「报表」全部任务
在 PyCharm 中直接运行此文件 (Shift+F10) 即可启动常驻调度。

调度引擎: schedule 库 (sce/run.py), 不再有第二个 APScheduler 进程。

用法:
  python main.py                       常驻调度 (17 条: 13 个同步服务 + 4 个报表任务)
  python main.py --list                列出服务 / 报表任务 / 调度计划
  python main.py --service DWD_Outbound        手动执行单个同步服务
  python main.py --all                 手动执行所有 enabled 同步服务
  python main.py --report daily        手动生成日报
  python main.py --report weekly       手动生成周报
  python main.py --report daily --no-email     只生成 Excel, 不发邮件

调度时间统一在 sce/run.py 的 SCHEDULE_CONFIG 中配置。

凭据: 数据库口令与邮箱授权码已明文写在 sce/config.yml 的
  database.password / email.smtp_password, 启动时无需设置环境变量。
  该文件含明文口令, 请限制访问权限, 不要提交到公开版本库。
"""
import sys
import os

# 确保项目根目录在 sys.path 中
PROJECT_ROOT = os.path.dirname(os.path.abspath(__file__))
if PROJECT_ROOT not in sys.path:
    sys.path.insert(0, PROJECT_ROOT)

from sce.run import main

if __name__ == "__main__":
    main()
