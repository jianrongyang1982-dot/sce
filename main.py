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

凭据: config.yml 只写 ${DB_PASSWORD} / ${SMTP_PASSWORD} 占位符, 是可提交模板。
  真实值放本机 .env (开发: 项目根; 打包: exe 同级), 由 sce/config.py 自动加载;
  也可用同名系统环境变量覆盖。.env 已被 .gitignore 忽略, 绝不提交 / 打进 exe。
  email.provider=smtp 走 SMTP; 切回 gmail_api 时用 sce/output/gmail_*.json。
  参考 .env.example; 历史提交里的旧口令请在数据库 / 邮箱后台轮换。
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
