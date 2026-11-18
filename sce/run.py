# -*- coding: utf-8 -*-
"""
统一调度入口 (schedule 库) -- 单一进程同时调度「数据同步」和「报表」两类任务。

用法 (推荐从项目根目录运行 main.py):
  python main.py                       常驻调度 (18 条: 13 个同步服务 + 4 个报表任务 + 1 个 SQL 作业)
  python main.py --list                列出所有服务 + 报表任务 + SQL 作业 + 调度计划
  python main.py --report wms_daily     手动生成明细日报 (dd 迁入, 6 页)
  python main.py --report wms_efficiency 手动生成作业效率报表 (dd 迁入, 8 页)
  python main.py --wms-daily --wms-dry-run  离线样例出表 (不连库不发信)
  python main.py --wms-check          只读部署预检
  python main.py --service DWD_Outbound        手动执行单个同步服务
  python main.py --all                 手动执行所有 enabled 同步服务
  python main.py --report daily        手动生成日报
  python main.py --report weekly       手动生成周报
  python main.py --sql-job dwd_category_fill          手动执行 SQL 作业 (services/dbsync/*.sql)
  python main.py --sql-job dwd_category_fill --dry-run 试跑后回滚, 只看影响行数

  环境切换 (dev / prod):
  python main.py --env dev --report daily --no-email  用 config.dev.yml 覆盖层 (连测试库)
  python main.py --env dev --wms-check                按 dev 口径体检
  set SCE_ENV=dev && python main.py                   常驻调度按 dev 跑 (Windows)
  不传 --env / SCE_ENV 时等于 prod: 只读 config.yml, 与旧版行为完全一致。

  等价写法: python -m sce.run <同上参数>

凭据: config.yml 只写 ${DB_PASSWORD} / ${SMTP_PASSWORD} 占位符, 不含真实值。
  真实值由本机 .env (开发: 项目根; 打包: exe 同级) 或同名系统环境变量注入,
  sce/config.py 在 load_config() 时自动加载。email.provider=smtp 走 SMTP 应用密码;
  切回 gmail_api 时改用 sce/output/gmail_*.json 的 OAuth2 凭据。
  .env / credentials.json / gmail_*.json 已被 .gitignore 忽略, 切勿提交或打进 exe。

调度配置: 全部在下方 SCHEDULE_CONFIG 中修改, 无需改服务模块或报表模块。
  两类条目:
    {"service": "服务名", ...}   数据同步任务 (engine.execute_service)
    {"report": "daily"/"weekly", ...}  报表任务 (sce.order_inventory)
"""
import sys
import os
import time
from datetime import datetime

import schedule

# 确保能 import sce.engine 和 services
if getattr(sys, "frozen", False):
    APP_DIR = os.path.dirname(os.path.abspath(sys.executable))
else:
    APP_DIR = os.path.dirname(os.path.abspath(__file__))
if APP_DIR not in sys.path:
    sys.path.insert(0, APP_DIR)

# 项目根目录 (sce 的上级) 也加入 path, 以便 `python -m sce.run` 方式运行
PROJECT_ROOT = os.path.dirname(APP_DIR)
if PROJECT_ROOT not in sys.path:
    sys.path.insert(0, PROJECT_ROOT)


def _bootstrap_profile(argv):
    """把 --env <name> 写进 SCE_ENV; 必须早于 import sce.engine。

    sce/engine.py 在**模块级**就调用 config.load_config(), 那时命令行还没解析,
    只有环境变量能影响它。命令行 --env 优先级高于已存在的 SCE_ENV。
    不传 --env 时沿用 SCE_ENV (常驻调度用 `set SCE_ENV=dev` 即可)。
    """
    name = ""
    for i, arg in enumerate(argv):
        if arg == "--env" and i + 1 < len(argv):
            name = argv[i + 1].strip()
            break
        if arg.startswith("--env="):
            name = arg.split("=", 1)[1].strip()
            break
    if name:
        os.environ["SCE_ENV"] = name.lower()
    return os.environ.get("SCE_ENV", "").strip().lower()


_bootstrap_profile(sys.argv[1:])

try:
    import sce.engine as engine
except FileNotFoundError as _exc:
    # engine 在模块级就 load_config(); --env 指定的覆盖层缺失时只有这一处会抛,
    # 直接给一行中文提示, 不用 FileNotFoundError 堆栈糊住命令行。
    print(f"[!] {_exc}")
    sys.exit(2)
import sce.report_jobs as report_jobs
import sce.sql_jobs as sql_jobs
from sce import config as app_config

# ----------------------------------------------------------------------------
# 统一调度配置 (单一 schedule 实例, 单一死循环)
#
# 条目格式:
#   {"service": "服务名", ...}              数据同步任务
#   {"report": "daily" / "weekly", ...}     报表任务
#   {"sql_job": "作业名", ...}              纯 SQL 作业 (跑 services/dbsync/<作业名>.sql)
#
# 调度规则 (两类任务通用):
#   type: "daily"    每天 at "HH:MM"
#   type: "weekly"   每周 at "HH:MM", day: "monday"/"tuesday"/...
#   type: "interval" 每 N 单位
#       unit:  "seconds" / "minutes" / "hours"
#       value: 数值, 例如 5 表示每 5 分钟
#
# 可选字段 skip_days: ["sunday", ...]  —— 命中该星期则到点直接跳过, 不出表不发信
#   (任务仍按 daily 注册, 只是执行前判断; 支持 monday..sunday / mon..sun / 周一..周日)
#   skip_email: true  —— 只出表不发信
#
# 增减任务只需在此添加/删除条目, 引擎自动按名查找 services/ 中的模块。
# ----------------------------------------------------------------------------
SCHEDULE_CONFIG = [
    # 修复: 原 "typ2e" 为拼写错误, 会静默 fallback 成 daily, 现改回 "type"
    # {"service": "DWD_Outbound", "type": "daily", "at": "08:32"},

    # ===== CSV (converge.csv) 生成的 11 个服务, 填时间即可启用 =====
    # --- 出库 ---
    {"service": "DWD_Outbound",               "type": "interval", "unit": "minutes", "value": 5},

    {"service": "DWD_Outbound_Dept",          "type": "interval", "unit": "minutes", "value": 5},
    {"service": "DWD_Outbound_Whole",         "type": "interval", "unit": "minutes", "value": 5},
    # --- 出货在途 ---
    {"service": "DWD_Outbound_Retail_Way",     "type": "interval", "unit": "minutes", "value": 5},
    {"service": "DWD_Outbound_Whole_Way",      "type": "interval", "unit": "minutes", "value": 5},
    {"service": "DWD_Outbound_Dept_Way",       "type": "interval", "unit": "minutes", "value": 5},
    # --- 客户退货 ---
    {"service": "DWD_Return_Retail",           "type": "interval", "unit": "minutes", "value": 5},
    {"service": "DWD_Return_WholeSale",        "type": "interval", "unit": "minutes", "value": 5},
    {"service": "DWD_Return_Dept",             "type": "interval", "unit": "minutes", "value": 5},
    # --- 配送差异差异 ---
    {"service": "DWD_Discrepancy",            "type": "interval", "unit": "minutes", "value": 5},
    {"service": "DWD_Discrepancy_Outbound",    "type": "interval", "unit": "minutes", "value": 5},
    # --- 入库 / 拣货 ---
    {"service": "DWD_Inbount",                 "type": "interval", "unit": "minutes", "value": 5},
    {"service": "DWD_Pick",                    "type": "interval", "unit": "minutes", "value": 10},

    # ===== 报表任务 (sce.order_inventory) =====
    # 生成 Excel 并按唯一配置 config.yml 的 email 段发送邮件; 不需要发邮件时可加 "skip_email": True
    {"report": "daily",  "type": "daily",  "at": "21:30"},
    {"report": "weekly", "type": "weekly", "day": "sunday", "at": "22:00"},

    # ===== wms_daily (由 Desktop/dd 迁入): 明细日报 + 效率报表 =====
    # 两封独立邮件 / 两个独立附件; 周日仓库不作业, 两封均不发送
    {"report": "wms_daily",      "type": "daily", "at": "08:00", "skip_days": ["sunday"]},
    {"report": "wms_efficiency", "type": "daily", "at": "21:00", "skip_days": ["sunday"]},

    # ===== 纯 SQL 作业 (不抽取不同步, 只跑现成脚本) =====
    # 脚本: services/dbsync/<作业名>.sql; 手动执行 --sql-job <作业名> [--dry-run]
    # dwd_category_fill: 回填 dwd_outbound / dwd_inbount 的
    #   Category / Group / SubGroup / SubSubGroup (No + Name), 只填空值, 幂等
    # 03:00 跑: 全天同步结束后补一轮, 与 21:30 日报、22:00 周报错开
    {"sql_job": "dwd_category_fill", "type": "daily", "at": "03:00"},
]


# 星期名 -> weekday() 序号 (周一=0 … 周日=6)。同时接受英文全名/三字母缩写/中文。
_WEEKDAY_INDEX = {
    "monday": 0, "mon": 0, "周一": 0, "星期一": 0,
    "tuesday": 1, "tue": 1, "tues": 1, "周二": 1, "星期二": 1,
    "wednesday": 2, "wed": 2, "周三": 2, "星期三": 2,
    "thursday": 3, "thu": 3, "thur": 3, "thurs": 3, "周四": 3, "星期四": 3,
    "friday": 4, "fri": 4, "周五": 4, "星期五": 4,
    "saturday": 5, "sat": 5, "周六": 5, "星期六": 5,
    "sunday": 6, "sun": 6, "周日": 6, "周天": 6, "星期日": 6, "星期天": 6,
}
_WEEKDAY_LABEL = ("周一", "周二", "周三", "周四", "周五", "周六", "周日")


def parse_skip_days(raw):
    """把 skip_days 配置解析成 weekday 序号集合; 非法值忽略并告警。"""
    if not raw:
        return frozenset()
    if isinstance(raw, str):
        raw = [raw]
    out = set()
    for item in raw:
        key = str(item).strip().lower()
        if not key:
            continue
        if key in _WEEKDAY_INDEX:
            out.add(_WEEKDAY_INDEX[key])
        else:
            print(f"  调度: 无法识别的 skip_days 值 '{item}', 已忽略")
    return frozenset(out)


def current_weekday():
    """按配置时区取当前星期 (0=周一 … 6=周日), 避免依赖机器本地时区。"""
    from sce.timezone import resolve_tzinfo
    tz = resolve_tzinfo(engine.TIMEZONE)
    return (datetime.now(tz) if tz else datetime.now()).weekday()


def run_task(task_name, task_func):
    """统一的任务执行包装 (含异常捕获), 单任务失败不影响其他调度任务。"""
    print(f"开始执行任务: {task_name}")
    try:
        task_func()
        print(f"任务 {task_name} 执行成功完成。")
    except Exception as e:
        print(f"任务 {task_name} 执行期间发生错误: {e}")


def build_job(cfg):
    """
    把一条 SCHEDULE_CONFIG 转成 (任务显示名, 可执行函数)。
    service 条目 -> engine.execute_service
    report  条目 -> report_jobs.run_daily / run_weekly
    sql_job 条目 -> sql_jobs.run_sql_job
    """
    if "sql_job" in cfg:
        job_name = cfg["sql_job"]
        skip_idx = parse_skip_days(cfg.get("skip_days"))
        disp = f"{job_name} (SQL作业)"

        def job(_n=job_name, _skip=skip_idx):
            today = current_weekday()
            if today in _skip:
                print(f"跳过任务: {_n}（今天{_WEEKDAY_LABEL[today]}，配置为不执行）")
                return

            def _run():
                # run_sql_job 用返回值而非异常表示失败, 这里转成异常,
                # 让 run_task 走到 except 分支并打印「执行期间发生错误」,
                # 避免失败的任务也显示「执行成功完成」。
                if not sql_jobs.run_sql_job(_n):
                    raise RuntimeError(f"SQL作业 {_n} 执行失败，详见 report.log / sql_error.log")

            run_task(f"SQL作业 {_n}", _run)

        return disp, job

    if "report" in cfg:
        kind = cfg["report"]
        if kind not in report_jobs.REPORT_TASKS:
            return None, None
        disp_name, fn = report_jobs.REPORT_TASKS[kind]
        skip_email = bool(cfg.get("skip_email", False))
        skip_idx = parse_skip_days(cfg.get("skip_days"))

        def job(_n=disp_name, _f=fn, _s=skip_email, _skip=skip_idx):
            # skip_days: 到点仍在 schedule 里触发, 但命中星期则直接跳过 (不出表不发信)
            today = current_weekday()
            if today in _skip:
                print(f"跳过任务: {_n}（今天{_WEEKDAY_LABEL[today]}，配置为不发送）")
                return
            run_task(_n, lambda: _f(skip_email=_s))

        return f"{disp_name} (报表)", job

    svc_name = cfg.get("service")
    if not svc_name:
        return None, None
    job = lambda name=svc_name: run_task(name, lambda: engine.execute_service(name))
    return f"{svc_name} (同步)", job


def schedule_text(cfg):
    """把调度规则格式化成可读文本 (用于 --list / 启动日志)。"""
    stype = cfg.get("type", "daily")
    if stype == "daily":
        text = f"每天 {cfg.get('at', '?')}"
    elif stype == "weekly":
        text = f"每周{cfg.get('day', 'monday')} {cfg.get('at', '?')}"
    elif stype == "interval":
        text = f"每 {cfg.get('value', 1)} {cfg.get('unit', 'minutes')}"
    else:
        text = f"未知类型 {stype}"

    skip_idx = parse_skip_days(cfg.get("skip_days"))
    if skip_idx:
        text += "（" + "、".join(_WEEKDAY_LABEL[i] for i in sorted(skip_idx)) + "不发送）"
    return text


def setup_schedule():
    """根据 SCHEDULE_CONFIG 注册全部任务到同一个 schedule 实例。"""
    registered = 0
    for cfg in SCHEDULE_CONFIG:
        disp_name, job = build_job(cfg)
        if job is None:
            label = cfg.get("report") or cfg.get("service") or cfg.get("sql_job") or "?"
            print(f"  调度: {label} -> 无效条目, 跳过")
            continue

        stype = cfg.get("type", "daily")
        if stype == "daily":
            schedule.every().day.at(cfg["at"]).do(job)
        elif stype == "weekly":
            day_name = cfg.get("day", "monday")
            day_method = getattr(schedule.every(), day_name, None)
            if day_method:
                day_method.at(cfg["at"]).do(job)
            else:
                print(f"  调度: {disp_name} -> 无效的星期 '{day_name}', 跳过")
                continue
        elif stype == "interval":
            unit = cfg.get("unit", "minutes")
            n = int(cfg.get("value", 1))
            if unit == "minutes":
                schedule.every(n).minutes.do(job)
            elif unit == "hours":
                schedule.every(n).hours.do(job)
            else:
                schedule.every(n).seconds.do(job)
        else:
            print(f"  调度: {disp_name} -> 未知类型 '{stype}', 跳过")
            continue

        registered += 1
        print(f"  调度: {disp_name} -> {schedule_text(cfg)}")
    return registered


def _print_env_banner():
    """启动横幅: 显性打印当前 profile 与目标库, 避免 dev/prod 混跑。

    覆盖层没改 database.host 时打 [!] 告警 —— 那意味着 --env dev 其实还在
    连生产库, 写库类任务(同步 / SQL 作业)会真实改数据。
    """
    info = app_config.profile_info()
    prof = info.get("profile") or "prod"
    files = " + ".join(os.path.basename(p) for p in (info.get("loaded") or [])) or "?"
    db = engine.DATABASE or {}
    print(f"[ENV] profile={prof}  配置={files}")
    print(f"[ENV] 数据库: {db.get('host')}:{db.get('port')}/{db.get('database')}")
    if info.get("override") and info.get("same_db"):
        print(f"[!] {prof} profile 仍指向生产库 ({db.get('host')}), "
              f"请修改 {os.path.basename(info['override'])} 的 database.host")


def main():
    # 控制台编码兜底: Windows 默认 GBK 代码页, 打印 ⚠ / ≥ / · 等非 GBK 字符会抛
    # UnicodeEncodeError 直接终止 CLI（曾使打包版 --wms-check 崩溃）。
    # 这里把 stdout/stderr 的错误策略改为 replace, 保证体检/报表命令永远能跑完。
    for _stream in (sys.stdout, sys.stderr):
        try:
            _stream.reconfigure(errors="replace")
        except (AttributeError, ValueError):
            pass

    # 全项目统一日志: 无论走 --list / --service / --report / 常驻调度,
    # 都先初始化主日志与 sql_error.log 两个 handler, 保证所有模块写同一组文件。
    from sce.logging_setup import setup_logging
    setup_logging()

    # 环境横幅: 先告诉人「现在连的是哪个库」, 再干活。
    _print_env_banner()

    args = sys.argv[1:]

    # --list: 列出所有服务 + 报表任务 + 调度计划
    if "--list" in args or "-l" in args:
        services = engine.load_services()
        print(f"\n[同步服务] 已加载 {len(services)} 个:")
        print("-" * 80)
        for svc in services:
            print(f"  名称:     {svc.get('name', '?')}")
            print(f"  业务单元: {svc.get('business_unit', '')}")
            print(f"  启用:     {svc.get('enabled', True)}")
            print(f"  目标表:   {svc.get('target_table', '')}")
        print("-" * 80)

        print(f"\n[报表任务] 子系统可用: {report_jobs.available()}")
        for kind, (disp, _) in report_jobs.REPORT_TASKS.items():
            print(f"  --report {kind:7s} -> {disp}")

        sql_names = sql_jobs.list_sql_jobs()
        print(f"\n[SQL 作业] 共 {len(sql_names)} 个 (services/dbsync/*.sql):")
        for nm in sql_names:
            print(f"  --sql-job {nm:22s} -> {os.path.basename(sql_jobs.sql_job_path(nm))}")

        print(f"\n[统一调度计划] 共 {len(SCHEDULE_CONFIG)} 条:")
        print("-" * 80)
        for cfg in SCHEDULE_CONFIG:
            label = cfg.get("report") or cfg.get("service") or cfg.get("sql_job") or "?"
            if "report" in cfg:
                kind = "报表"
            elif "sql_job" in cfg:
                kind = "SQL作业"
            else:
                kind = "同步"
            print(f"  [{kind}] {label:32s} {schedule_text(cfg)}")
        print("-" * 80)
        return

    # --sql-job <name>: 手动执行纯 SQL 作业 (services/dbsync/<name>.sql)
    #   可加 --dry-run 试跑, 执行后回滚, 用于上线前确认影响行数
    if "--sql-job" in args:
        idx = args.index("--sql-job")
        if idx + 1 >= len(args):
            print("错误: --sql-job 需要参数, 例如 --sql-job dwd_category_fill")
            sys.exit(1)
        job_name = args[idx + 1]
        dry = "--dry-run" in args or "--sql-dry-run" in args

        def _run_sql_job():
            if not sql_jobs.run_sql_job(job_name, dry_run=dry):
                raise RuntimeError(f"SQL作业 {job_name} 执行失败，详见 report.log / sql_error.log")

        run_task(f"SQL作业 {job_name}", _run_sql_job)
        return

    # --service <name>: 手动执行单个同步服务
    if "--service" in args:
        idx = args.index("--service")
        if idx + 1 >= len(args):
            print("错误: --service 需要参数, 例如 --service DWD_Outbound")
            sys.exit(1)
        svc_name = args[idx + 1]
        run_task(svc_name, lambda: engine.execute_service(svc_name))
        return

    # --report <daily|weekly|wms_daily|wms_efficiency>: 手动执行报表任务
    if "--report" in args:
        idx = args.index("--report")
        if idx + 1 >= len(args):
            print("错误: --report 需要参数 daily / weekly / wms_daily / wms_efficiency")
            sys.exit(1)
        kind = args[idx + 1]
        if kind not in report_jobs.REPORT_TASKS:
            print(f"错误: 未知报表任务 '{kind}', 可选: {list(report_jobs.REPORT_TASKS)}")
            sys.exit(1)
        disp, fn = report_jobs.REPORT_TASKS[kind]
        # --no-email 可搭配使用, 只生成 Excel 不发邮件
        skip_email = "--no-email" in args
        run_task(disp, lambda: fn(skip_email=skip_email))
        return

    # --wms-check: 迁入子系统的只读部署预检 (库/表/时区/邮件, 不发信)
    if "--wms-check" in args:
        ok = report_jobs.run_wms_check()
        sys.exit(0 if ok else 1)

    # --wms-daily / --wms-efficiency: 手动执行 dd 迁入的两个报表任务
    if "--wms-daily" in args or "--wms-efficiency" in args:
        dry = "--wms-dry-run" in args
        skip = "--no-email" in args or dry
        if "--wms-daily" in args:
            run_task("WMS_Daily_Detail_Report",
                     lambda: report_jobs.run_wms_daily(skip_email=skip, dry_run=dry))
        if "--wms-efficiency" in args:
            run_task("WMS_Efficiency_Report",
                     lambda: report_jobs.run_wms_efficiency(skip_email=skip, dry_run=dry))
        return

    # --all: 手动执行所有 enabled 同步服务
    if "--all" in args:
        engine.run_all()
        return

    # 默认: 单一进程常驻调度 (同步服务 + 报表任务)
    print("=== 统一调度管理器 (schedule) ===")
    print(f"时区: {engine.TIMEZONE}")
    print(f"数据库: {engine.DATABASE.get('host')}:{engine.DATABASE.get('port')}/{engine.DATABASE.get('database')}")
    print(f"调度条目: {len(SCHEDULE_CONFIG)} 条 (同步 + 报表)")
    print(f"报表子系统: {'可用' if report_jobs.available() else '不可用(报表任务将报错但不影响同步)'}")
    print()

    # 检查密码: .env / 环境变量注入后不得为空, 也不得残留 ${...} 占位符
    pwd = engine.DATABASE.get("password", "")
    if not pwd or (pwd.startswith("${") and pwd.endswith("}")):
        print("警告: database.password 为空或仍是 ${DB_PASSWORD} 占位符,")
        print("       请复制 .env.example 为 .env 并填入 DB_PASSWORD (开发放项目根,")
        print("       打包放 exe 同级), 或设置同名系统环境变量后重启。")
        sys.exit(1)

    # 其它未解析的占位符 (例如 SMTP_PASSWORD) 同样在此提示
    other_missing = app_config.unresolved_vars() - {"DB_PASSWORD"}
    if other_missing:
        print("警告: 以下占位符未被替换, 请检查 .env / 系统环境变量, 对应功能可能不可用: "
              + ", ".join(sorted(other_missing)))

    # 系统环境变量与 .env 值不一致时显性告警: .env 不覆盖已存在的同名变量,
    # 陈旧变量会悄悄顶掉真实凭据, 症状是「口令明明对却报 535 / 连接被关闭」。
    conflicts = app_config.dotenv_conflicts()
    if conflicts:
        print("警告: 以下环境变量与本机 .env 的值不一致, 当前生效的是系统环境变量: "
              + ", ".join(sorted(conflicts)))
        print("       .env 不会覆盖已存在的同名环境变量; 如非有意覆盖, 请删除/修正该变量并重开终端。")
        print("       典型症状: 发信报 535 5.7.8 / Connection unexpectedly closed, 但 .env 里的口令是对的。")

    # 加载服务列表 (验证可用性)
    services = engine.load_services()
    if not services:
        print("未找到任何服务模块 (services/*.py), 退出。")
        sys.exit(1)

    # 测试数据库连接
    try:
        conn = engine.get_connection()
        with conn.cursor() as cur:
            cur.execute("SELECT 1")
            cur.fetchone()
        conn.close()
        print("数据库连接: OK")
    except Exception as e:
        print(f"数据库连接失败: {e}")
        sys.exit(1)

    # 注册调度 (全部任务共用同一个 schedule 实例和同一个死循环)
    print()
    print("统一调度已启动，正在等待设定时间...")
    n = setup_schedule()
    print(f"\n共注册 {n} 个定时任务。")
    print()

    # 单一死循环负责调度所有任务
    try:
        while True:
            schedule.run_pending()
            time.sleep(1)
    except (KeyboardInterrupt, SystemExit):
        print("\n已停止。")


if __name__ == "__main__":
    main()
