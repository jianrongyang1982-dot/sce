# -*- coding: utf-8 -*-
"""
DBSyncMiddleware PyInstaller 打包脚本
用法:
  python build_exe.py

数据同步 + 报表已合并为单一包 sce/:
  15 页日报/周报 -> sce/order_inventory/       (SQL 复制到 dist/sql/)
  6 页明细 + 4 页效率 -> sce/wh_operation/ (SQL 随 --add-data sce 一起打进包内)
全项目只有一份配置 sce/config.yml, 打包后放在 exe 同级供用户修改:
  dist/
    main.exe
    config.yml        <- 唯一配置 (数据同步 + 报表, 由 sce/config.yml 复制)
    output/           <- 唯一产物目录 (report.log + sql_error.log + 全部报表 xlsx, 运行时自动创建)
    sql/              <- 报表 SQL (sce/order_inventory/sql/*.sql)
    services/         <- 可修改的服务 SQL
      dbsync/
        dwd_outbound_retail.py
        ...
    _internal/        <- PyInstaller 依赖 (pyinstaller 6.x)

凭据: config.yml 只写 ${DB_PASSWORD} / ${SMTP_PASSWORD} 占位符, 是可提交模板。
  真实值放本机 .env: 开发态项目根 .env, 打包态 dist/.env (exe 同级)。
  打包时本脚本会临时搬走 sce/output/ 与本机凭据, 避免被 --add-data 打进 exe,
  结束后原样还原。.env / output/ / gmail_*.json 均由 .gitignore 忽略。
  环境覆盖层 sce/config.<profile>.yml (如 config.dev.yml) 同样在打包前隔离,
  不进 exe —— 它描述的是测试库口径, 只属于开发机。
  仅当切回 email.provider=gmail_api 回退通道时, 才需在 exe 同级 output/ 人工放置:
    dist/output/gmail_client_secret.json
    dist/output/gmail_token.json        <- 首次需 python -m sce.mail.gmail_auth 授权生成

注意: 打包前请先确认 PyInstaller 已安装:
  python -m pip install pyinstaller
"""
import os
import sys
import shutil
import subprocess

PROJECT_ROOT = os.path.dirname(os.path.abspath(__file__))
SCE_DIR = os.path.join(PROJECT_ROOT, "sce")

def _shelter():
    """打包前把本机凭据/产物逐文件同盘搬出, 返回还原函数。

    PyInstaller 的 --add-data sce;sce 会把 sce/output/ 一并打进 exe,
    其中可能含 gmail_token.json / gmail_client_secret.json; dist/ 又会被
    本脚本整体删除, dist/.env 与 dist/output/ 也会丢。
    全部用文件级 os.rename 同盘搬移 (不复制、不删除任何文件): 整目录 rename
    会被编辑器占用的 xlsx 锁住, 逐文件搬移则可对占用文件优雅跳过。
    构建结束后无论成功失败再原样搬回, shelter 为空后直接 rmdir。
    """
    shelter = os.path.join(PROJECT_ROOT, ".build_shelter")
    if os.path.isdir(shelter):
        try:
            os.rmdir(shelter)          # 只接受空目录, 有残留则不冒险清理
        except OSError:
            print("警告: .build_shelter/ 存在残留, 请先手工检查后再打包")
            raise
    os.makedirs(shelter, exist_ok=True)

    pairs = []   # (src, dst): 同盘 os.rename 搬走, 还原时再搬回
    skipped = []

    def move_file(src, tag):
        dst = os.path.join(shelter, tag)
        try:
            os.rename(src, dst)
            pairs.append((src, dst))
            return True
        except OSError as exc:
            skipped.append((src, str(exc)))
            return False

    # 1) sce/output/ 下所有文件 (凭据 + 报表 + 日志), 逐文件搬移
    out_dir = os.path.join(SCE_DIR, "output")
    if os.path.isdir(out_dir):
        for name in sorted(os.listdir(out_dir)):
            src = os.path.join(out_dir, name)
            if os.path.isfile(src):
                move_file(src, "sce_out_" + name)
        print("已隔离: sce/output/ 下的文件 (凭据与产物不进 exe)")

    # 2) sce/ 下误放的 .env (绝不能出现在 --add-data 源目录里)
    for name in (".env", ".env.local"):
        src = os.path.join(SCE_DIR, name)
        if os.path.isfile(src):
            move_file(src, "sce_" + name.lstrip("."))
            print("已隔离: sce/" + name)

    # 2.5) 环境覆盖层 config.<profile>.yml (config.dev.yml 等)
    #      --add-data sce;sce 会把整个 sce/ 打进 exe, 覆盖层里可能写着测试库地址,
    #      属于「非生产配置」, 一律不带进 exe。基准 config.yml 不受影响。
    for name in sorted(os.listdir(SCE_DIR)):
        # 注意: "config.yml".startswith("config.") 也是 True —— 基准配置必须排除,
        # 否则 PyInstaller 的 --add-data 与后面的 shutil.copy2 都会找不到它。
        if name != "config.yml" and name.startswith("config.") and name.endswith(".yml"):
            if move_file(os.path.join(SCE_DIR, name), "sce_" + name):
                print("已隔离: sce/" + name + " (环境覆盖层不进 exe)")

    # 3) dist/ 会被整体删除, dist/.env 与 dist/output/ 先搬走
    dist_out = os.path.join(PROJECT_ROOT, "dist", "output")
    if os.path.isdir(dist_out):
        for name in sorted(os.listdir(dist_out)):
            src = os.path.join(dist_out, name)
            if os.path.isfile(src):
                move_file(src, "dist_out_" + name)
    dist_env = os.path.join(PROJECT_ROOT, "dist", ".env")
    if os.path.isfile(dist_env):
        move_file(dist_env, "dist_env")
    print("已隔离: dist/.env 与 dist/output/ (dist/ 清理时不会丢)")

    for src, reason in skipped:
        print("警告: 文件被占用, 未能隔离: " + src + " -> " + reason)

    def restore():
        try:
            for src, dst in reversed(pairs):
                if not os.path.exists(dst) or os.path.exists(src):
                    continue
                os.makedirs(os.path.dirname(src), exist_ok=True)
                os.rename(dst, src)
            print("已还原: sce/output/、sce/config.<profile>.yml 与 dist/.env / dist/output/")
        finally:
            try:
                os.rmdir(shelter)      # 正常情况此时为空目录
            except OSError:
                print("提示: .build_shelter/ 非空, 已保留 (已被 .gitignore 忽略)")

    return restore


def _build():
    print("=" * 60)
    print("DBSyncMiddleware PyInstaller 打包脚本")
    print("=" * 60)

    # 0. 预检: 必须在清理 dist/ 之前确认基准配置还在原位,
    #    否则隔离逻辑一旦误搬 config.yml, 就会出现 PyInstaller 找不到数据文件、
    #    且 dist/ 已被清空、无法复制配置的连锁失败。
    for path in (os.path.join(SCE_DIR, "config.yml"),
                 os.path.join(SCE_DIR, "services")):
        if not os.path.exists(path):
            raise FileNotFoundError(
                f"打包必需文件缺失: {path}（检查 _shelter() 是否误隔离了基准配置）")

    # 1. 检查 PyInstaller
    try:
        import PyInstaller
        print(f"PyInstaller 版本: {PyInstaller.__version__}")
    except ImportError:
        print("PyInstaller 未安装, 正在安装...")
        subprocess.check_call([sys.executable, "-m", "pip", "install", "pyinstaller"])

    # 2. 清理旧的 build/dist
    #    尝试多种方式删除, 不阻断流程 (PyInstaller --noconfirm 会覆盖旧 spec)
    import subprocess as _sp
    for d in ["build", "dist"]:
        p = os.path.join(PROJECT_ROOT, d)
        if os.path.exists(p):
            # 方式1: PowerShell Remove-Item (不走回收站)
            r = _sp.run(["powershell", "-NoProfile", "-Command",
                         f"Remove-Item -LiteralPath '{p}' -Recurse -Force -Confirm:$false -ErrorAction SilentlyContinue"],
                        capture_output=True)
            if os.path.exists(p):
                # 方式2: cmd rd /s /q
                r2 = _sp.run(["cmd", "/c", "rd", "/s", "/q", p], capture_output=True)
            if os.path.exists(p):
                print(f"警告: 无法删除 {d}/ (可能被占用), PyInstaller 将覆盖")
            else:
                print(f"已清理: {d}/")

    # 3. 准备临时入口文件 (PyInstaller 需要顶层脚本, 不能直接打包包)
    entry_script = os.path.join(PROJECT_ROOT, "_entry.py")
    with open(entry_script, "w", encoding="utf-8") as f:
        f.write("""# -*- coding: utf-8 -*-
# PyInstaller 打包入口 (自动生成, 打包后删除)
import sys, os
if getattr(sys, 'frozen', False):
    APP_DIR = os.path.dirname(os.path.abspath(sys.executable))
else:
    APP_DIR = os.path.dirname(os.path.abspath(__file__))
if APP_DIR not in sys.path:
    sys.path.insert(0, APP_DIR)
from sce.run import main
if __name__ == '__main__':
    main()
""")
    print(f"临时入口: {entry_script}")

    # 4. 构建 PyInstaller 命令
    sep = ";" if sys.platform == "win32" else ":"

    cmd = [
        sys.executable, "-m", "PyInstaller",
        "--noconfirm",
        "--onefile",
        "--name", "main",
        "--add-data", f"{SCE_DIR}{sep}sce",                # 整个 sce 包 (含 order_inventory/ 与 wh_operation/ 两个报表子系统)
        "--add-data", f"{SCE_DIR}/config.yml{sep}.",       # 唯一配置 -> dist 根目录
        "--add-data", f"{SCE_DIR}/services{sep}services",  # services/ -> dist/services
        "--hidden-import", "pymysql",
        "--hidden-import", "schedule",
        "--hidden-import", "yaml",
        "--hidden-import", "openpyxl",                        # 报表 Excel 生成
        "--hidden-import", "sce.config",                  # 唯一配置共享加载器
        "--hidden-import", "sce.logging_setup",          # 全项目统一日志 (engine 内延迟导入)
        "--hidden-import", "sce.timezone",               # 全项目统一时区入口
        "--hidden-import", "sce.paths",                  # 全项目统一路径基准工具
        "--hidden-import", "sce.order_inventory.main",            # 报表任务为延迟导入, 显式声明
        "--hidden-import", "sce.order_inventory.db_client",
        "--hidden-import", "sce.order_inventory.mail_sender",
        "--hidden-import", "sce.order_inventory.query_builder",
        "--hidden-import", "sce.order_inventory.report_generator",
        "--hidden-import", "sce.order_inventory.weekly_mail",
        # wh_operation 同样由 report_jobs 延迟导入, 否则打包后 --wms-* 会 ModuleNotFoundError
        "--hidden-import", "sce.wh_operation.settings",
        "--hidden-import", "sce.wh_operation.report_service",
        "--hidden-import", "sce.wh_operation.efficiency_service",
        "--hidden-import", "sce.wh_operation.preflight",
        "--hidden-import", "sce.wh_operation.sample_data",
        "--hidden-import", "sce.wh_operation.cli",
        # sce.mail: Gmail API OAuth2 发信（两套发送器共用，延迟导入需显式声明）
        "--hidden-import", "sce.mail.gmail_client",
        "--hidden-import", "sce.mail.gmail_auth",
        "--hidden-import", "google.oauth2.credentials",
        "--hidden-import", "google.auth.transport.requests",
        "--hidden-import", "google_auth_oauthlib.flow",
        "--hidden-import", "googleapiclient.discovery",
        # discovery_cache/documents/gmail.v1.json 是数据文件, 需一并收集
        "--collect-data", "googleapiclient",
        entry_script,
    ]

    print("\n打包命令:")
    print(" ".join(f'"{c}"' if " " in c else c for c in cmd))
    print()

    # 5. 执行打包
    result = subprocess.run(cmd, cwd=PROJECT_ROOT)

    # 6. 清理临时入口
    if os.path.exists(entry_script):
        os.remove(entry_script)
        print("已清理临时入口文件")

    # 7. 确保 dist 下有唯一配置 + 资源 (PyInstaller --onefile 模式可能不会自动放出)
    #    frozen 模式下 sce.config 与报表模块都以 exe 同级目录为基准,
    #    故 config.yml 与 sql/ 必须直接放在 dist 根目录。
    dist_dir = os.path.join(PROJECT_ROOT, "dist")
    if os.path.isdir(dist_dir):
        report_dir = os.path.join(SCE_DIR, "order_inventory")

        # 全项目唯一配置 (同步引擎 + 报表共用)
        src_cfg = os.path.join(SCE_DIR, "config.yml")
        dst_cfg = os.path.join(dist_dir, "config.yml")
        shutil.copy2(src_cfg, dst_cfg)
        print(f"已复制: config.yml -> {dst_cfg}")

        # 报表 SQL (报表模块 _abs("sql") 指向 exe 同级目录)
        src_sql = os.path.join(report_dir, "sql")
        dst_sql = os.path.join(dist_dir, "sql")
        if os.path.isdir(src_sql):
            if os.path.exists(dst_sql):
                shutil.rmtree(dst_sql)
            shutil.copytree(src_sql, dst_sql)
            print(f"已复制: order_inventory/sql/ -> {dst_sql}")

        # 同步服务 services/
        dst_svc = os.path.join(dist_dir, "services")
        if os.path.exists(dst_svc):
            shutil.rmtree(dst_svc)
        shutil.copytree(os.path.join(SCE_DIR, "services"), dst_svc)
        print(f"已复制: services/ -> {dst_svc}")

        # 删除 dist 下的 _entry (如果存在)
        for f in os.listdir(dist_dir):
            if f.startswith("_entry"):
                os.remove(os.path.join(dist_dir, f))

    print()
    if result.returncode == 0:
        print("=" * 60)
        print("打包成功! 输出目录: dist/")
        print()
        print("运行方式:")
        print("  cd dist")
        print("  main.exe                        # 先在 dist/.env 填 DB_PASSWORD / SMTP_PASSWORD")
        print("  # 发信: email.provider=smtp, 应用密码来自 dist/.env 或系统环境变量")
        print()
        print("  main.exe --list              列出所有服务")
        print("  main.exe --service DWD_Outbound  手动执行单个服务")
        print("  main.exe --wms-check         邮件通道体检（SMTP 登录, 不发信）")
        print("=" * 60)
    else:
        print("=" * 60)
        print(f"打包失败! 退出码: {result.returncode}")
        print("=" * 60)
        sys.exit(1)


def main():
    """打包入口: 先隔离本机凭据, 构建结束后无论成功失败都原样还原。"""
    restore = _shelter()
    try:
        _build()
    finally:
        restore()


if __name__ == "__main__":
    main()
