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

凭据: 数据库口令与邮箱授权码已明文写在 sce/config.yml, 运行 main.exe
  无需设置环境变量; dist/config.yml 由本脚本从 sce/config.yml 复制。
  该文件含明文口令, 请限制访问权限, 不要提交到公开版本库。

注意: 打包前请先确认 PyInstaller 已安装:
  python -m pip install pyinstaller
"""
import os
import sys
import shutil
import subprocess

PROJECT_ROOT = os.path.dirname(os.path.abspath(__file__))
SCE_DIR = os.path.join(PROJECT_ROOT, "sce")


def main():
    print("=" * 60)
    print("DBSyncMiddleware PyInstaller 打包脚本")
    print("=" * 60)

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
        print("  main.exe                        # 凭据已在 config.yml, 无需环境变量")
        print()
        print("  main.exe --list              列出所有服务")
        print("  main.exe --service DWD_Outbound  手动执行单个服务")
        print("=" * 60)
    else:
        print("=" * 60)
        print(f"打包失败! 退出码: {result.returncode}")
        print("=" * 60)
        sys.exit(1)


if __name__ == "__main__":
    main()
