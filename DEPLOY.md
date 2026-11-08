# sce 项目部署文档

> **版本基线**：2026-11-04（方案 A 重复代码收敛 + 产物目录统一之后）  
> **项目根目录**：`D:\WestlakeGroup\code\Project`  
> **适用范围**：数据同步中间件 + 仓库运营日报/周报 + 明细日报/效率报表  
> **本文不包含任何真实口令值**；凭据只在本机 `.env`（或系统环境变量）中维护，`config.yml` 仅含占位符。

---

## 1. 系统概览

单进程 Python 应用，由 `schedule` 库（`sce/run.py`）统一调度全部任务，**不存在第二个调度进程**（原 `APScheduler` 已移除）。

| 任务类别   | 数量     | 说明                                  |
| ------ | ------ | ----------------------------------- |
| 数据同步服务 | 13     | 从 WMS / OceanBase 抽取数据，写入 `dwd_*` 表 |
| 报表任务   | 4      | 日报、独立周报、6 页明细日报、4 页效率报表             |
| 调度条目合计 | **17** | 定义在 `sce/run.py::SCHEDULE_CONFIG`   |

两个报表子系统并存、互不改动工作簿：

- `sce/order_inventory/` — 日报（当前 14 页）+ 独立周报（14 个 SQL）
- `sce/wh_operation/` — 6 页明细日报 + 4 页效率报表（10 个 SQL，两封独立邮件 / 两个独立附件）

> **命名说明**：`order_inventory` 在项目里习称「15 页日报」，因为 `config.yml::sheets` 配了 15 项；  
> 但当前 `weekly.include_in_daily: false`，周报页不进日报工作簿，`generate_full_report()` 实际生成  
> **14 页**（使用说明 + 汇总总览 + 12 个明细页）。把该项改回 `true` 才会出现第 15 页。

全项目共用 **一份配置** `sce/config.yml`、**一个日志模块** `sce/logging_setup.py`（输出 `report.log` 与 `sql_error.log` 两个文件）、**一个产物目录** `sce/output/`。

---

## 2. 环境要求与安装

### 2.1 已验证环境

| 项                   | 版本                                     |
| ------------------- | -------------------------------------- |
| 操作系统                | Windows 11                             |
| Python              | 3.13.14（全局，本文验证所用）/ 3.14.7（项目 `.venv`） |
| pymysql             | 1.2.3                                  |
| schedule            | 1.2.2                                  |
| PyYAML              | 6.0.3                                  |
| openpyxl            | 3.1.5                                  |
| tzdata              | 2026.6                                 |
| PyInstaller（仅打包时需要） | 6.22.3                                 |

`requirements.txt` 声明的下限：`pymysql>=1.1.0`、`schedule>=1.2.0`、`PyYAML>=6.0`、`openpyxl>=3.1.0`、`tzdata>=2024.1`。

> 本机两个解释器都已装齐上表依赖且版本一致。本文命令默认使用全局 `python`（3.13.14）；  
> 改用 `.venv` 时把 `python` 换成 `.venv\Scripts\python.exe` 即可。

> Windows 无系统时区库，`tzdata` 是**必需**依赖，提供 `Asia/Muscat`。业务时区解析由 `sce/timezone.py` 统一处理，解析失败时对 GMT+4 家族回退固定偏移 `+04:00`。

### 2.2 安装

```bash
cd D:\WestlakeGroup\code\Project
python -m venv .venv
.venv\Scripts\activate
python -m pip install -r requirements.txt

# 仅当需要打包 EXE 时
python -m pip install pyinstaller
```

> 上面是 Windows **CMD** 写法。在 Git Bash 中激活虚拟环境请用  
> `source .venv/Scripts/activate`；本文其余代码块同样按 CMD/PowerShell 理解。

---

## 3. 目录结构

```
D:\WestlakeGroup\code\Project\
├── main.py                     # 统一入口（转发到 sce.run.main）
├── requirements.txt
├── build_exe.py                # PyInstaller 打包脚本
├── main.spec                   # PyInstaller spec（构建时会由 build_exe.py 覆盖）
├── .gitignore                  # 忽略 .env / 凭据 / token / 全部运行产物
├── .env.example                # 凭据模板（无真实值，可提交）
├── DEPLOY.md                   # 本文档
├── delivery_plan_a.html        # 方案 A 交付报告（含后续目录调整记录）
├── sce\
│   ├── config.yml              # ★ 全项目唯一配置（仅 ${...} 占位符，可提交）
│   ├── config.py               # 唯一配置加载器
│   ├── paths.py                # 路径基准 / 唯一产物目录 artifacts_dir()
│   ├── timezone.py             # 统一时区入口
│   ├── logging_setup.py        # 唯一日志模块（report.log + sql_error.log）
│   ├── engine.py               # 同步引擎 + 数据库连接工厂
│   ├── run.py                  # schedule 统一调度 + CLI
│   ├── report_jobs.py          # 报表任务桥接层
│   ├── services\               # 13 个同步服务模块（在 dbsync\ 下，另有 __init__.py）
│   ├── order_inventory\        # 日报（当前 14 页）/ 周报（sql\ 14 个）
│   ├── wh_operation\           # 6+4 页明细 / 效率（sql\ 10 个）
│   └── output\                 # ★ 唯一产物目录（日志 + 全部 xlsx）
└── dist\                       # 打包产物（当前为旧构建，见第 11 节）
```

---

## 4. 配置说明

### 4.1 唯一配置文件

| 运行形态     | 配置文件位置                                                      |
| -------- | ----------------------------------------------------------- |
| 源码运行（开发） | `sce/config.yml`                                            |
| 打包 EXE   | exe 同级 `config.yml`（由 `build_exe.py` 从 `sce/config.yml` 复制） |

定位逻辑在 `sce/config.py::default_config_path()`，统一走 `sce.paths.app_dir()`，不依赖当前工作目录。

顶层段落：

| 段                              | 用途                                                    |
| ------------------------------ | ----------------------------------------------------- |
| `timezone`                     | 业务时区 `Asia/Muscat`（日志时间戳、报表基准日）                       |
| `database`                     | OceanBase / MySQL 连接（含 `session_time_zone: "+04:00"`） |
| `email`                        | 发信通道（`provider` + `smtp_*` / `gmail` 回退）、发件人、收件人、主题模板（**全项目唯一来源**）        |
| `report` / `sheets` / `weekly` | 日报 / 周报配置（`sheets` 共 15 项）                            |
| `schedule`                     | 历史参考，实际调度以 `sce/run.py` 为准                            |
| `logging`                      | 唯一日志配置（级别、格式、轮转；主日志与 `sql_error.log` 共用同一组轮转参数）       |
| `wms_daily`                    | 6+4 页子系统专有参数（含 `efficiency` 子段）                       |

`wms_daily.efficiency` 的统计区间（2026-11-04 起改为「滚动一个月、含当天」）：

| 配置项           | 当前值             | 含义              |
| ------------- | --------------- | --------------- |
| `date_range`  | `"LAST_N_DAYS"` | 滚动 N 天，不再按自然月月初 |
| `last_n_days` | `30`            | 含首尾共 30 天       |

`sce/wh_operation/efficiency_service.py::resolve_period()` 返回 `biz_date - (N-1) ~ biz_date`，例如业务日 `2026-11-04` → `2026-10-06 ~ 2026-11-04`，**含当天**。4 张效率页 SQL 均为 `date(...) >= :startDate AND date(...) <= :endDate`（含边界），工作簿标题与邮件主题 `{period}` 都显示该区间。改回月初至今把 `date_range` 设为 `MTD`（此时 `last_n_days` 不生效）；`CUSTOM` 尚未配置固定起止日，会告警并回退 MTD。

### 4.2 凭据与安全

**核心原则：配置与凭据分离。** `sce/config.yml` / `dist/config.yml` 只写占位符，是可提交模板；真实值只存在于本机 `.env`（或同名系统环境变量）。

| 占位符 | 配置字段 | 真实值来源 |
| --- | --- | --- |
| `${DB_PASSWORD}` | `database.password` | `.env` 的 `DB_PASSWORD` / 系统环境变量 |
| `${SMTP_PASSWORD}` | `email.smtp_password` | `.env` 的 `SMTP_PASSWORD` / 系统环境变量 |

- 首次部署：复制 `.env.example` 为 `.env`，填入两个真实值。开发态放**项目根** `.env`；打包态放 **exe 同级** `dist/.env`。`sce/config.py::load_config()` 按 `app_dir/.env → 父目录/.env → cwd/.env` 查找并注入，只读一次、不覆盖已有的系统环境变量。
- `.gitignore` 已忽略 `.env` / `.env.*`（放行 `.env.example`）/ `credentials.json` / `*client_secret*.json` / `*token*.json` / `gmail_*.json` / `sce/output/` / `dist/output/` / `*.log` / `*.xlsx` / `__pycache__/` / `build/` / `dist/main.exe` / `main.spec`。**`.gitignore` 对已被跟踪的文件无效**，历史里的产物已用 `git rm --cached` 移出索引（磁盘文件保留）。
- 当前发信通道为 **Gmail SMTP + 应用专用密码**（`email.provider: smtp`，发件人 `jianrong.yang1982@gmail.com`）。应用密码 16 位小写字母、不含空格，账号需开启两步验证。
- ⚠️ **历史泄露提醒**：仓库首个提交（已推送到 GitHub）曾含明文数据库口令与旧 163 授权码，`.gitignore` 无法追溯消除。**必须**在数据库后台轮换该口令、在邮箱后台撤销旧授权码；轮换后只更新本机 `.env`，不要写回 `config.yml`。当前 Gmail 应用密码未进过历史提交，但仍应视为敏感值。
- `email.gmail` 段与 `sce/mail/` 模块保留作 **OAuth2 回退通道**：把 `provider` 改回 `gmail_api` 即可切回，凭据仍放被忽略的 `output/gmail_*.json`。
- 打包时 `build_exe.py` 会临时把 `sce/output/` 与本机凭据搬出项目目录，避免被 `--add-data sce;sce` 打进 exe，打包结束原样还原。

#### 4.2.1 当前通道：SMTP 应用专用密码

| 项 | 值 / 说明 |
| --- | --- |
| `email.provider` | `smtp` |
| `smtp_host` / `smtp_port` | `smtp.gmail.com` / `465` |
| `use_ssl` / `use_tls` | `true` / `false`（465 走 SSL；改 587 时才用 STARTTLS） |
| `smtp_user` / `from_address` | `jianrong.yang1982@gmail.com` |
| `smtp_password` | `${SMTP_PASSWORD}`，真实值放 `.env`（Gmail 应用专用密码，16 位小写字母，不含空格） |
| Google 依赖 | `smtp` 通道只用标准库 `smtplib`，不加载 `google-*` 依赖 |

```bash
# 只读体检：对 smtp.gmail.com:465 真实 login + NOOP，不发信
.venv/Scripts/python.exe main.py --wms-check

# 打包态：真实值放 dist/.env（exe 同级），与开发态同一套体检
cd dist && main.exe --wms-check
```

要点：

- `--wms-check` 的「邮件服务登录」会真实登录，能直接验出应用密码是否正确 / 已被撤销。
- `python -m sce.order_inventory.main --test-email` 在 smtp 通道下只建连、不登录，只能证明端口可达。
- 两套发送器（15 页日报/周报、6+4 页 WMS 明细/效率报表）共用同一段 `email`，通道自动分派。
- `465 + use_ssl: true` 与 `587 + use_tls: true` 二选一，不要同时开启。

#### 4.2.2 回退通道：Gmail API + OAuth2（当前未启用）

仅当把 `email.provider` 改回 `gmail_api` 时适用。两套发送器共用 `sce/mail/gmail_client.py`，凭据文件默认落在 `sce/paths.artifacts_dir()`（开发 `sce/output/`，打包 exe 同级 `output/`）：

| 文件 | 来源 | 说明 |
| --- | --- | --- |
| `gmail_client_secret.json` | Google Cloud「桌面应用」OAuth 客户端凭据 | 项目 `mail-sender-513714`，`redirect_uris: http://localhost` |
| `gmail_token.json` | 一次性浏览器授权生成 | 含 `refresh_token`，access_token 过期自动刷新并回写 |

```bash
pip install -r requirements.txt
.venv/Scripts/python.exe -m sce.mail.gmail_auth
```

- `token.json` 的 `client_id` 必须与 `client_secret` 一致，否则刷新会被 Google 拒绝。
- Google 同意屏幕若仍是「测试」状态，`refresh_token` 仅 **7 天**有效。
- 发信 scope 为最小权限 `gmail.send`；预检用 `oauth2.googleapis.com/tokeninfo` 验真，而不是 `users.getProfile`（后者在该 scope 下会稳定 403）。
- `From` 头取 `email.from_address`，必须与 OAuth 授权账号一致或为该账号已验证的别名。

### 4.3 产物目录基准（重点）

**日志与全部报表 xlsx 落在同一个目录**，由 `sce.paths.artifacts_dir()` 唯一决定：

| 运行形态   | 产物目录                               |
| ------ | ---------------------------------- |
| 源码运行   | `sce/output/`                      |
| 打包 EXE | exe 同级 `output/`（即 `dist/output/`） |

以下配置项的值都**相对该目录**解析，不是相对各自包目录：

| 配置项                           | 当前值            | 解析结果                       |
| ----------------------------- | -------------- | -------------------------- |
| `report.output_dir`           | `"."`          | `sce/output/`              |
| `weekly.output_dir`           | `null`         | 沿用 `report.output_dir`     |
| `logging.file`                | `"report.log"` | `sce/output/report.log`    |
| `sql_error.log`（文件名固定，不新增配置项） | —              | `sce/output/sql_error.log` |
| `wms_daily.output_dir`        | `"."`          | `sce/output/`              |

> **为什么不能写 `../xxx/output`**：开发态 `order_inventory.BASE_DIR` 与 `wh_operation.BASE_DIR` 是两个不同包目录，打包态却都收敛到 exe 同级。任何「相对各自 BASE_DIR」的写法在两种模式下必然指向不同位置。统一基准 `artifacts_dir()` 解决了这个问题。
>
> `sql/` 等**代码资源**仍按各包自身目录定位，不走产物基准。
>
> 运维可用 `REPORT_OUTPUT_DIR` 环境变量显式覆盖 `wh_operation` 的产物目录（填绝对路径）。

### 4.4 调度配置

全部在 `sce/run.py::SCHEDULE_CONFIG`，**改调度不需要改服务或报表模块**。

| 任务                      | 规则  | 时间     |
| ----------------------- | --- | ------ |
| `DWD_Outbound`          | 每日  | 08:32  |
| 其余 12 个同步服务             | 间隔  | 每 5 分钟 |
| `daily`（日报，当前 14 页）     | 每日  | 20:00  |
| `weekly`（独立周报）          | 每周一 | 09:00  |
| `wms_daily`（6 页明细）      | 每日  | 21:00  |
| `wms_efficiency`（4 页效率） | 每日  | 21:00  |

12 个间隔服务：`DWD_Outbound_Dept`、`DWD_Outbound_Whole`、`DWD_Outbound_Retail_Way`、`DWD_Outbound_Whole_Way`、`DWD_Outbound_Dept_Way`、`DWD_Return_Retail`、`DWD_Return_WholeSale`、`DWD_Return_Dept`、`DWD_Discrepancy`、`DWD_Discrepancy_Outbound`、`DWD_Inbount`、`DWD_Pick`。

---

## 5. 部署方式 A：源码运行

### 5.1 部署前检查清单

- [ ] 已按第 2 节创建虚拟环境并安装依赖
- [ ] 已复制 `.env.example` 为 `.env`（开发态项目根 / 打包态 `dist/`），并填入 `DB_PASSWORD` 与 `SMTP_PASSWORD`
- [ ] `sce/config.yml` 的 `database.password` / `email.smtp_password` 保持 `${DB_PASSWORD}` / `${SMTP_PASSWORD}` 占位符，**不要写回明文**
- [ ] `sce/config.yml` 的 `email.provider: smtp`；应用密码为 16 位小写字母、不含空格
- [ ] `git check-ignore -v .env` 命中忽略规则，且 `git ls-files` 中无任何凭据 / token / `.env` 文件
- [ ] `email.smtp_host: smtp.gmail.com` / `smtp_port: 465` / `use_ssl: true` / `use_tls: false`
- [ ] 应用账号可访问 OceanBase，且 `session_time_zone` 符合预期
- [ ] 邮件通道体检通过（`python main.py --wms-check` 的「邮件服务登录」为 OK，只登录不发信）
- [ ] `sce/output/` 可写（日志与全部报表 xlsx 都在这里）
- [ ] `sce/services/dbsync/` 下 13 个服务模块可被加载（`python main.py --list` 会显示「已加载 13 个」）

### 5.2 只读 / 离线验证（推荐先跑）

```bash
# 列出 13 个服务、4 个报表任务、17 条调度计划 —— 不连库、不发信
python main.py --list

# 离线出表：用样例数据生成 6 页明细 + 4 页效率，不连库、不发信
python main.py --wms-daily --wms-efficiency --wms-dry-run
python -m sce.wh_operation.cli --dry-run
```

验证后产物落在 `sce/output/`；如不需要保留，删除 `仓库运营日报-*.xlsx` 与 `Work Efficiency Report-*.xlsx` 即可（清理脚本只匹配已知前缀，不会误删 `Warehouse_Operations_*`）。

```bash
# 只读部署预检：库连通 / 登录 / 依赖表 / 时区 / 发信配置，不发信（会连库）
python main.py --wms-check
python -m sce.wh_operation.cli --check

# 单项连通性测试
python -m sce.order_inventory.main --test-db
python -m sce.order_inventory.main --test-email
```

### 5.3 启动常驻调度

```bash
python main.py
# 等价：python -m sce.run
```

启动时依次：初始化统一日志 → 校验口令非空 → 加载 13 个服务 → 测试数据库连接 → 注册 17 条调度 → 进入 `while True: schedule.run_pending()`。单任务异常会被捕获，不影响其他任务。

生产环境建议用计划任务 / 服务托管（如 Windows 任务计划程序或 NSSM）保证进程常驻与异常重启。

---

## 6. 部署方式 B：打包 EXE

### 6.1 前提与强烈警告

- 需要 PyInstaller（当前 6.22.3）。
- ⚠️ **`build_exe.py` 会先删除整个 `build/` 与 `dist/`，再用 `sce/config.yml` 覆盖 `dist/config.yml`。**  
  执行前必须**单独备份 `dist/`**（尤其现场可能改过的 `config.yml` 与 `services/`）。

```bash
# 备份（示例）
xcopy /E /I /Y dist dist_backup_YYYYMMDD

python build_exe.py
```

### 6.2 打包产物

```
dist\
├── main.exe
├── config.yml          # 由 sce/config.yml 复制，仅 ${...} 占位符（可提交）
├── .env                # ★ 本机凭据（exe 同级，被 .gitignore 忽略，绝不打进 exe）
├── output\             # 运行时自动创建：report.log + sql_error.log + 全部 xlsx + OAuth 凭据
├── sql\                # order_inventory 的 14 个 SQL
├── services\           # 可修改的服务 SQL
└── _internal\          # PyInstaller 依赖
```

`build_exe.py` / `main.spec` 的 hidden imports 已声明 `sce.config`、`sce.logging_setup`、`sce.timezone`、`sce.paths` 及两个报表子系统的延迟导入模块。

### 6.3 运行

```bash
cd dist
# 首次部署：copy ..\.env.example .env 后填入 DB_PASSWORD / SMTP_PASSWORD
main.exe --list          # 凭据由 dist/.env 或同名系统环境变量注入
main.exe                 # 常驻调度
```

---

## 7. 运维命令速查

| 命令                                                                             | 作用                   |  连库 |  发信 |
| ------------------------------------------------------------------------------ | -------------------- | :-: | :-: |
| `python main.py`                                                               | 常驻调度（全部 17 条）        |  是  | 按任务 |
| `python main.py --list`                                                        | 列出服务 / 报表 / 调度计划     |  否  |  否  |
| `python main.py --service DWD_Outbound`                                        | 手动执行单个同步服务           |  是  |  否  |
| `python main.py --all`                                                         | 执行所有 enabled 同步服务    |  是  |  否  |
| `python main.py --report daily`                                                | 手动生成日报（14 页）         |  是  |  是  |
| `python main.py --report weekly`                                               | 手动生成独立周报             |  是  |  是  |
| `python main.py --report wms_daily`                                            | 手动生成 6 页明细           |  是  |  是  |
| `python main.py --report wms_efficiency`                                       | 手动生成 4 页效率报表         |  是  |  是  |
| `... --no-email`                                                               | 搭配 `--report`，只出表不发信 |  是  |  否  |
| `python main.py --wms-check`                                                   | 只读部署预检               |  是  |  否  |
| `python main.py --wms-daily --wms-efficiency --wms-dry-run`                    | 离线样例出表 6+4 页         |  否  |  否  |
| `python -m sce.wh_operation.cli --dry-run`                                     | 离线样例出表 6+4 页         |  否  |  否  |
| `python -m sce.wh_operation.cli --once --no-mail`                              | 立即跑一次，只出表            |  是  |  否  |
| `python -m sce.wh_operation.cli --once --only efficiency`                      | 只跑效率报表（默认发信）         |  是  |  是  |
| `python -m sce.order_inventory.main --run-now --no-email`                      | 手动出日报，不发信            |  是  |  否  |
| `python -m sce.order_inventory.main --run-now --weekly --base-date 2026-11-01` | 补生成指定基准日周报（默认发信）     |  是  |  是  |

---

## 8. 产物与日志

### 8.1 文件清单

| 文件                                   | 生成方                    | 说明                                                                   |
| ------------------------------------ | ---------------------- | -------------------------------------------------------------------- |
| `report.log`                         | `sce/logging_setup.py` | 主日志：INFO/WARNING 运行记录 + 效率报表成功 SQL 审计，所有模块共用同一 `RotatingFileHandler` |
| `sql_error.log`                      | `sce/logging_setup.py` | SQL 执行失败专用日志：完整 SQL + 真实报错，独立 handler / 独立轮转，`propagate=False`       |
| `Warehouse_Operations_Daily_*.xlsx`  | `order_inventory`      | 日报（当前 14 页，见第 1 节命名说明）                                               |
| `Warehouse_Operations_Weekly_*.xlsx` | `order_inventory`      | 独立周报（按货主分页，1~N 页）                                                    |
| `仓库运营日报-*.xlsx`                      | `wh_operation`         | 6 页明细日报                                                              |
| `Work Efficiency Report-*.xlsx`      | `wh_operation`         | 4 页效率报表                                                              |

### 8.2 日志

- 轮转：`max_bytes = 10485760`（10 MB）、`backup_count = 7`，编码 UTF-8。
- 时间戳按业务时区 `Asia/Muscat` 输出。
- `setup_logging()` **幂等**：重复调用不会叠加 handler，也不会产生重复日志行。root logger 装文件 + 控制台两个 handler；`sce.file` 为 file-only logger（`propagate=False`），供 `engine.write_log()` 保持「只写文件、不打印」；`sce.sql_error` 是 SQL 错误专用 file-only logger，指向 `sql_error.log` 的独立 `RotatingFileHandler`，两者互不干扰。
- 不再生成 `sce/logs/sce_*.log`、`db_sync_*.log` 或 `wh_operation/logs/wms_daily.log`。
- **效率报表 SQL 审计日志**：执行 `python main.py --report wms_efficiency` 时，4 张页各自把「参数插值后的完整 SQL」写进主日志 `report.log`，走 `sce.file` file-only logger，不刷控制台。日志块以 `[SQL] BEGIN <sql文件名> params={...}` 开始、`[SQL] END-SQL` 结束，随后一行 `[SQL] DONE ... rows=N elapsed=Xs`。SQL 由 `pymysql.Cursor.mogrify()` 把 `:startDate` / `:endDate` 换成日期字面量，`DATE_FORMAT('%Y-%m-%d')` 的 `%` 也已正确还原，可整段复制到 MySQL 客户端复现。
- 该行为由 `sce/wh_operation/dao/base.py::query(..., log_sql=True)` 显式开启，目前只有 4 个效率 handler 使用；明细日报、部署预检、`--dry-run` 默认不记录。若要把明细日报也纳入审计，在对应 `dao/*_dao.py` 的 `query()` 调用加 `log_sql=True` 即可。
- **SQL 错误日志（独立文件，与 `log_sql` 开关无关）**：只要 `cur.execute()` 抛错（1054 列不存在、1064 语法错、权限/超时等），都会把「参数插值后的完整 SQL + 真实报错」写进 **独立的 `sce/output/sql_error.log`**（`ERROR` 级别、file-only，不刷控制台、不回流 `report.log`；`report.log` 不再出现 `[SQL-ERROR]`）。日志块以 `[SQL-ERROR] BEGIN label=<来源> params={...} error=<异常类型: 报错文本>` 开始、中间是完整 SQL、`[SQL-ERROR] END-SQL label=<来源>` 结束，可整段复制到 MySQL 客户端复现。`error_label` 由调用方标注：报表 SQL 用 `.sql` 文件名，预检用 `preflight.table.<表>` / `preflight.freshness.<表>.<列>` / `preflight.timezone`；未标注时为 `ad-hoc`。文件名固定，不新增配置项；成功 SQL 审计仍写 `report.log` 且只有效率报表开启，失败 SQL 全量写 `sql_error.log`。


### 8.3 清理策略

| 子系统     | 保留天数 | 文件名前缀白名单                                          |
| ------- | ---- | ------------------------------------------------- |
| 日报      | 7    | `Warehouse_Operations_Daily_`                     |
| 周报      | 30   | `Warehouse_Operations_Weekly_`                    |
| 明细 / 效率 | 90   | `仓库运营日报`、`作业效率报表`、`Work Efficiency Report`、`WMST` |

清理只删除匹配白名单的 `.xlsx`。共用同一目录**不会**误删其他子系统的报表文件。

---

## 9. 故障排查

| 现象                                                                      | 原因与处理                                                                                                                                                                                                                                                                                                                                                                                                                                                        |
| ----------------------------------------------------------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------ |
| 打包版 `ModuleNotFoundError: sce.timezone` / `sce.paths`                   | `dist/main.exe` 是旧构建。按第 6 节重新执行 `python build_exe.py`（先备份 `dist/`）。                                                                                                                                                                                                                                                                                                                                                                                          |
| 打包版日志/报表写到旧路径                                                           | 同上：旧 exe 不含 `artifacts_dir()` 逻辑。                                                                                                                                                                                                                                                                                                                                                                                                                            |
| 日志时间戳不对 / 时区解析告警                                                        | 确认 `tzdata` 已安装；`sce.timezone.resolve_tzinfo()` 对 GMT+4 家族会回退固定偏移，未知时区返回 `None` 并退本地时间。                                                                                                                                                                                                                                                                                                                                                                      |
| SMTP 535 认证失败（当前通道）                              | `email.smtp_password` 需为 Gmail **应用专用密码**（16 位、不含空格）而非登录密码；确认账号已开启两步验证、应用密码未被撤销，`use_ssl: true` / 端口 465 组合正确。                                                                                                                                                                                                                                                                                                                                                        |
| `Gmail API 依赖未安装`（仅 gmail_api 回退时）                                                        | 用 `.venv/Scripts/python.exe` 运行，或执行 `pip install -r requirements.txt`；未装依赖不影响报表生成与 `--list`。                                                                                                                                                                                                                                                                                                                                                                       |
| `OAuth token 不存在 / 缺少 refresh_token`（仅 gmail_api 回退时）                                    | 执行 `python -m sce.mail.gmail_auth` 做一次性浏览器授权；脚本以 `prompt=consent` + `access_type=offline` 确保拿到 refresh_token。                                                                                                                                                                                                                                                                                                                                                              |
| `token.json 的 client_id 与 client_secret 不匹配`（仅 gmail_api 回退时）                             | 该 token 是另一份 OAuth 客户端签发的。改用对应的 `client_secret`，或重新执行 `gmail_auth` 用当前凭据授权。                                                                                                                                                                                                                                                                                                                                                                              |
| 发信 403 `insufficient authentication scopes`（仅 gmail_api 回退时）                                | token 不含 `gmail.send` / `mail.google.com`。重新授权，勿手工编辑 `token.json` 的 scopes。                                                                                                                                                                                                                                                                                                                                                                                           |
| 定时任务突然发不出信（此前正常）                                                     | 当前 SMTP 通道先查应用密码是否被撤销、账号是否改过密码（改密码会使全部应用密码失效）；若已切回 OAuth2，则多为同意屏幕「测试」状态下 refresh_token 7 天过期。                                                                                                                                                                                                                                                                                                                                                                                                     |
| 启动时报「database.password 为空或仍是 `${DB_PASSWORD}` 占位符」 | `.env` 缺失或变量名写错：复制 `.env.example` 为 `.env`（开发放项目根、打包放 `dist/`）并填入 `DB_PASSWORD`，或设置同名系统环境变量后重启。不要往 `config.yml` 写明文。 |
| `fetch failed`（dry-run）                                                 | 离线模式须由桥接层传入 `sample_data.SAMPLE`；当前代码已修复，若复现检查 `report_jobs.py`。                                                                                                                                                                                                                                                                                                                                                                                             |
| 产物散落到多个目录                                                               | 检查 `sce/config.yml` 的四个产物配置项是否被改成相对各自包目录的形式；应统一相对 `artifacts_dir()`。                                                                                                                                                                                                                                                                                                                                                                                         |
| 预检第 7 项出现 `OperationalError: (1054, "Unknown column 'operatedate'")`    | **预期输出，不是故障**。`preflight.py::FRESHNESS_COLUMNS` 刻意保留了源项目 `dd` 迁入的两条错列 `imimportsum.operatedate` / `umuntreadsum.operatedate`，生产库这两张「单据主表」只有 `sheetdate`(date) 与 `checkdate`(timestamp)；`operatedate` 属于作业明细表 `iminstockitem` / `iminstock` / `imchecksum`。看同表 `sheetdate` / `checkdate` 两行即为真实新鲜度，报表 SQL 用的是 `iminstockitem.operatedate`，不受影响。这两条 1054 还会以 `[SQL-ERROR] label=preflight.freshness.*` 落到独立的 `sce/output/sql_error.log`，是刻意保留的**预期日志**，不是新增故障。 |
| 日报报 `ProgrammingError: (1064, ... near 'then 'initial' ...' at line 3)` | `container_receiving.sql` 顶部两列状态转换漏写 `WHEN`：OceanBase(MySQL 模式) 只支持 `CASE WHEN <条件> THEN ... ELSE ... END`，`Case 列=0 then ...` 非法。已修正为 `CASE WHEN Receiving_Status = 0 THEN 'initial' ...`，并把两列值由数字 `0/100` 变为 `initial` / `finish`。                                                                                                                                                                                                                         |
| 日志出现 `fetch failed: <页>` 但任务仍显示「执行成功」                                   | **`report_service` 对单页取数失败只记日志并跳过该页，不中止任务**——报表会以 N-1 页照常保存并发信（曾发生 5 页日报误发）。务必核对日志 `workbook saved ... (N sheets)` 的页数；明细日报应为 **6 sheets**，效率报表 4 sheets。                                                                                                                                                                                                                                                                                                    |

排障入口：`sce/output/report.log`（运行记录、INFO/WARNING 与效率报表成功 SQL 审计）+ `sce/output/sql_error.log`（SQL 执行失败的完整 SQL 与真实报错，ERROR 级别）。

---

## 10. 备份与回滚

| 备份目录                                     | 内容                                                             | 2026-11-04 复核状态       |
| ---------------------------------------- | -------------------------------------------------------------- | --------------------- |
| `_artifacts_backup_20261104-133422\`     | 产物目录统一前的 3 个文件 + `manifest.json` + `migration.json`（含 SHA-256） | ✅ **现存**（`sce/` 子目录下） |
| `_dedup_backup_20261104-130531\`         | 方案 A 去重前的 15 个文件 + `manifest.json`                             | ⚠️ 已不在项目目录            |
| `_refactor_backup_20261104-122332\`      | 目录重构前的完整 `sce` 与根目录文件                                          | ⚠️ 已不在项目目录            |
| `sce/_migration_backup_20261104-115927\` | 初始迁移前的配置与调度快照                                                  | ⚠️ 已不在项目目录            |

> ⚠️ **回滚能力现状**：目前项目目录内**只有产物目录调整这一份可用快照**。  
> 方案 A 去重、目录重构、初始迁移三份备份在本机已不存在（全项目 `find` 仅命中  
> `_artifacts_backup_20261104-133422`）。若需回滚到这些阶段，请先从回收站 /  
> 离线副本恢复备份，或依赖版本库；不要按本文档旧版说明直接假设备份仍在。  
> `delivery_plan_a.html` 第四节仍按交付当时的状态描述了这些备份，请以本表为准。

回滚产物目录调整时按 `migration.json` / `manifest.json` 的路径映射复制回去；  
若将来恢复到方案 A 之前，还需删除新增的公共模块（如 `sce/timezone.py`、`sce/paths.py`）。  
备份目录均为只读快照，不参与运行，也**不要**计入产物/日志盘点。

> 代码目前未纳入版本控制：`sce/` 在 git 中仍为 untracked（仅 `.idea/` 等少数文件已 staged）。  
> 建议部署前自行提交一次基线，否则上述三份历史备份缺失时没有兜底。

---

## 11. 已知注意事项  

1. **`dist/` 当前是旧构建**：`dist/main.exe` 不含 `artifacts_dir()` 逻辑，`dist/config.yml` 仍写着旧的 `file: "./logs/report.log"`。二者会在重新打包时被整体替换；不要只改其中一个。
2. **`--add-data sce;sce` 与凭据隔离**：整包添加会把 `sce/output/` 一并打进 `_MEIPASS/sce/output/`，该副本不参与运行（运行时用 exe 同级 `output/`），但可能把 `gmail_token.json` 等凭据带进 exe。`build_exe.py` 现已在打包前把 `sce/output/` 与 `sce/` 下误放的 `.env` 临时搬到系统临时目录，并备份 `dist/.env` / `dist/output/`，打包结束后原样还原；**不要只改 `main.spec`**（见第 6 条）。
3. **三处 `getattr(sys, "frozen", False)` 刻意保留**：位于 `engine.py` / `run.py` / `order_inventory/main.py` 的 bootstrap 阶段，在 `import sce.*` 之前，`sys.path` 尚未注入、`sce` 包可能不可导入。改成 `sce.paths.is_frozen()` 会造成启动期循环依赖并破坏打包入口。**不要再合并**；`sce/paths.py::is_frozen()` 内的同名调用是唯一实现。
4. **兼容薄壳与真实调用方要分清**：`sce/config.py::_abs` 和  
   `sce/wh_operation/common/logging_conf.py::setup_logging` 内部已无调用方，按零行为变化原则保留；  
   但 `sce/order_inventory/main.py::_abs` **仍在被使用**（212 / 308 行定位 `sql/` 目录），  
   不是死代码，误删会导致所有 Sheet 的 SQL 文件找不到。
5. **凭据隔离**：`config.yml` 只含占位符，可提交；`.env` / `credentials.json` / `gmail_*.json` 含真实值，均被 `.gitignore` 忽略，分发或备份时按敏感文件处理，绝不打进 exe。历史提交里的旧口令已泄露，必须轮换。
6. **`main.spec` 是构建产物**：`build_exe.py` 以命令行方式调用 PyInstaller 会覆盖它；如需自定义打包，改 `build_exe.py` 而不是只改 spec。

---

## 附录：一键验证（不连库、不发信）

```bash
cd D:\WestlakeGroup\code\Project
python -m compileall -q sce
python main.py --list
python main.py --wms-daily --wms-efficiency --wms-dry-run
python -m sce.wh_operation.cli --dry-run
```

预期：上述命令退出码均为 0；`python main.py --list` 显示「已加载 13 个 / 共 17 条」；  
`sce/output/` 中出现 6 页明细与 4 页效率两个 xlsx；`report.log` 正常增长；同目录固定生成第二个 `.log` 文件 `sql_error.log`（初始化即建，无 SQL 失败时为空，属预期行为）；  
全项目 `.log` / `.xlsx` 只分布在 `sce/output/` 一个目录。  
验证完成后可删除 `仓库运营日报-*.xlsx` 与 `Work Efficiency Report-*.xlsx` 两份样例产物  
（不要删 `Warehouse_Operations_*`）。

> 本附录已于 2026-11-04 13:53 实跑：`compileall` / `--list` / 统一入口 dry-run /  
> `wh_operation.cli --dry-run` 全部 rc=0，上述预期逐项成立，样例 xlsx 已清理。
