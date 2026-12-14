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
| 报表任务   | 4      | 日报、独立周报、6 页明细日报、8 页效率报表             |
| 调度条目合计 | **17** | 定义在 `sce/run.py::SCHEDULE_CONFIG`   |

两个报表子系统并存、互不改动工作簿：

- `sce/order_inventory/` — 日报（当前 18 页，含月口径「汇总总览 Overview」）+ 独立周报（1 个 SQL 文件 / 15 个 @query）
- `sce/wh_operation/` — 6 页明细日报 + 8 页效率报表（14 个 SQL，两封独立邮件 / 两个独立附件）

> **命名说明**：`order_inventory` 在项目里习称「17 页日报」，因为 `config.yml::sheets` 配了 17 项；  
> 但当前 `weekly.include_in_daily: false`，周报页不进日报工作簿；而「11 呆滞库存明细」页与  
> 「10 呆滞库存」共用同一 SQL、不单独占 `sheets` 条目。因此 `generate_full_report()` 实际生成  
> **18 页**（使用说明 + 汇总总览 + 16 个明细页）。把该项改回 `true` 会多出周报页（→ 19 页）。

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
│   ├── sql_jobs.py             # 纯 SQL 作业执行器（services/dbsync/*.sql）
│   ├── services\               # 13 个同步服务模块（在 dbsync\ 下，另有 __init__.py）
│   │   └── dbsync\             # 同步服务 .py + 每日 SQL 作业脚本（dwd_category_fill.sql）
│   ├── order_inventory\        # 日报（当前 18 页）/ 周报（sql\ 17 个）
│   ├── wh_operation\           # 6+8 页明细 / 效率（sql\ 14 个）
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

| 段                              | 用途                                                                    |
| ------------------------------ | --------------------------------------------------------------------- |
| `timezone`                     | 业务时区 `Asia/Muscat`（日志时间戳、报表基准日）                                       |
| `database`                     | OceanBase / MySQL 连接（含 `session_time_zone: "+04:00"`）                 |
| `email`                        | 发信通道（`provider` + `smtp_*` / `gmail` 回退）、发件人、收件人、抄送、主题模板（**全项目唯一来源**） |
| `report` / `sheets` / `weekly` | 日报 / 周报配置（`sheets` 共 15 项）                                            |
| `schedule`                     | 历史参考，实际调度以 `sce/run.py` 为准                                            |
| `logging`                      | 唯一日志配置（级别、格式、轮转；主日志与 `sql_error.log` 共用同一组轮转参数）                       |
| `wms_daily`                    | 6+8 页子系统专有参数（含 `efficiency` 子段）                                       |

四封报表邮件的收件人 / 抄送取值（子段留空即回退到顶层 `email`）：

| 邮件       | To                                             | Cc                                  |
| -------- | ---------------------------------------------- | ----------------------------------- |
| 18 页日报   | `email.to`                                     | `email.cc`                          |
| 周报       | `weekly.to` → 空则 `email.to`                    | `weekly.cc` → 空则 `email.cc`         |
| WMS 明细日报 | `wms_daily.mail.to` → 空则 `email.to`            | `wms_daily.mail.cc` → 空则 `email.cc` |
| WMS 效率报表 | `wms_daily.efficiency.mail.to` → 空则 `email.to` | 同左，回退 `email.cc`                    |

当前 `email.cc` = `itd@mumuso.ae`（Rocky）+ `wmsp.manager@mumuso.ae`（Yang Jianrong）。  
注意两点：

- 周报的 cc 回退用 `or` 判断 —— `weekly.cc: []` 是**显式空列表**，用 `dict.get(key, default)` 会拿到 `[]` 而不回退，导致周报没有抄送（已修）。
- 同一地址不要同时出现在 `to` 和 `cc`，客户端虽会去重，但 `wmsp.manager` 现在只作抄送。

`wms_daily.efficiency` 的统计区间（2026-11-04 起改为「滚动一个月、含当天」）：

| 配置项           | 当前值             | 含义              |
| ------------- | --------------- | --------------- |
| `date_range`  | `"LAST_N_DAYS"` | 滚动 N 天，不再按自然月月初 |
| `last_n_days` | `30`            | 含首尾共 30 天       |

`sce/wh_operation/efficiency_service.py::resolve_period()` 返回 `biz_date - (N-1) ~ biz_date`，例如业务日 `2026-11-04` → `2026-10-06 ~ 2026-11-04`，**含当天**。8 张效率页 SQL 均为 `date(...) >= :startDate AND date(...) <= :endDate`（含边界），工作簿标题与邮件主题 `{period}` 都显示该区间。改回月初至今把 `date_range` 设为 `MTD`（此时 `last_n_days` 不生效）；`CUSTOM` 尚未配置固定起止日，会告警并回退 MTD。

### 4.1.1 环境 profile：dev / prod（2026-11-18 新增）

**`config.yml` 是生产基准，`config.<profile>.yml` 是差异覆盖层。** 需要连测试库时不要改基准文件，只新增覆盖层。

| 项   | 说明                                                                                                     |
| --- | ------------------------------------------------------------------------------------------------------ |
| 基准  | `sce/config.yml`（打包态 exe 同级 `config.yml`）                                                              |
| 覆盖层 | 同目录 `config.<profile>.yml`，如 `sce/config.dev.yml`                                                      |
| 触发  | `--env dev`（命令行）或 `SCE_ENV=dev`（环境变量）；两者都没有 = `prod`                                                   |
| 合并  | dict 递归合并；**list 与标量整体替换**（`email.to` 写了就整段换掉，不追加）                                                     |
| 加载点 | `sce/config.py::load_config()`，`sce/run.py` 在 import engine 之前把 `--env` 写进 `SCE_ENV`（engine 在模块级就加载配置） |

```bash
python main.py --env dev --report daily --no-email   # 用 dev 覆盖层出表，不发信
python main.py --env dev --wms-check                 # 按 dev 口径体检
set SCE_ENV=dev && python main.py                    # Windows 常驻调度
export SCE_ENV=dev && python main.py                 # bash / Git Bash
python main.py --list                                # 不传 = prod，行为与旧版完全一致
```

三种触发方式优先级：`--env` > 系统环境变量 `SCE_ENV` > 项目根 `.env` 里的 `SCE_ENV`。

**本机默认 dev 的推荐做法**：在项目根 `.env` 追加一行 `SCE_ENV=dev`，之后所有 `python main.py`（含 PyCharm 绿色三角、两个独立入口）都按 dev 跑，不用每次加参数。原因是 `load_config()` 先 `_load_dotenv()` 注入环境变量、再读 `current_profile()`。要临时回生产加 `--env prod` 即可。

⚠️ 该写法对**整台机器**生效。同一台机器既跑测试又跑生产时，别写进 `.env`，改用 PyCharm 运行配置的环境变量或 `--env` 参数区分。

四条硬规则：

1. **覆盖层缺失即硬失败**。`--env dev` 但 `config.dev.yml` 不存在 → 直接报错退出（退出码 2），**绝不静默回落生产库**，否则就是「以为在测试、其实在写生产」。
2. **启动横幅必打印目标库**。每次运行首两行是 `[ENV] profile=… 配置=…` 与 `[ENV] 数据库: host:port/db`。若覆盖层没改 `database.host`，追加 `[!] dev profile 仍指向生产库`——此时同步服务 / SQL 作业会**真实修改生产数据**，务必先改地址。
3. **覆盖层不进 exe**。`build_exe.py` 打包前把 `sce/config.*.yml` 一并移入 `.build_shelter/`，打包结束还原；`dist/` 只放基准 `config.yml`。
4. **口令仍走 `.env`，不写覆盖层**。开发机项目根 `.env` 填测试库口令即可；覆盖层只放连接参数差异（host / port / user / database）。

当前 `sce/config.dev.yml` 只写了两处差异：`email.to`（dev 只发 jim 与 wmsp.manager，**整段替换**）与注释状态的 `database` 段（取消注释填 `host` 即生效，`port`/`user` 不写则继承）。**不要整份复制 `config.yml` 到覆盖层**——`sheets` / `wms_daily.sheets` 是列表、会整体替换，复制等于把页配置冻结在那一刻，以后基准新增页面 dev 下永远看不到。

另外 `schedule.enabled` 是 APScheduler 时代遗留字段，**当前没有任何代码读取**（实际调度硬编码在 `sce/run.py::SCHEDULE_CONFIG`）。dev 下要避免定时器跑生产，唯一办法是不启动常驻调度（不执行不带子命令的 `python main.py`），只用 `--report` / `--sql-job` 手动触发。

**测试库口令与生产不同时**：不要改根 `.env` 的 `DB_PASSWORD`——改完 `--env prod` 就连不上生产了。正确做法是在根 `.env` 追加一行 `DB_PASSWORD_DEV=...`，覆盖层里写 `password: "${DB_PASSWORD_DEV}"`。`load_config()` 的顺序是「yaml 合并 → `_resolve_env()` 解析占位符」，所以覆盖层里的占位符一定生效，两套口令并存、互不影响。

`--wms-check` 的「配置加载」一项也会带上 profile 标识，例如 `库 iscewmsdb@…（profile=dev，覆盖层 config.dev.yml，[!] 仍指向生产库）`。


### 4.2 凭据与安全

**核心原则：配置与凭据分离。** `sce/config.yml` / `dist/config.yml` 只写占位符，是可提交模板；真实值只存在于本机 `.env`（或同名系统环境变量）。

| 占位符                | 配置字段                  | 真实值来源                             |
| ------------------ | --------------------- | --------------------------------- |
| `${DB_PASSWORD}`   | `database.password`   | `.env` 的 `DB_PASSWORD` / 系统环境变量   |
| `${SMTP_PASSWORD}` | `email.smtp_password` | `.env` 的 `SMTP_PASSWORD` / 系统环境变量 |

- 首次部署：复制 `.env.example` 为 `.env`，填入两个真实值。开发态放**项目根** `.env`；打包态放 **exe 同级** `dist/.env`。`sce/config.py::load_config()` 按 `app_dir/.env → 父目录/.env → cwd/.env` 查找并注入，只读一次、不覆盖已有的系统环境变量。
- `.gitignore` 已忽略 `.env` / `.env.*`（放行 `.env.example`）/ `credentials.json` / `*client_secret*.json` / `*token*.json` / `gmail_*.json` / `sce/output/` / `dist/output/` / `*.log` / `*.xlsx` / `__pycache__/` / `build/` / `dist/main.exe` / `main.spec`。**`.gitignore` 对已被跟踪的文件无效**，历史里的产物已用 `git rm --cached` 移出索引（磁盘文件保留）。
- 当前发信通道为 **Gmail SMTP + 应用专用密码**（`email.provider: smtp`，发件人 `jianrong.yang1982@gmail.com`）。应用密码 16 位小写字母、不含空格，账号需开启两步验证。
- ⚠️ **历史泄露提醒**：仓库首个提交（已推送到 GitHub）曾含明文数据库口令与旧 163 授权码，`.gitignore` 无法追溯消除。**必须**在数据库后台轮换该口令、在邮箱后台撤销旧授权码；轮换后只更新本机 `.env`，不要写回 `config.yml`。当前 Gmail 应用密码未进过历史提交，但仍应视为敏感值。
- `email.gmail` 段与 `sce/mail/` 模块保留作 **OAuth2 回退通道**：把 `provider` 改回 `gmail_api` 即可切回，凭据仍放被忽略的 `output/gmail_*.json`。
- 打包时 `build_exe.py` 会临时把 `sce/output/` 与本机凭据搬出项目目录，避免被 `--add-data sce;sce` 打进 exe，打包结束原样还原。

#### 4.2.1 当前通道：SMTP 应用专用密码

| 项                            | 值 / 说明                                                     |
| ---------------------------- | ---------------------------------------------------------- |
| `email.provider`             | `smtp`                                                     |
| `smtp_host` / `smtp_port`    | `smtp.gmail.com` / `465`                                   |
| `use_ssl` / `use_tls`        | `true` / `false`（465 走 SSL；改 587 时才用 STARTTLS）             |
| `smtp_user` / `from_address` | `jianrong.yang1982@gmail.com`                              |
| `smtp_password`              | `${SMTP_PASSWORD}`，真实值放 `.env`（Gmail 应用专用密码，16 位小写字母，不含空格） |
| Google 依赖                    | `smtp` 通道只用标准库 `smtplib`，不加载 `google-*` 依赖                 |

```bash
# 只读体检：对 smtp.gmail.com:465 真实 login + NOOP，不发信
.venv/Scripts/python.exe main.py --wms-check

# 打包态：真实值放 dist/.env（exe 同级），与开发态同一套体检
cd dist && main.exe --wms-check
```

要点：

- `--wms-check` 的「邮件服务登录」会真实登录，能直接验出应用密码是否正确 / 已被撤销。
- `python -m sce.order_inventory.main --test-email` 在 smtp 通道下只建连、不登录，只能证明端口可达。
- 两套发送器（15 页日报/周报、6+8 页 WMS 明细/效率报表）共用同一段 `email`，通道自动分派。
- `465 + use_ssl: true` 与 `587 + use_tls: true` 二选一，不要同时开启。

#### 4.2.2 回退通道：Gmail API + OAuth2（当前未启用）

仅当把 `email.provider` 改回 `gmail_api` 时适用。两套发送器共用 `sce/mail/gmail_client.py`，凭据文件默认落在 `sce/paths.artifacts_dir()`（开发 `sce/output/`，打包 exe 同级 `output/`）：

| 文件                         | 来源                            | 说明                                                        |
| -------------------------- | ----------------------------- | --------------------------------------------------------- |
| `gmail_client_secret.json` | Google Cloud「桌面应用」OAuth 客户端凭据 | 项目 `mail-sender-513714`，`redirect_uris: http://localhost` |
| `gmail_token.json`         | 一次性浏览器授权生成                    | 含 `refresh_token`，access_token 过期自动刷新并回写                  |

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

| 任务                            | 规则  | 时间                         |
| ----------------------------- | --- | -------------------------- |
| 13 个同步服务                      | 间隔  | 每 5 分钟（`DWD_Pick` 每 10 分钟） |
| `daily`（日报，15 个业务页 + 说明 + 总览） | 每日  | 21:30                      |
| `weekly`（独立周报）                | 每周日 | 22:00（覆盖**本周一~本周日**）       |
| `wms_daily`（明细日报）             | 每日  | 08:00（**周日不发送**）           |
| `wms_efficiency`（效率报表）        | 每日  | 21:00（**周日不发送**）           |
| `dwd_category_fill`（SQL 作业）   | 每日  | 03:00                      |

「周日不发送」由条目字段 `skip_days: ["sunday"]` 控制：任务仍按 `daily` 注册，到点先判星期，  
命中则打印 `跳过任务: ...` 直接返回，**不出表也不发信**。该字段同时接受  
`sunday` / `sun` / `周日` 等写法，也可写成 `["sunday", "saturday"]` 跳过多个星期。

#### 4.4.1 纯 SQL 作业（`sql_job` 条目）

只跑现成 SQL 脚本、不做抽取同步的维护性任务走这一类，与同步服务、报表任务共用同一个  
`schedule` 实例：

- 条目写法：`{"sql_job": "作业名", "type": "daily", "at": "03:00"}`（同样支持 `skip_days`）
- 脚本位置：`services/dbsync/<作业名>.sql`（开发 `sce/services/dbsync/`，打包 `exe/services/dbsync/`）
- 执行器：`sce/sql_jobs.py::run_sql_job()`，按分号切分多语句、**同一事务内执行**，任一失败整批回滚
- 安全：拒绝执行 `DROP` / `TRUNCATE` / `RENAME`；注释（`--`、`/* */`）在切分前剔除，不会产生空语句
- 手动执行：`python main.py --sql-job <作业名>`，加 `--dry-run` 试跑后回滚、只看影响行数

当前唯一作业 `dwd_category_fill`：回填 `dwd_outbound` / `dwd_inbount` 的  
`Category / Group / SubGroup / SubSubGroup`（No + Name），数据源为  
`iscemdmdb.bmgoodsowner.groupno` 前缀匹配 `iscemdmdb.bmclassowner.ownercateid`  
（前 3 / 5 / 7 / 9 位对应四级）。各段均带 `WHERE <目标列> IS NULL`，**只填空值、幂等**，  
重复执行安全。

两条必须知道的口径限制（脚本头部注释有完整说明）：

1. **排除货主 W90**：W90（Hooga）主数据不准（分类树层级是 3-6-9 而非 3-5-7-9，  
   且大量商品只登记在 W90 名下而货主字段为空），作业对 W90 的行一律不处理，  
   也不拿 W90 的登记记录反推其他货主。W90 主数据修正后去掉脚本里 3 处 W90 条件即可恢复。
2. **货主兜底定位**：`dwd_outbound` 有 94% 的行 `Owner_ID` 为空，直接按 ownerid JOIN 会一行  
   都匹配不上，故脚本改为「行上有货主用行上的，没有则用该 gdid 的唯一非 W90 货主；  
   跨多个货主登记的 gdid 直接跳过」。注意：回填只写分类列，**不写 `Owner_ID`**，  
   这些行回填后仍是「有分类、无货主」状态。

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

# 离线出表：用样例数据生成 6 页明细 + 8 页效率，不连库、不发信
python main.py --wms-daily --wms-efficiency --wms-dry-run
python -m sce.wh_operation.cli --dry-run
```

验证后产物落在 `sce/output/`；如不需要保留，删除 `Daily_WH_Ops_Report-*.xlsx` 与 `WH_Efficiency_Report-*.xlsx` 即可（清理脚本只匹配已知前缀，不会误删 `Logistics_Orders_Inventory_Report_*`）。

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

生产环境建议用计划任务 / 服务托管（如 Windows 任务计划程序或 NSSM）保证进程常驻与异常重启。Ubuntu / Linux 服务器见 5.4。


### 5.4 Ubuntu / Linux 服务器部署（源码 + systemd）

Ubuntu 上**直接跑源码**：Windows 打包出的 `main.exe` 不能跨平台运行，也不需要 PyInstaller 或 `dist/`。
以下步骤以 Ubuntu 22.04 / 24.04 为例，安装目录 `/opt/sce/Project`，服务用户 `sce`。

> 本节按项目现有源码结构与 CLI 编写，尚未在 Ubuntu 实机跑过。首次上线请先按 5.2 的顺序完成离线与只读验证，再启动常驻服务。

仓库内附一键脚本 `deploy/ubuntu_deploy.sh`，把下面的步骤串成两条命令：
`./deploy/ubuntu_deploy.sh bootstrap`（首次：装依赖 + git clone + 部署）、
`./deploy/ubuntu_deploy.sh update`（日常：git pull + 校验 + 重启）。
脚本遇到工作区有改动、缺少 `.env` 或 `.env` 中是 `SCE_ENV=dev` 时会主动停止，不会强推。
以下步骤是脚本的等价手工版本，便于按需调整。

**① 安装系统依赖、通过 git 拉取代码**

```bash
sudo apt update
sudo apt install -y python3 python3-venv python3-pip git
sudo timedatectl set-timezone Asia/Muscat   # 与 config.yml 的 timezone 一致
sudo mkdir -p /opt/sce && sudo chown -R $USER:$USER /opt/sce

# SSH（默认方式）：先生成密钥，把 ~/.ssh/id_ed25519.pub 加入仓库 Deploy key
ssh-keygen -t ed25519 -C "sce@ubuntu"
# 把公钥内容添加到 GitHub 仓库 Settings > Deploy keys，再执行：
git clone git@github.com:black-fortune-investment-it/sce.git /opt/sce/Project

# HTTPS 备选：仓库为私有，需个人访问令牌（PAT）代替口令
# git clone https://github.com/black-fortune-investment-it/sce.git /opt/sce/Project
```

默认拉取 `main` 分支；首次拉取后可用 `git -C /opt/sce/Project branch --show-current` 确认。
**默认使用 SSH Deploy key**；不要在服务器上用明文保存 PAT。若首次测试 SSH 连接，可执行 `ssh -T git@github.com` 确认公钥已被 GitHub 接受。

若无法访问 GitHub，改用 scp / rsync 传代码时，排除 `.git/`、`.venv/`、`dist/`、`build/`、`sce/output/`、`.env` 和 `*.xlsx`；此时后续「通过 git 更新」章节不适用。

**② 虚拟环境与依赖**

```bash
cd /opt/sce/Project
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
```

项目已在 Python 3.13 / 3.14 验证；Ubuntu 24.04 自带的 3.12 也可用。依赖均为跨平台包
（`pymysql` / `schedule` / `PyYAML` / `openpyxl` / `tzdata`），无 Windows 专有模块。
`tzdata` 在 Linux 上通常已由系统提供，保留依赖声明无害。

**③ 凭据与 profile**

```bash
cp .env.example .env
nano .env              # 填 DB_PASSWORD 与 SMTP_PASSWORD
chmod 600 .env
```

- `.env` 放在**项目根目录**（源码态查找链：项目根 → cwd）；systemd 的 `WorkingDirectory` 必须指向这里。
- `config.yml` 中的口令保持 `${DB_PASSWORD}` / `${SMTP_PASSWORD}` 占位符，绝不写明文。
- 生产服务器**不要设置 `SCE_ENV=dev`，也不要拷贝 `config.dev.yml`**，否则会连测试库、发给测试收件人；需要显式指定生产口径时用 `--env prod`。
- `sce/output/` 必须可写：日志与全部 xlsx 都在这里。

**④ 按顺序验证（先不要启动常驻）**

```bash
python main.py --list                                        # 不连库，列出 13 服务 / 4 报表 / 17 条调度
python main.py --wms-daily --wms-efficiency --wms-dry-run     # 离线样例出表
python main.py --wms-check                                   # 只读体检：口令 / 表 / 时区 / SMTP 登录
python main.py --report daily --no-email                     # 连库出日报但不发信
```

网络需放行：OceanBase `80.238.234.89:6883` 出站、Gmail SMTP `smtp.gmail.com:465` 出站。
若 465 被防火墙拦截，报表能出表但邮件发送失败；体检第 8 项会直接暴露该问题。

**⑤ systemd 托管常驻调度**

创建专用用户并授权（若想直接用现有账号运行，跳过这两行，把 unit 里的 `User` / `Group` 改成该账号）：

```bash
sudo useradd -r -s /usr/sbin/nologin -d /opt/sce sce
sudo chown -R sce:sce /opt/sce/Project
```

写入 `/etc/systemd/system/sce.service`：

```ini
[Unit]
Description=SCE sync and report scheduler
After=network-online.target
Wants=network-online.target

[Service]
Type=simple
User=sce
Group=sce
WorkingDirectory=/opt/sce/Project
Environment=PYTHONUNBUFFERED=1
Environment=TZ=Asia/Muscat
ExecStart=/opt/sce/Project/.venv/bin/python main.py
Restart=always
RestartSec=10

[Install]
WantedBy=multi-user.target
```

启用与观察：

```bash
sudo systemctl daemon-reload
sudo systemctl enable --now sce
sudo systemctl status sce
journalctl -u sce -f
```

调度时间由程序按 `Asia/Muscat` 计算，系统时区主要影响日志时间戳，二者保持一致更便于排查。
运行日志仍在 `sce/output/report.log` 与 `sql_error.log`，Excel 产物也在同一目录。

**⑥ 通过 git 更新代码与日常运维**

日常命令：

```bash
sudo systemctl restart sce                          # 改完 config.yml / SQL 后重启
python main.py --report weekly                      # 手动补发周报
python main.py --env prod --report daily            # 显式指定生产口径
```

标准更新流程（代码目录属主是 systemd 服务用户 `sce`，所以命令用 `sudo -u sce` 执行；
若第 ⑤ 步改成了用现有账号运行，去掉 `sudo -u sce -H` 前缀即可）：

```bash
sudo systemctl stop sce
sudo -u sce -H bash -c 'cd /opt/sce/Project && git status --short'
# 有 M / ?? 时先查明来源：本地改过的 config.yml、SQL、代码会被 pull 覆盖，
# 应先把改动提交到仓库，或确认可丢弃后再继续。
sudo -u sce -H bash -c 'cd /opt/sce/Project && git fetch origin'
sudo -u sce -H bash -c 'cd /opt/sce/Project && git log --oneline HEAD..origin/main'
sudo -u sce -H bash -c 'cd /opt/sce/Project && git pull --ff-only origin main'
sudo -u sce -H bash -c 'cd /opt/sce/Project && source .venv/bin/activate && pip install -r requirements.txt'
sudo -u sce -H bash -c 'cd /opt/sce/Project && source .venv/bin/activate && python main.py --list && python main.py --wms-check'
sudo systemctl start sce
```

- `--ff-only` 只接受快进合并，避免服务器上产生意外的合并提交或冲突；若报 `diverged`，说明本地有独立提交，应先在别处处理再重新部署。
- `.env`、`sce/output/`、`*.xlsx`、`*.log` 已被 `.gitignore` 忽略，`git pull` **不会覆盖**它们，凭据和历史产物安全。
- 若 `git fetch` 超时 / 被中断，先排查网络、代理或 SSH key，不要反复重试 `git pull`。
- 备份按第 10 节处理，务必单独保留 `.env` 与 `sce/output/`。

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
| `python main.py`                                                               | 常驻调度（全部 18 条）        |  是  | 按任务 |
| `python main.py --list`                                                        | 列出服务 / 报表 / SQL 作业 / 调度计划 |  否  |  否  |
| `python main.py --service DWD_Outbound`                                        | 手动执行单个同步服务           |  是  |  否  |
| `python main.py --all`                                                         | 执行所有 enabled 同步服务    |  是  |  否  |
| `python main.py --sql-job dwd_category_fill`                                   | 手动执行 SQL 作业（提交）      |  是  |  否  |
| `python main.py --sql-job dwd_category_fill --dry-run`                         | SQL 作业试跑后回滚，只看影响行数   |  是  |  否  |
| `python main.py --report daily`                                                | 手动生成日报（18 页）         |  是  |  是  |
| `python main.py --report weekly`                                               | 手动生成独立周报             |  是  |  是  |
| `python main.py --report wms_daily`                                            | 手动生成 6 页明细           |  是  |  是  |
| `python main.py --report wms_efficiency`                                       | 手动生成 8 页效率报表         |  是  |  是  |
| `... --no-email`                                                               | 搭配 `--report`，只出表不发信 |  是  |  否  |
| `python main.py --wms-check`                                                   | 只读部署预检               |  是  |  否  |
| `python main.py --wms-daily --wms-efficiency --wms-dry-run`                    | 离线样例出表 6+8 页         |  否  |  否  |
| `python main.py --env dev <任意子命令>`                                           | 改用 `config.dev.yml` 覆盖层（连测试库） |  按子命令 | 按子命令 |
| `set SCE_ENV=dev && python main.py`                                            | 常驻调度按 dev 跑（等价于每次带 `--env dev`） |  是  | 按任务 |
| `python -m sce.wh_operation.cli --dry-run`                                     | 离线样例出表 6+8 页         |  否  |  否  |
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
| `Logistics_Orders_Inventory_Report_*.xlsx`  | `order_inventory`      | 日报（当前 18 页，见第 1 节命名说明）                                               |
| `Weekly_WH_Ops_Report_*.xlsx` | `order_inventory`      | 独立周报（固定 6 页：周汇总总览 + 库存 + 呆滞库存 + 配送差异率 + 品牌配送满足率 + 每周作业监控） |
| `Daily_WH_Ops_Report-*.xlsx`                      | `wh_operation`         | 6 页明细日报                                                              |
| `WH_Efficiency_Report-*.xlsx`      | `wh_operation`         | 8 页效率报表                                                              |


### 8.2 日志

- 轮转：`max_bytes = 10485760`（10 MB）、`backup_count = 7`，编码 UTF-8。
- 时间戳按业务时区 `Asia/Muscat` 输出。
- `setup_logging()` **幂等**：重复调用不会叠加 handler，也不会产生重复日志行。root logger 装文件 + 控制台两个 handler；`sce.file` 为 file-only logger（`propagate=False`），供 `engine.write_log()` 保持「只写文件、不打印」；`sce.sql_error` 是 SQL 错误专用 file-only logger，指向 `sql_error.log` 的独立 `RotatingFileHandler`，两者互不干扰。
- 不再生成 `sce/logs/sce_*.log`、`db_sync_*.log` 或 `wh_operation/logs/wms_daily.log`。
- **效率报表 SQL 审计日志**：执行 `python main.py --report wms_efficiency` 时，8 张页各自把「参数插值后的完整 SQL」写进主日志 `report.log`，走 `sce.file` file-only logger，不刷控制台。日志块以 `[SQL] BEGIN <sql文件名> params={...}` 开始、`[SQL] END-SQL` 结束，随后一行 `[SQL] DONE ... rows=N elapsed=Xs`。SQL 由 `pymysql.Cursor.mogrify()` 把 `:startDate` / `:endDate` 换成日期字面量，`DATE_FORMAT('%Y-%m-%d')` 的 `%` 也已正确还原，可整段复制到 MySQL 客户端复现。
- 该行为由 `sce/wh_operation/dao/base.py::query(..., log_sql=True)` 显式开启，目前只有 4 个效率 handler 使用；明细日报、部署预检、`--dry-run` 默认不记录。若要把明细日报也纳入审计，在对应 `dao/*_dao.py` 的 `query()` 调用加 `log_sql=True` 即可。
- **SQL 错误日志（独立文件，与 `log_sql` 开关无关）**：只要 `cur.execute()` 抛错（1054 列不存在、1064 语法错、权限/超时等），都会把「参数插值后的完整 SQL + 真实报错」写进 **独立的 `sce/output/sql_error.log`**（`ERROR` 级别、file-only，不刷控制台、不回流 `report.log`；`report.log` 不再出现 `[SQL-ERROR]`）。日志块以 `[SQL-ERROR] BEGIN label=<来源> params={...} error=<异常类型: 报错文本>` 开始、中间是完整 SQL、`[SQL-ERROR] END-SQL label=<来源>` 结束，可整段复制到 MySQL 客户端复现。`error_label` 由调用方标注：报表 SQL 用 `.sql` 文件名，预检用 `preflight.table.<表>` / `preflight.freshness.<表>.<列>` / `preflight.timezone`；未标注时为 `ad-hoc`。文件名固定，不新增配置项；成功 SQL 审计仍写 `report.log` 且只有效率报表开启，失败 SQL 全量写 `sql_error.log`。


### 8.3 清理策略

| 子系统     | 保留天数 | 文件名前缀白名单                                          |
| ------- | ---- | ------------------------------------------------- |
| 日报      | 7    | `Logistics_Orders_Inventory_Report_`（含历史 `Warehouse_Operations_Daily_`） |
| 周报      | 30   | `Weekly_WH_Ops_Report_`（含历史 `Warehouse_Operations_Weekly_`） |
| 明细 / 效率 | 90   | `Daily_WH_Ops_Report`、`WH_Efficiency_Report`，及历史 `仓库运营日报`、`作业效率报表`、`Work Efficiency Report`、`WMST` |

清理只删除匹配白名单的 `.xlsx`。共用同一目录**不会**误删其他子系统的报表文件。

### 8.4 日报邮件（`order_inventory`）

日报附件 `Logistics_Orders_Inventory_Report_YYYY-MM-DD.xlsx` 随一封**英文数据交付型邮件**发出：

| 项 | 值 |
| --- | --- |
| 主题 | `[Logistics & Inventory Report] {date}`（`email.subject_template`，`{date}` 为报表基准日） |
| 正文形态 | `multipart/alternative`：HTML（5 节内嵌数据表）+ 由 HTML 反推的纯文本回退 |
| 正文生成 | `sce/order_inventory/mail_body.py::build_daily_mail_body()`，**只读本轮 `sheet_data_map`**，不重查数据库 |

正文五节与报表页签一一对应，数字与附件同源同口径：

| 节 | 内容 | 数据来源 |
| --- | --- | --- |
| 1. Container Management | 1.1 按品牌：未完成/已完成单数、PO 数量、验收数量、差异数量（滚动 30 天，表头 `Inspecting` / `Completed`）；1.2 未完成验收单逐单明细（含滞留天数，**>5 天整行标浅红**）；1.3 集装箱月度收货统计（近 12 个自然月，品牌为行、月份为列，去重标准箱号数） | 页「1 集装箱跟踪 Container Tracking」（1.1/1.2 走 `container_tracking`，1.3 走 `monthly_container`） |
| 2.1 Retail — today | 按品牌：店数、订单数、订单行数、订单数量、实际拣货箱数 | 页「3 零售发货 Retail」今日维度（`brand_period` `period='today'`） |
| 2.2 Wholesale — today | 同上（客户数） | 页「4 批发客户发货 Wholesale」今日维度 |
| 2.3 Requisition — today | 同上（部门数） | 页「5 领用部门 Requisition」今日维度 |
| 2.4 By Brand Summary | 按品牌：零售/批发/领用、出库合计、退货合计、净出库、退货率 | 页「汇总总览 Overview」按品牌月汇总（完整自然月，与 Excel 同源取数，非单元格公式） |
| 3. Delivery Fulfillment Rate | 品牌 × 月份，配送行数满足率 + 年度重算列 | 页「16 品牌配送满足率分析 Brand Fill Rate」 |
| 4. Delivery Discrepancy Rate | 品牌 × 月份，差异行数（短发 + 超发） | 页「12 配送差异 Delivery Discrepancy」⑦ 差异行数块；页「13 配送差异率 Delivery Discrepancy」为**品牌为行 × 月份为列（近 12 个月）**的两块千分比（数量差异率 / SKU 差异率），非行数。页签名受 31 字符上限限制，英文省去末尾 `Rate`（中文「差异率」已表达），页内 A1 标题仍为完整 `Delivery Discrepancy Rate` |
| 5. Inventory Management | 5.1 数量/金额/SKU 数（仅 `000000` Normal 存货地，SKU = 该存货地内 `COUNT(DISTINCT gdid)`）；5.2 **单表 12 列**：四档库龄各分 `SKU` / `Amt` 两个子列 + 四档合计 + 呆滞率（金额 = 库存数量 × `v_goods.adviceprice`，无建议零售价的品牌金额显示 `-` 且不计入合计） | 页「9 库存 Inventory」/ 页「10 呆滞库存 Slow-moving」（金额取 `Inv_amt_30d/90d/180d/Other`，与页内 D/F/H/J/L 金额列同源） |

2.1~2.3 只列**当日确有出库单据**的品牌（`brand_period` 的 `today` 行天然如此），当日无单据时输出一行 `No shipment recorded today`；2.4 与 5.x 保留全品牌行（含 0 行），与附件页签逐行对齐。5.1 的 SKU 数**不是**页「9 库存」C 列的品牌级去重值（那列跨全部存货地），而是 `000000` 存货地内的 SKU 品项数，与该页 `000000` 块的「SKU数」子列一致。

1.3 与页「1 集装箱跟踪」第三段同一份 SQL（`monthly_container`），两处都是**近 12 个自然月**（当月往前推 11 个月，每月 1 号至月末完整归集，窗口起点 = `{{MONTH_12_START}}`）；箱量口径为「去重标准箱号」——`Container_No` 匹配 `^[A-Z]{4}[0-9]+$` 才计入，非标准箱号（空值/纯数字/含符号）不计，该月可能为 0。

改版式只需改 `mail_body.py`，改主题只改 `config.yml`；二者都不影响 Excel 生成。发信前的 `--no-email` 仍可只出附件。

### 8.4.1 日报「汇总总览 Overview」（2026-11-25 改版）

旧的「运营汇总总览」（五时段 + 跨表公式，`sheet_02_overview.sql`）**已删除**，第 2 页改为复用周报总览的上下分块版式，但按**完整自然月**取数。

| 项 | 说明 |
| --- | --- |
| SQL | `sheet_19_monthly_overview.sql`：从 `sheet_15_weekly_ops.sql` 的 7 个 `brand_*` 查询派生，只把 `{{WEEKLY_START}}/{{WEEKLY_END}}` 换成 `{{MONTH_START}}/{{MONTH_END}}`，口径逐字一致 |
| 日期 | `{{MONTH_START}}` = 本月 1 号，`{{MONTH_END}}` = 当月最后一天（`calendar.monthrange`）。`QueryBuilder` 新增这两个参数；**`THIS_MONTH_END` 仍是「今天 / MTD」，不能混用** |
| 块 1 入库 | A~C 品牌编码 / 品牌名称 / 集装箱数（已完成 / 总数），D~G Inbound Receiving，H~K Inbound Putaway；**不再显示「集装箱号 Container No.」列**，但仍保留箱数（完成判定 `imimport.flag=100`，跨品牌去重） |
| 块 2 出库 | A~B 品牌，C~F 零售 / 批发 / 领用 / 出库合计，G~I 退货合计 / 净出库 / 退货率，J~L 日均差异行数 / 分配满足率 / 配送满足率，**M = 配送箱数 Delivery Boxes** |
| 配送箱数 | `brand_outbound_weekly` 外层 `SUM(x.box_count)`：内层按「品牌 × 单据类型」`COUNT(DISTINCT omdeliveritem.lpnname)` 后求和；页面数据行写 M 列、合计行 = 各品牌箱数相加（跨品牌不去重，与块 1 集装箱数口径不同） |
| 日均差异行数 | 本期差异行数 ÷ **本月已进行天数**（报表基准日为止）；周报仍是 ÷ 7 固定自然日 |
| 页名 / 标题 | 页签名仍为「汇总总览 Overview」（保持日报第 2 页位置不变），A1 改为「月汇总总览 Monthly Overview（YYYY-MM-01 ~ YYYY-MM-月末）」 |

> 周报「周汇总总览 Overview」**未受影响**：仍是 12 列 A~L、保留箱号列与标红、`÷7` 日均。两页共用 `ReportGenerator.add_overview_sheet(data, mode="weekly"/"monthly")`，`add_weekly_overview_sheet()` 是周口径的兼容包装。

### 8.4.2 日报「11 呆滞库存明细 Slow-moving Detail」新增五列（2026-11-27）

页 11 在「最近出库 Last Out Date」之后插入三列、表末追加两列，表宽由 13 列 A~M 扩到 **18 列 A~R**：

| 列 | 名称 | 取数 |
| --- | --- | --- |
| L | 30 天内下单量 Order Qty (30d) | `omExp.orderqty` |
| M | 30 天内分配量 Allocate Qty (30d) | `omExp.locateqty` |
| N | 30 天内验收量 Receiving Qty (30d) | `imchecksumitem.checkqty` |
| Q | 30 天内验收日期 Receiving Date (30d) | `MAX(imchecksum.sheetdate)` |
| R | 30 天内下单日期 Order Date (30d) | `MAX(omExp.sheetdate)` |

- SQL：`sheet_11_slow_moving.sql` 新增 2 个查询（该 SQL 共 4 个 `@query`）：
  - `@query:slow_moving_30d_outbound`：单据类型 `9123000/9123008`（零售）、`9123002`（批发）、`9123003`（领用）；窗口 `{{LAST_30_START}} ~ {{TODAY_DATE}}`（滚动 30 天含当天，按 `omexp.sheetdate` 归集，与库龄的 `lastoutdate` 不同源）。
  - `@query:slow_moving_30d_receiving`：`imchecksum` + `imchecksumitem`，排除 `flag=99` 作废单，`SUM(checkqty)`，同样按 `sheetdate` 落在滚动 30 天窗口。
  - 两个查询各自带 `MAX(t1.sheetdate)`，即窗口内最近一次下单 / 验收日期；无单据时该列留空（不写 `-`）。
- **口径确认**：业务方初版 SQL 第二列写的是 `SUM(realqty) AS Delivery_Qty`，但要求的是「分配量」；实测呆滞商品 30 天 `realqty=0` 而 `locateqty` 有值，2026-11-27 确认改用 `locateqty`，不用 `realqty`。
- 三个数量查询粒度均为「品牌 × 商品」，明细页粒度是「存货地 × 货主 × 商品」，所以同一商品跨存货地时各明细行显示相同数量；**合计行按 `(品牌, 商品)` 去重后写数值**，不能对 L/M/N 列直接 `SUM`。无 30 天内单据记 0（不是 `-`）。
- 建议零售价与库存金额顺延到 O / P 列，金额合计公式相应改为 `=SUM(P3:P<末行>)`；`freeze_panes` 仍为 `C3`。日期列格式 `yyyy-mm-dd`，合计行日期留空。
- 这些查询随页 10 的 SQL 一起执行（页 11 无独立 `sheets` 条目）；周报页 3「呆滞库存」只用 `slow_moving` 结果，不受影响。

### 8.5 工作簿双语版式（说明页 + 副标题行）

报表工作簿面向中英双语读者，正文表头一律「中文\\nEnglish」双行；2026-11-11 起补充两处结构性双语：

| 位置 | 版式 |
| --- | --- |
| 「使用说明 Guide」 | **5 列**：序号 No. / 主题 Topic（中文）/ Topic (English) / 说明 Description（中文）/ Description (English)。行 2 为表头，行 3 起为 24 条说明（序号连续），末尾空一行后为「口径参数 Inputs」块（A:B 合并放标签、C 列黄色数值格、D:E 合并放说明）。说明顺序：数据维度 → 时间口径 → ①~⑯ 各页 → 口径天数 → 日均指标 → 退货汇总 → 发货箱数 → 配色 → 更新 |
| 9 个有中文副标题的页 | 行 1 大标题、行 2 中文副标题、**行 3 英文副标题**（同底色、左对齐），其后表头与数据整体下移 1 行。涉及：① 集装箱跟踪、② 收货、③ 零售发货、④ 批发客户发货、⑤ 领用部门、⑥⑦⑧ 退货、⑫ 配送差异 |

实现要点：

- `report_generator.py::add_brand_period_sheet()` 新增 `subtitle_en` 参数；为空时**不插行**，版式与旧版逐行一致（向后兼容）。
- 行号由 `shift = 1 if has_en else 0` 统一推导，`data_start_row = 5 + ro + shift`，`freeze_panes = f"B{data_start_row}"`；合计行 `=SUM(B{data_start_row}:B{last_data_row})` 自动跟随，无需手工改。（旧「汇总总览」的跨表引用已随该页删除，现总览直接取 SQL 数据。）
- ① 集装箱跟踪页：`row = 4` 起渲染明细、冻结 `C4`；⑫ 配送差异页：整页英文说明在行 3，三套自 `row_offset = 3` 起纵向排列，冻结 `B4`。
- 改副标题文案只改各 `add_*_sheet()` 的 `subtitle` / `subtitle_en` 字符串，不涉及取数逻辑。

### 8.6 明细日报 6 页与邮件正文（`Daily_WH_Ops_Report`）

附件 `Daily_WH_Ops_Report-YYYYMMDD.xlsx`，6 页（顺序即 `wms_daily.sheets` 顺序）：

| # | Sheet | SQL | 口径 |
| --- | --- | --- | --- |
| 1 | Daily Picking | `picking_data.sql` + `picking_data_w02.sql` | 当日拣货，按货主分块；W02 按「门店 × 品类」透视成 SHOES / ACCESSORIES-GWP / SHOPPING BAGS 三列，D31 排除 |
| 2 | Container Receiving | `container_receiving.sql` | 未完成验收的收货单（flag = 0），全量不限日期 |
| 3 | Store Return | `store_return.sql` | 进行中的门店退货验收单（flag = 1），全量不限日期 |
| 4 | Stock No Pick Loc | `no_picking_location.sql` | 有库存但无拣货位 |
| 5 | PO No Pick Loc | `po_no_picking_location.sql` | 有订单但无拣货位 |
| 6 | Item Not In Pick Loc | `inv_item_not_in_pick_loc.sql` | 库存商品不在拣货位 |

主题：`[Daily WH Operations Report] {date}`（`wms_daily.mail.subject`）。**必须显式配置**：留空会回退到顶层 `email.subject_template`，与 18 页日报撞名（2026-11-12 前即为此状态）。

正文由 `sce/wh_operation/mail/daily_body.py::build_daily_mail_body()` 生成，**英文三节，每节一张按仓库（Owner_ID）汇总表 + 一张明细表**：

| 节 | 汇总表列 | 明细表 | 取数页 |
| --- | --- | --- | --- |
| 1. Daily Picking Data | Warehouse / Stores / Total SKUs / Order Qty / Order Qty w/ Shopping Bag | 门店一行（Store Code / Store Name / SKU / 两个件数） | Daily Picking |
| 2. Containers Pending Receiving Inspection | Warehouse / Pending Docs / Containers / PO Qty / Received Qty / Diff Qty / Not Putaway Qty / Oldest Receiving / Max Days | 单据一行（收货日 / 箱号 / 收货单号 / 供应商 / 数量 / 未上架 / Days） | Container Receiving |
| 3. Store Returns Pending Receiving Inspection | Warehouse / Pending Docs / Return Qty / Received Qty / Not Received Qty / Putaway Qty / Not Putaway Qty / Oldest Receiving / Max Days | 单据一行（收货日 / 门店 / 部门 / 退货单号 / 类型 / 数量 / Days） | Store Return |

口径要点：

- `report_service.run_daily_report()` 把每页 `handler.fetch()` 的结果同时交给 `handler.build()` 与正文生成器，**正文不重新查库**，因此与附件同源同口径。
- 「待验收」直接沿用两个 SQL 的既有筛选，正文不再二次过滤，明细行数 = 附件页行数。
- `Days = biz_date − 单据日期`；超过 5 天的单元格标红（`#FFC7CE`），与附件页浅红行同口径。
- `Containers` 是去重箱号数；W03（BF）不录箱号（值为 `0`），故显示 0，属预期。
- W02 在正文里显示 `DZL`（与附件块标题一致），DB 的 `owner_name` 是 `TS Warehouse`。
- 单页取数失败时该页传空列表，正文对应节显示占位文案，失败原因进正文末尾 `Data notes`。

> 附件两页（Container Receiving / Store Return）的合计行在 2026-11-12 前恒为 0：`base_handler._write_total()` 只累加 `int/float`，而 SQL 的 `SUM()` 返回 `Decimal`。已改为同时接受 `Decimal`。


### 8.7 效率报表 8 页清单（`wh_operation` 第二封邮件）

附件 `WH_Efficiency_Report-YYYYMMDD.xlsx`（旧前缀 `Work Efficiency Report`，`excel_writer.KNOWN_PREFIXES` 仍纳入清理）。前 7 页为「货主 × 日期」聚合页，第 8 页为明细表；**第 1~7 页**的统计区间由 `wms_daily.efficiency.date_range` 决定，**第 8 页（Delivery Data）独立**，固定取最近 `wms_daily.efficiency.delivery_days` 天（默认 30，含当天）。

| # | Sheet | 中文 | SQL | 数据源 / 口径 |
| --- | --- | --- | --- | --- |
| 1 | Receive Efficiency | 收货效率 | `receive_efficiency.sql` | `imchecksumitem` 入库验收，按 `editdate` |
| 2 | Putaway Efficiency | 上架效率 | `putaway_efficiency.sql` | `iminstockitem` 入库上架（flag=13），按 `operatedate` |
| 3 | Pick Efficiency | 拣货效率 | `pick_efficiency.sql` | 拣货作业（列序与其它页不同，`Pick_Line` 在第 3 列） |
| 4 | Replenishment Efficiency | 补货效率 | `replenishment_efficiency.sql` | 补货作业（**无标题行**，表头在第 1 行） |
| 5 | Return Receive Efficiency | 退货收货效率 | `return_receive_efficiency.sql` | `umchecksumitem` **退货**验收，sheettype 9112000/9112001/9112003 |
| 6 | Return Putaway Efficiency | 退货上架效率 | `return_putaway_efficiency.sql` | `uminstockitem` **退货**上架（flag=13），单号 `untreadsumno` |
| 7 | Scan Efficiency | 扫描打包效率 | `scan_efficiency.sql` | `omscanpackitem` 扫描打包，按 `operatedate` |
| 8 | Delivery Data | 配送数据 | `delivery_data.sql` | `omdispatch` + `omloadlpn` + `omloadlpnitem`；一行 = 派车单 × 车牌，箱数 = 装载 LPN 条数，`flag 0 = dispatched / 100 = loaded` |

实现要点：

- 第 1~7 页复用 `efficiency.base.EfficiencyHandler`（`ALIASES` 把 SQL 别名映射到 `brand/date/line/qty/minutes/hours` + 4 个速率），新增页只需声明 `key / sheet_name / sheet_name_cn / ALIASES / columns / fetch`。
- 第 8 页走 `excel.base_handler.TableHandler`（标题 → 口径说明 → 表头 → 数据 → 合计），`DeliveryDataHandler.__init__(start, end)` 接收统计区间；因 `TableHandler` 的合计行只累加 `int / float`，`fetch()` 内把 SQL 返回的 `Decimal` 箱数转成 `int`，否则合计列会静默为空。
- 注册入口：`efficiency_service.py` 的 `HANDLERS`（聚合页）与 `TABLE_HANDLERS`（明细页），两者共用同一 `Workbook`；`TABLE_HANDLERS` 在聚合页之后渲染，故 Delivery Data 固定为第 8 页。
- **两个统计窗口**：`resolve_period()` 管第 1~7 页（`date_range`），`resolve_delivery_period()` 管第 8 页（`delivery_days`，默认 30 天，`biz_date-29 ~ biz_date`）。配送页不跟随 `date_range`——把效率页改成 MTD 也不会缩短配送窗口。
- 新增 SQL 放在 `sce/wh_operation/sql/`，随 `--add-data sce;sce` 打进 exe，**无需改 `build_exe.py` 或 `dist/sql/`**（后者只放 `order_inventory` 的 SQL）。
- `delivery_data.sql` 的 `Store_Name` 用 `MAX()` 包一层、`ORDER BY` 走 SELECT 别名（`Plan_Date, Car_No`），以兼容 `ONLY_FULL_GROUP_BY`。
- 排障：单页取数失败只跳过该页并记 `notes`，工作簿仍会保存为 N-1 页 —— 核对日志 `workbook saved ... (N sheets)` 应为 **8 sheets**。

### 8.8 效率报表邮件（`WH_Efficiency_Report`）

主题：`[WH Efficiency Report] {date}`（`wms_daily.efficiency.mail.subject`，留空则用代码默认值）。

正文由 `sce/wh_operation/mail/efficiency_body.py::build_efficiency_mail_body()` 生成，**英文四节 + 每节内嵌「今日」小表**，收件人不打开附件即可看到当天数字：

| 节 | 小节 | 取数页 | 正文列 |
| --- | --- | --- | --- |
| 1. Daily Receiving & Putaway Data | 1.1 Receive / 1.2 Putaway | 同名列 | Brand / Operators / Lines / Qty / Work Minutes / Work Hours / Rows/Hour / Pcs/Hour |
| 2. Daily Picking & Replenishment Data & Scan Data | 2.1 Pick / 2.2 Replenishment / 2.3 Scan | 同名列 | 同上 |
| 3. Store Returns & Putaway Data | 3.1 Return Receive / 3.2 Return Putaway | 同名列 | 同上 |
| 4. Daily Delivery Performance Data | 4.1 Delivery Data | 同名列 | Dispatch No / Car No / Store / Plan Date / Status / Box Count |

口径要点：

- 第 1~3 节只取**业务日当天**的行（`date == biz_date`），按品牌排序，末行 `Total` 的速率按「总量 ÷ 总工时」重算而非各行相加；工时为 0 时速率显示 `-`（不显示 `0.00`，避免误读为零效率）。
- 第 4 节只列**当天**派车单，但页脚会注明该页本身是最近 N 天窗口（`delivery_days`）。
- 当日无数据时输出单行占位 `No data recorded today`，不出现空表头。
- 正文数字与附件同源（`body_rows` 就是写 Excel 的同一批行），不重新查库。
|  |  |
| --- | --- |
- 纯文本部分由 `mailer.html_to_text()` 从 HTML 反推（单元格 ` | ` 分隔、行换行），纯文本客户端也能看到全部数字。
- 单页取数失败时该节显示占位，缺页原因只写日志（`效率报表有 N 项未生成`），不再进正文。

### 8.9 周报邮件（`Weekly_WH_Ops_Report`）

附件 `Weekly_WH_Ops_Report_YYYYMMDD.xlsx`（**6 页**，见下方页序表；页 6 = 每周作业监控，全部货主合并在一页，行 = 周一~周日 + Total，按货主分区条分段）随一封**英文周报邮件**发出：

**工作簿页序**

| 页 | 名称 | 维度 | 说明 |
| --- | --- | --- | --- |
| 1 | `周汇总总览 Overview` | 品牌 × 周 | 入库收货 / 入库上架 / 出库 / 退货 / 差异与满足率，见下方结构表 |
| 2 | `库存 Inventory` | 品牌 × 存货地 | 复用日报「9 库存」生成器与 `sheet_10_inventory.sql`，**当前时点快照**，不含周区间 |
| 3 | `呆滞库存 Slow-moving` | 品牌 × 动销分档 | 复用日报「10 呆滞库存」生成器与 `sheet_11_slow_moving.sql` |
| 4 | `配送差异率 Delivery Discrepancy` | 品牌 × 近 12 月 | 复用日报「13 配送差异率」生成器与 `sheet_18_delivery_diff_rate.sql`，千分比 |
| 5 | `品牌配送满足率分析 Brand Fill Rate` | 品牌 × 近 12 月 | 复用日报「16 品牌配送满足率」生成器与 `sheet_17_brand_fill_rate.sql`，行口径 + 折线图 |
| 6 | `每周作业监控 Weekly Ops` | 货主 × 日 | **全部货主合并在一页**：深蓝分区条 = 一个货主，其下为该货主 周一~周日 + Total；表头只出现一次，冻结 `C5` |

> **页 2~5 的取数（2026-11-18 新增）**：由 `sce/order_inventory/main.py::_WEEKLY_EXTRA_SHEETS` 指定，
> 直接复用日报 `config.sheets` 里同名 4 页的配置与 SQL，因此**改日报那 4 页的 SQL 会同步影响周报**。
> 页名由 `generate_weekly_report()` 传入 `name=` 覆盖，去掉日报的「9 / 10 / 13 / 16」页号前缀
> 与 A1 标题里的 ⑬ / ⑯ 圈号（周报里它们是第 4、5 页，沿用日报编号会误导）。
> 这 4 页的时间窗各自独立（库存 = 当前时点，差异率 / 满足率 = 近 12 个自然月），不吃 `{{WEEKLY_START}}~{{WEEKLY_END}}`；
> 任一页取数失败只跳过该页（页面出「暂无数据」占位），不会中断整份周报。

**页 1 结构**（2026-11-18 第五版：按 Inbound / Outbound **上下分块**，两块各 12 列 A~L；取数 7 个 `brand_*` 查询）

**块 1「一、入库 Inbound」**

| 列 | 内容 | 取数 |
| --- | --- | --- |
| A / B | 品牌编码 / 品牌名称 | `bmgoodsowner`（按 ownerid + gdid）→ `bmbrand` |
| C / D | **集装箱数 / 集装箱号** | 验收单 `imchecksum`+`imchecksumitem`+`imimport`，按首次验收日 `DATE(MIN(editdate))` 落周、排除 `flag=99`；只数标准箱号 `REGEXP '^[A-Z]{4}[0-9]+$'`。**C = 已完成箱数 / 总箱数**（完成 = `imimport.flag=100`）；**D 中收货完成的箱号标红**（未完成保持黑色） |
| E~H | Inbound Receiving：Inbound (Pcs) / Actual received (Pcs) / Difference / Receiving rate | `SUM(orderqty)` / `SUM(checkqty)`，按收货日 `imchecksum.sheetdate` |
| I~L | Inbound Putaway：Inbound Received (Pcs) / Putaway (Pcs) / Difference / putaway rate | I 复用 E 段实收；Putaway = `SUM(realqty, flag=13)`，按上架作业日 `operatedate` |

**块 2「二、出库 Outbound」**

| 列 | 内容 | 取数 |
| --- | --- | --- |
| A / B | 品牌编码 / 品牌名称 | 同上 |
| C~F | 零售 / 批发 / 领用 / **出库合计** | `omdeliver`（排除 9123005）：9123000 零售（含 9123008 配送单）、9123002 批发、9123003 领用，数量 `SUM(articleqty)` |
| G~I | 退货合计 / **净出库** / 退货率 | `umuntread`（flag≠99）：9112000 门店、9112001 批发、9112003 部门；数量 `SUM(qty)` |
| J~L | 日均差异行数 / **分配满足率%** / **配送满足率%** | `dwd_discrepancy` 的差异明细行数 ÷ 7；`omexp`+`omexpitem`：分配 `SUM(locateqty)` ÷ 订单 `SUM(orderqty)`、配送 `SUM(realqty)` ÷ 订单 |

每块：深蓝分区条 → 两行表头（分组行 + 列名行，品牌列纵向合并）→ 品牌数据行 → `合计 Total` 行；块间空 1 行，注脚 9 条统一放最下方。冻结 `C5`。
D 列（集装箱号）宽 30、左对齐自动换行，行高按清单长度撑开（最多 6 行），长清单不会被裁掉；红黑配色用富文本 run 实现（`CellRichText` + `InlineFont`），不支持富文本的阅读器退化为整格红/黑。

页面派生：出库合计 = 零售 + 批发 + 领用；退货合计 = 三种退货之和；净出库 = 出库合计 − 退货合计；退货率 = 退货合计 ÷ 出库合计（`0.000%`，模板显示 1.720% 这类三位小数）；
日均差异行数 = 本周差异明细行数 ÷ 7（`0.00`）；两个满足率为 `0.00%`，订单数量为 0 时显示浅灰 `-`（无分母，不写 0%）。

> **2026-11-09~11-15 实测对账**：零售 490,316 = 9123000 的 490,204 + 9123008 的 112；批发 12,889 = 全库 9123002；
> 领用 7,594 = 9123003；退货 7,991 = 9112000 的 7,973 + 9112001 的 18。出库合计 510,799、净出库 502,808、退货率 1.560%。
>
> 三列新指标同周实测：差异明细 53 行（MUMUSO 43 / X BEAUTY 10，11-15 周日无差异记录）→ 日均 7.57；
> 订单 444,640 / 分配 442,066 / 配送 440,999 → 分配满足率 99.42%、配送满足率 99.18%。
> 满足率日期按单据 `LOCATENO` 内嵌的配送作业日（第 3~8 位 `YYMMDD`）归集，与左侧数量列的 `omdeliver.sheetdate` 略有差异
> （同周按 `sheetdate` 圈定订单 447,038 件、按 `LOCATENO` 圈定 444,640 件）。
>
> 集装箱同周实测：MUMUSO 14 个、DUOZOULU 3 个、X BEAUTY 0 个；`BMOU6220534`、`DRYU9883399` 两个柜子两品牌共用，
> 因此**合计行按箱号去重为 15**，不等于各品牌相加的 17 —— 这是刻意的，避免重复计柜。
> 该周 17 个柜子的 `imimport.flag` 全部为 100，所以 C 列显示 `14 / 14`、`3 / 3`、合计 `15 / 15`，D 列全部标红；
> 混排（部分完成）已用人为造数据验证：C 显示 `13 / 14`，D 中未完成的 `APHU7247067` 为黑色、其余为红色。
>
> **未纳入**：`umuntread` 本周还有 9112004 共 236 件，业务方模板只定义了三种退货类型，未计入退货合计。

> **未匹配品牌兜底**：业务方给的原始 SQL 用 `INNER JOIN bmgoodsowner`，会把商品主数据未设品牌的明细整行剔除
> （2026-11-09~11-15 实测：W90 有 6 行 gdid 的 `brandid` 为空，导致品牌合计比各货主合计少 860 件）。
> 现改为 `LEFT JOIN` + `COALESCE(..., 'UNMAPPED')`，未匹配的归到「未匹配品牌 Unmapped」一行，
> 保证本页合计**恒等于**各货主页合计，同时把主数据缺口暴露出来。

| 项 | 值 |
| --- | --- |
| 主题 | `[Weekly WH Operations Report] {date}`（`weekly.subject_template`，`{date}` 为周区间，如 `2026-11-09 ~ 2026-11-15`） |
| 正文形态 | `multipart/alternative`：HTML（英文 3 节 + 每节内嵌「按仓库汇总」小表）+ 由 HTML 反推的纯文本回退 |
| 正文生成 | `sce/order_inventory/weekly_mail.py::build_weekly_mail_body()`，**只读本轮 `weekly_ops` 页的查询结果**，不重查数据库 |

**统计区间口径**（`{{WEEKLY_START}}` ~ `{{WEEKLY_END}}`，见 `report_generator.weekly_range()`）：

| 执行日 | 覆盖区间 | 说明 |
| --- | --- | --- |
| **周日**（当前调度 22:00） | 本周一 ~ 本周日 | 本周当天走完，取本周才是「刚结束的一周」 |
| 周一 ~ 周六 | 上周一 ~ 上周日 | 本周未走完，取上一个完整周 |

> 2026-11-16 按业务方要求调整：此前沿用「运行日所在周的上一周」，周日 22:00 发送会退到上上周
> （11-15 发出的是 11-02~11-08），滞后一周。现改为周日取本周（11-15 发出 11-09~11-15）。
>
> 周报使用**独立的** `WEEKLY_*` 占位符，**不要复用**日报的 `LAST_WEEK_*` —— 后者是
> 「运行日所在周的上一周」，日报 4~12 页的 WoW「上周」对比列依赖它，两者在周日会差一周。
> 周报 SQL、Excel 标题、邮件主题/正文的区间全部来自同一组 `WEEKLY_*`，不允许各算各的。

正文严格按业务方模板（`Dear Team,` → 三个作业领域 → 按仓库汇总要求 → 目标 → 致谢 / Best regards），三节与指标：

| 节 | 表列 | 数据来源 |
| --- | --- | --- |
| 1. Inbound Operations | Warehouse / Inbound Orders / PO Qty / Received Qty / Receiving Rate / Putaway Qty / Putaway Rate | `inbound_weekly` + `putaway_weekly` |
| 2. Outbound Operations | Warehouse / Outbound Orders / Picking Lines / Picking Qty / Shipped Cartons / Stores Served / Fulfillment Rate (Lines) / Fulfillment Rate (Pcs) | `outbound_weekly` + `picking_daily` |
| 3. Delivery Operations | Warehouse / Delivery Orders / Stores Delivered / Delivered Qty / Delivery Fulfillment Rate / Line Fulfillment Rate / Short Qty | `delivery_weekly`（`dwd_outbound`） |

口径要点：

- **仓库维度 = `Owner_ID`**（W01 MMS / W02 TS / W03 BF / W04 Seira / W90 Hoga），与附件「一仓一页」完全对应。
- `sheet_15_weekly_ops.sql` 里的 `inbound_weekly` / `putaway_weekly` / `outbound_weekly` / `delivery_weekly` 是**2026-11-12 新增、只服务本正文**的查询：按「一周」做单据级 `COUNT(DISTINCT)`，避免把逐日的去重值相加（同一单据跨两天会多算）。原 4 个 `*_daily` 查询仍只供 Excel 使用，口径未动。
- 因此正文的 `Stores Served` / `Inbound Orders` 是**整周去重值**，会比 Excel Total 行的「各日相加」小（如 W01 门店 109 vs 172），属预期差异，不要当 bug 修。
- 比率一律「分子 ÷ 分母」重算，分母为 0 显示 `-`（不是 `0.00%`）；某仓整周无该环节作业时整行显示 `-`，避免一排 0 被误读。
- 上架率可 >100%（本周上架含此前周次的收货）、拣货完成率可 >100%（超拣），均不封顶，页脚有说明。
- 新查询缺失（旧版 SQL / 单条取数失败）时自动回退到 `*_daily` 逐行相加，单据数列显示 `-`，不抛异常、不影响 Excel。
- 改文案只改 `weekly_mail.py`；改主题只改 `config.yml` 的 `weekly.subject_template`。

---


## 9. 故障排查

| 现象                                                                      | 原因与处理                                                                                                                                                                                                                                                                                                                                                                                                                                                        |
| ----------------------------------------------------------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------ |
| 打包版 `ModuleNotFoundError: sce.timezone` / `sce.paths`                   | `dist/main.exe` 是旧构建。按第 6 节重新执行 `python build_exe.py`（先备份 `dist/`）。                                                                                                                                                                                                                                                                                                                                                                                          |
| 打包版日志/报表写到旧路径                                                           | 同上：旧 exe 不含 `artifacts_dir()` 逻辑。                                                                                                                                                                                                                                                                                                                                                                                                                            |
| 日志时间戳不对 / 时区解析告警                                                        | 确认 `tzdata` 已安装；`sce.timezone.resolve_tzinfo()` 对 GMT+4 家族会回退固定偏移，未知时区返回 `None` 并退本地时间。                                                                                                                                                                                                                                                                                                                                                                      |
| SMTP 535 认证失败（当前通道）                              | `email.smtp_password` 需为 Gmail **应用专用密码**（16 位、不含空格）而非登录密码；确认账号已开启两步验证、应用密码未被撤销，`use_ssl: true` / 端口 465 组合正确。                                                                                                                                                                                                                                                                                                                                                        |
| `Gmail API 依赖未安装`（仅 gmail_api 回退时）                                                        | 用 `.venv/Scripts/python.exe` 运行，或执行 `pip install -r requirements.txt`；未装依赖不影响报表生成与 `--list`。                                                                                                                                                                                                                                                                                                                                                                       |
| 打包版 `--wms-check` 第 1 项报「`[!]` 凭据来源冲突：SMTP_PASSWORD」，第 8 项 535 | **`dist/.env` 与项目根 `.env` 的口令不一致**（两份都是 16 位，肉眼难辨）。exe 只读自己同级的 `dist/.env`，改根 `.env` 不会生效。处理：把根 `.env` 的 `SMTP_PASSWORD` 同步进 `dist/.env` 后重跑体检。注意打包态已**不再**上探 `dist/` 的父目录（项目根）找 `.env`，避免开发口令顶替部署口令。 |
| 打包版 `--wms-check` 直接崩 `UnicodeEncodeError: 'gbk' codec can't encode character '\u26a0'` | Windows 默认代码页 GBK 无法编码 `⚠`。已在 `sce/run.py::main()` 入口把 stdout/stderr 的错误策略改为 `replace`，并把 preflight 的告警符号换成 ASCII 的 `[!]`；若在旧 exe 上复现，重新打包即可。 |
| `OAuth token 不存在 / 缺少 refresh_token`（仅 gmail_api 回退时）                                    | 执行 `python -m sce.mail.gmail_auth` 做一次性浏览器授权；脚本以 `prompt=consent` + `access_type=offline` 确保拿到 refresh_token。                                                                                                                                                                                                                                                                                                                                                              |
| `token.json 的 client_id 与 client_secret 不匹配`（仅 gmail_api 回退时）                             | 该 token 是另一份 OAuth 客户端签发的。改用对应的 `client_secret`，或重新执行 `gmail_auth` 用当前凭据授权。                                                                                                                                                                                                                                                                                                                                                                              |
| 发信 403 `insufficient authentication scopes`（仅 gmail_api 回退时）                                | token 不含 `gmail.send` / `mail.google.com`。重新授权，勿手工编辑 `token.json` 的 scopes。                                                                                                                                                                                                                                                                                                                                                                                           |
| 定时任务突然发不出信（此前正常）                                                     | 当前 SMTP 通道先查应用密码是否被撤销、账号是否改过密码（改密码会使全部应用密码失效）；若已切回 OAuth2，则多为同意屏幕「测试」状态下 refresh_token 7 天过期。                                                                                                                                                                                                                                                                                                                                                                                                     |
| 发信报 `535 5.7.8` / `SMTPServerDisconnected: Connection unexpectedly closed`，但 `.env` 里的口令是对的 | **同名系统环境变量覆盖了 `.env`**。`sce/config.py` 的约定是「系统环境变量优先，`.env` 不覆盖已存在的非空变量」，一个陈旧的残留变量就会顶掉真实凭据；Gmail 先回 535，`smtplib.login()` 换第二个 AUTH 机制时服务端已断开，于是报错被伪装成「连接意外关闭」并被无效重试 3 次。现在 `--wms-check` 第 1 项会输出「⚠ 凭据来源冲突：<变量名>」，认证失败也会直接显示 535 且不再重试。处理：删除/修正该变量并**重开终端**（已运行的进程仍持有旧值）：`[Environment]::SetEnvironmentVariable("SMTP_PASSWORD", $null, "User")`，必要时再 `Remove-Item Env:SMTP_PASSWORD` 清掉当前会话；**不要把正确口令写回系统环境变量**，让 `.env` 生效即可。 |
| 启动时报「database.password 为空或仍是 `${DB_PASSWORD}` 占位符」 | `.env` 缺失或变量名写错：复制 `.env.example` 为 `.env`（开发放项目根、打包放 `dist/`）并填入 `DB_PASSWORD`，或设置同名系统环境变量后重启。不要往 `config.yml` 写明文。 |
| `fetch failed`（dry-run）                                                 | 离线模式须由桥接层传入 `sample_data.SAMPLE`；当前代码已修复，若复现检查 `report_jobs.py`。                                                                                                                                                                                                                                                                                                                                                                                             |
| 产物散落到多个目录                                                               | 检查 `sce/config.yml` 的四个产物配置项是否被改成相对各自包目录的形式；应统一相对 `artifacts_dir()`。                                                                                                                                                                                                                                                                                                                                                                                         |
| 预检第 7 项出现 `OperationalError: (1054, "Unknown column 'operatedate'")`    | **预期输出，不是故障**。`preflight.py::FRESHNESS_COLUMNS` 刻意保留了源项目 `dd` 迁入的两条错列 `imimportsum.operatedate` / `umuntreadsum.operatedate`，生产库这两张「单据主表」只有 `sheetdate`(date) 与 `checkdate`(timestamp)；`operatedate` 属于作业明细表 `iminstockitem` / `iminstock` / `imchecksum`。看同表 `sheetdate` / `checkdate` 两行即为真实新鲜度，报表 SQL 用的是 `iminstockitem.operatedate`，不受影响。这两条 1054 还会以 `[SQL-ERROR] label=preflight.freshness.*` 落到独立的 `sce/output/sql_error.log`，是刻意保留的**预期日志**，不是新增故障。 |
| 日报报 `ProgrammingError: (1064, ... near 'then 'initial' ...' at line 3)` | `container_receiving.sql` 顶部两列状态转换漏写 `WHEN`：OceanBase(MySQL 模式) 只支持 `CASE WHEN <条件> THEN ... ELSE ... END`，`Case 列=0 then ...` 非法。已修正为 `CASE WHEN Receiving_Status = 0 THEN 'initial' ...`，并把两列值由数字 `0/100` 变为 `initial` / `finish`。                                                                                                                                                                                                                         |
| 日志出现 `fetch failed: <页>` 但任务仍显示「执行成功」                                   | **`report_service` 对单页取数失败只记日志并跳过该页，不中止任务**——报表会以 N-1 页照常保存并发信（曾发生 5 页日报误发）。务必核对日志 `workbook saved ... (N sheets)` 的页数；明细日报应为 **6 sheets**，效率报表 **8 sheets**。                                                                                                                                                                                                                                                                                                    |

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
验证完成后可删除 `Daily_WH_Ops_Report-*.xlsx` 与 `WH_Efficiency_Report-*.xlsx` 两份样例产物  
（不要删 `Logistics_Orders_Inventory_Report_*`）。

> 本附录已于 2026-11-04 13:53 实跑：`compileall` / `--list` / 统一入口 dry-run /  
> `wh_operation.cli --dry-run` 全部 rc=0，上述预期逐项成立，样例 xlsx 已清理。
