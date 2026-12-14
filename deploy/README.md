# Ubuntu 部署指南（配合 ubuntu_setup.sh）

本目录的两个脚本：

| 脚本 | 用途 |
| --- | --- |
| `ubuntu_setup.sh` | **全新机器**一键部署：装依赖 → 生成 Deploy key → 拉代码 → 填凭据 → 校验 → systemd 启动 |
| `ubuntu_deploy.sh` | **已有仓库**的日常更新：`pull --ff-only` → 校验 → 重启服务；子命令 `bootstrap` / `update` |

两个脚本都不含任何明文口令，可安全分发。主项目完整文档见仓库根目录的 `DEPLOY.md`。

---

## 1. 前置条件

- Ubuntu 22.04 / 24.04（验证环境：24.04.4，Python 3.12.3）
- 以 **root** 执行（`sudo -i` 后运行）
- 网络出站放行：
  - GitHub SSH `git@github.com:22`（拉代码）
  - 数据库 `80.238.234.89:6883`
  - Gmail SMTP `smtp.gmail.com:465`（发信）
- 一个对目标仓库有 **Admin 权限**的 GitHub 账号（用于添加 Deploy key）

> 当前仓库地址：`git@github.com:jianrongyang1982-dot/sce.git`（私有仓库，必须配 SSH 密钥，匿名 clone 一定失败）

---

## 2. 快速开始

把 `ubuntu_setup.sh` 放到目标机器（scp / U 盘 / 复制粘贴均可），然后：

```bash
chmod +x ubuntu_setup.sh
sudo ./ubuntu_setup.sh
```

脚本会依次执行，其中**只有两处需要你交互**：

### 交互 1：添加 Deploy key

脚本生成密钥后会打印一段公钥，类似：

```
ssh-ed25519 AAAAC3NzaC1lZDI1NTE5AAAAI...  sce-deploy@<主机名>
```

在浏览器打开：

```
https://github.com/jianrongyang1982-dot/sce/settings/keys
```

点 **Add deploy key**，Title 随意（如 `sce-deploy`），把公钥整行粘到 **Key** 框，**不要勾 Allow write access**，保存。然后回到终端按回车，脚本会自动验证认证是否通过。

> 注意：公钥是贴在 GitHub **网页**上的，不是在终端里执行的命令。

### 交互 2：填写凭据

脚本用 `read -s` 交互输入，屏幕不回显：

- `DB_PASSWORD`：数据库口令
- `SMTP_PASSWORD`：Gmail 应用专用密码（16 位小写字母）

脚本把它们写入项目根目录 `.env` 并设 `chmod 600`。`.env` 不含 `SCE_ENV`，即按**生产口径**运行（不会误连测试库、不会发给测试收件人）。

---

## 3. 脚本做完后的检查清单

脚本末尾会自动跑只读校验。你应看到：

- `python main.py --list`：已加载 13 个服务、注册 18 条调度
- `python main.py --wms-check`：8 项全部 `[OK]`，结论「全部通过，可以正式运行」
  - 第 4 项数据库登录 OK
  - 第 8 项邮件服务登录 OK
- `sce.service`：`active (running)` + `enabled`

产物目录：`/opt/sce/Project/sce/output/`（`report.log`、`sql_error.log` 及各报表 xlsx）。

---

## 4. 日常运维

```bash
# 服务状态
systemctl status sce

# 停止 / 启动 / 重启
systemctl stop sce
systemctl start sce
systemctl restart sce

# 禁止 / 恢复开机自启
systemctl disable sce
systemctl enable sce

# 实时日志
journalctl -u sce -f

# 应用日志
tail -f /opt/sce/Project/sce/output/report.log
tail -f /opt/sce/Project/sce/output/sql_error.log
```

> `sce` 是**单进程**，18 条调度都在里面。要停某类任务，只能改 `sce/run.py` 的 `SCHEDULE_CONFIG` 后 `systemctl restart sce`。

### 更新代码

```bash
cd /opt/sce/Project
bash deploy/ubuntu_deploy.sh update
```

`update` 只做快进合并（`--ff-only`）；若服务器上有代码改动会直接退出，不会强行覆盖。

---

## 5. 故障排查

| 现象 | 原因 / 处理 |
| --- | --- |
| `git@github.com: Permission denied (publickey)` | 公钥没加到仓库，或加到了别的仓库；确认 `Settings -> Deploy keys` 里能看到 |
| `Repository not found` | 仓库地址不对；确认是 `jianrongyang1982-dot/sce` |
| `ensurepip is not available` / 建 venv 失败 | 缺 `python3-venv`：`apt install -y python3-venv python3-pip`，删掉半成品 `.venv` 后重跑 |
| `detected dubious ownership` | `git config --global --add safe.directory /opt/sce/Project`（脚本已内置） |
| 体检第 1 项提示 profile 非 prod | `.env` 里不能有 `SCE_ENV=dev`，删掉该行 |
| 22 端口连不上 | 云安全组 / 防火墙放行 SSH 端口，或确认实际 SSH 端口 |
| 邮件登录失败 | Gmail 应用专用密码失效，或 465 出站被封；用 `python main.py --test-email` 单独测 |

---

## 6. 安全说明

- 脚本、仓库配置文件里都没有明文口令；口令只在本机 `.env`（600 权限）中。
- Deploy key 不勾写权限，仅能读代码。
- 脚本不执行任何数据库写操作、不发邮件；校验阶段 `--wms-check` 只做登录与只读查询。
- 凭据一旦曾进入 git 历史，必须到数据库 / 邮箱后台轮换，删除文件无效。
