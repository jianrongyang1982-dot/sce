#!/usr/bin/env bash
# ============================================================
# SCE 全新 Ubuntu 机器一键部署脚本
#
# 用法（在目标机器上，以 root 执行）：
#   curl -O <脚本地址>/ubuntu_setup.sh   # 或手工上传本文件
#   chmod +x ubuntu_setup.sh
#   ./ubuntu_setup.sh
#
# 脚本会依次完成：
#   1. 安装系统依赖
#   2. 生成/复用 SSH Deploy key，并引导你添加到 GitHub
#   3. 克隆仓库（默认 main 分支）
#   4. 创建虚拟环境并安装 Python 依赖
#   5. 交互式填写 .env（口令不回显、不写入脚本、不写日志）
#   6. 只读校验（--list / --wms-check）
#   7. 创建 systemd 服务用户、写入 unit、启动并设为开机自启
#
# 安全约束：
#   - 脚本本身不含任何口令；
#   - 不执行任何数据库写操作，不发邮件；
#   - 可重复执行（幂等），不会覆盖已有 .env。
# ============================================================
set -euo pipefail

REPO_URL="${REPO_URL:-git@github.com:jianrongyang1982-dot/sce.git}"
DEST="${DEST:-/opt/sce/Project}"
KEY="${DEPLOY_KEY:-/opt/sce/.ssh/id_ed25519}"
SERVICE="sce"
SERVICE_USER="sce"

log()  { printf '[setup] %s\n' "$*"; }
fail() { printf '[setup] ERROR: %s\n' "$*" >&2; exit 1; }

# ---------- 0. 前置检查 ----------
[ "$(id -u)" -eq 0 ] || fail "请用 root 执行（sudo -i 后运行）"
command -v git >/dev/null 2>&1 || true

# ---------- 1. 系统依赖 ----------
log "安装系统依赖"
export DEBIAN_FRONTEND=noninteractive
apt-get update -qq
apt-get install -y -qq python3 python3-venv python3-pip git curl

# ---------- 2. SSH Deploy key ----------
log "准备 SSH Deploy key"
KEY_DIR="$(dirname "$KEY")"
mkdir -p "$KEY_DIR" && chmod 700 "$KEY_DIR"
if [ ! -f "$KEY" ]; then
    ssh-keygen -t ed25519 -N '' -C "sce-deploy@$(hostname)" -f "$KEY" >/dev/null 2>&1
fi
chmod 600 "$KEY"

cat <<EOF

------------------------------------------------------------
请把下面这行【公钥】添加到 GitHub 仓库的 Deploy keys：
  仓库: ${REPO_URL#git@github.com:}
  路径: Settings -> Deploy keys -> Add deploy key
  (不需要勾选 Allow write access)

$(cat "${KEY}.pub")
------------------------------------------------------------
EOF
read -r -p "添加完成后按回车继续... " _

export GIT_SSH_COMMAND="ssh -i $KEY -o StrictHostKeyChecking=accept-new -o BatchMode=yes"
if ! ssh -T git@github.com 2>&1 | grep -q "successfully authenticated"; then
    fail "GitHub SSH 认证失败，请确认公钥已添加到正确仓库"
fi
log "GitHub SSH 认证通过"

# ---------- 3. 克隆代码 ----------
if [ -d "$DEST/.git" ]; then
    log "$DEST 已是 git 仓库，跳过克隆"
else
    log "克隆代码到 $DEST"
    mkdir -p "$(dirname "$DEST")"
    git clone "$REPO_URL" "$DEST"
fi
cd "$DEST"
git config --global --add safe.directory "$DEST"

# ---------- 4. Python 虚拟环境 ----------
log "创建虚拟环境并安装依赖"
if [ ! -x .venv/bin/python ]; then
    python3 -m venv .venv || fail "创建虚拟环境失败：请确认 python3-venv 已安装"
fi
.venv/bin/pip install -q --upgrade pip
.venv/bin/pip install -q -r requirements.txt

# ---------- 5. 凭据 .env ----------
if [ -s .env ]; then
    log "检测到已存在的 .env，保留不覆盖"
else
    log "填写生产凭据（输入不会显示在屏幕上）"
    read -r -s -p "DB_PASSWORD: " DB_PWD;  printf '\n'
    read -r -s -p "SMTP_PASSWORD: " SMTP_PWD; printf '\n'
    [ -n "$DB_PWD" ]  || fail "DB_PASSWORD 不能为空"
    [ -n "$SMTP_PWD" ] || fail "SMTP_PASSWORD 不能为空"
    printf 'DB_PASSWORD=%s\nSMTP_PASSWORD=%s\n' "$DB_PWD" "$SMTP_PWD" > .env
    unset DB_PWD SMTP_PWD
    chmod 600 .env
    log ".env 已写入（无 SCE_ENV，即生产口径）"
fi
grep -q '^SCE_ENV=dev' .env && fail ".env 含 SCE_ENV=dev，生产环境禁止加载 dev 覆盖层"

# ---------- 6. 只读校验 ----------
log "只读校验（--list / --wms-check，不连库写操作、不发邮件）"
.venv/bin/python main.py --list
.venv/bin/python main.py --wms-check

# ---------- 7. systemd 服务 ----------
log "配置 systemd 服务"
id "$SERVICE_USER" >/dev/null 2>&1 || \
    useradd -r -s /usr/sbin/nologin -d /opt/sce "$SERVICE_USER"
chown -R "$SERVICE_USER:$SERVICE_USER" "$DEST"
chown -R "$SERVICE_USER:$SERVICE_USER" "$KEY_DIR"
chmod 700 "$KEY_DIR" && chmod 600 "$KEY"

# 让服务用户也能通过 git 更新（消除 dubious ownership）
sudo -u "$SERVICE_USER" git config --global --add safe.directory "$DEST" 2>/dev/null || true

cat > /etc/systemd/system/sce.service <<EOF
[Unit]
Description=SCE sync and report scheduler
After=network-online.target
Wants=network-online.target

[Service]
Type=simple
User=$SERVICE_USER
Group=$SERVICE_USER
WorkingDirectory=$DEST
Environment=PYTHONUNBUFFERED=1
Environment=TZ=Asia/Muscat
ExecStart=$DEST/.venv/bin/python main.py
Restart=always
RestartSec=10

[Install]
WantedBy=multi-user.target
EOF

systemctl daemon-reload
systemctl enable "$SERVICE"
systemctl restart "$SERVICE"
systemctl --no-pager status "$SERVICE" || true

log "部署完成。"
log "查看日志: journalctl -u $SERVICE -f"
log "停止服务: systemctl stop $SERVICE"
