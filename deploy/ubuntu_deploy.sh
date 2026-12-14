#!/usr/bin/env bash
# ============================================================
# Ubuntu 服务器部署脚本：拉取 git 代码 -> 安装依赖 -> 校验 -> systemd 托管
#
# 用法（在 Ubuntu 服务器上）：
#   chmod +x deploy/ubuntu_deploy.sh
#   ./deploy/ubuntu_deploy.sh bootstrap   # 首次部署：装依赖 + clone + 部署
#   ./deploy/ubuntu_deploy.sh update      # 日常更新：pull + 校验 + 重启
#
# 安全约束：
#   - 不执行任何数据库写操作，不发邮件；
#   - 不覆盖 .env / sce/output/（已被 .gitignore 忽略）；
#   - git pull 使用 --ff-only，本地有改动时直接退出，不强行合并。
# ============================================================
set -euo pipefail

REPO_URL="${REPO_URL:-git@github.com:jianrongyang1982-dot/sce.git}"
DEST="${DEST:-/opt/sce/Project}"
SERVICE="sce"
SERVICE_USER="sce"

log() { printf '[deploy] %s\n' "$*"; }
fail() { printf '[deploy] ERROR: %s\n' "$*" >&2; exit 1; }

bootstrap() {
    log "安装系统依赖"
    sudo apt update
    sudo apt install -y python3 python3-venv python3-pip git
    sudo timedatectl set-timezone Asia/Muscat

    sudo mkdir -p "$(dirname "$DEST")"
    sudo chown -R "$(id -un):$(id -gn)" "$(dirname "$DEST")"

    if [ -d "$DEST/.git" ]; then
        log "$DEST 已是 git 仓库，跳过 clone"
    else
        log "从 git 拉取代码到 $DEST"
        git clone "$REPO_URL" "$DEST"
    fi
    deploy
}

deploy() {
    [ -d "$DEST/.git" ] || fail "$DEST 不是 git 仓库，请先执行 bootstrap"
    cd "$DEST"

    log "检查工作区是否有未提交改动"
    # 只看已跟踪文件的改动：部署脚本自身可能是未提交的新文件，不应阻塞部署
    if [ -n "$(git status --porcelain --untracked-files=no)" ]; then
        git status --short
        fail "工作区有改动，请先确认可丢弃或已提交后再更新"
    fi

    log "拉取远端代码"
    # SSH 部署密钥：优先用 /opt/sce/.ssh/id_ed25519，允许通过 DEPLOY_KEY 覆盖路径
    local key="${DEPLOY_KEY:-/opt/sce/.ssh/id_ed25519}"
    if [ -f "$key" ]; then
        export GIT_SSH_COMMAND="ssh -i $key -o StrictHostKeyChecking=accept-new -o BatchMode=yes"
    fi
    git fetch origin
    ahead="$(git rev-list --count HEAD..origin/main 2>/dev/null || echo 0)"
    if [ "$ahead" -eq 0 ]; then
        log "代码已是最新（无新提交）"
    else
        git pull --ff-only origin main
    fi

    log "准备虚拟环境"
    if [ ! -x .venv/bin/python ]; then
        python3 -m venv .venv
    fi
    .venv/bin/pip install -r requirements.txt

    if [ ! -s .env ]; then
        fail "缺少 .env：先执行 cp .env.example .env，并填入 DB_PASSWORD / SMTP_PASSWORD"
    fi
    if grep -q '^SCE_ENV=dev' .env; then
        fail ".env 中 SCE_ENV=dev，生产服务器禁止加载 dev 覆盖层"
    fi

    log "只读验证（不连库 / 连库但不发信）"
    .venv/bin/python main.py --list
    .venv/bin/python main.py --wms-check

    install_service

    log "重启常驻服务"
    sudo systemctl restart "$SERVICE"
    sudo systemctl --no-pager status "$SERVICE" || true
    log "完成。日志：journalctl -u $SERVICE -f"
}

install_service() {
    if [ -f /etc/systemd/system/sce.service ]; then
        log "sce.service 已存在，跳过写入"
        return
    fi
    log "创建 systemd 服务用户与授权"
    id "$SERVICE_USER" >/dev/null 2>&1 || \
        sudo useradd -r -s /usr/sbin/nologin -d /opt/sce "$SERVICE_USER"
    sudo chown -R "$SERVICE_USER:$SERVICE_USER" "$DEST"
    # 服务用户日常 pull 需要读部署密钥：把密钥归到服务用户、收紧权限
    local key="${DEPLOY_KEY:-/opt/sce/.ssh/id_ed25519}"
    if [ -f "$key" ]; then
        sudo mkdir -p /opt/sce/.ssh
        if [ "$key" != "/opt/sce/.ssh/id_ed25519" ]; then
            sudo cp "$key" /opt/sce/.ssh/id_ed25519
        fi
        sudo chown -R "$SERVICE_USER:$SERVICE_USER" /opt/sce/.ssh
        sudo chmod 700 /opt/sce/.ssh && sudo chmod 600 /opt/sce/.ssh/id_ed25519
    fi

    log "写入 /etc/systemd/system/sce.service"
    sudo tee /etc/systemd/system/sce.service >/dev/null <<EOF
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
    sudo systemctl daemon-reload
    sudo systemctl enable "$SERVICE"
}

case "${1:-}" in
    bootstrap) bootstrap ;;
    update)    deploy ;;
    *) printf '用法: %s {bootstrap|update}\n' "$0" >&2; exit 2 ;;
esac
