#!/usr/bin/env bash
set -euo pipefail

# WordNormalizer Lightsail 一键部署脚本 (Ubuntu)
# 用法示例:
#   sudo bash deploy_lightsail.sh \
#     --domain your-domain.com \
#     --email you@example.com
#
# 如果暂时没有域名，可先用:
#   sudo bash deploy_lightsail.sh
#
# 默认约定:
# - 从 GitHub 拉取源码并 dotnet publish
# - 应用发布到 /opt/word-normalizer
# - systemd 服务名: word-normalizer
# - 反向代理端口: 127.0.0.1:5080

APP_NAME="word-normalizer"
APP_USER="www-data"
APP_GROUP="www-data"
APP_PORT="5080"
INSTALL_DIR="/opt/word-normalizer"
SOURCE_DIR="/opt/word-normalizer-src"
PROJECT_REL_PATH="WordNormalizer.Web/WordNormalizer.Web.csproj"
REPO_URL="https://github.com/Yuqi-Eugene/WordNormalizer.git"
BRANCH="main"
DOMAIN=""
EMAIL=""
ENABLE_HTTPS="true"

PUBLISH_DIR="/tmp/${APP_NAME}-publish"
DLL_PATH="${INSTALL_DIR}/WordNormalizer.Web.dll"

usage() {
  cat <<EOF
Usage:
  sudo bash deploy_lightsail.sh [options]

Options:
  --domain <domain>        绑定域名 (例如: example.com)
  --email <email>          HTTPS 证书邮箱 (和 --domain 一起使用)
  --no-https               禁用 certbot 自动签证
  --app-port <port>        应用监听端口 (默认: 5080)
  --install-dir <path>     安装目录 (默认: /opt/word-normalizer)
  --source-dir <path>      源码目录 (默认: /opt/word-normalizer-src)
  --repo-url <url>         Git 仓库地址
  --branch <name>          Git 分支 (默认: main)
  --project <path>         相对源码目录的 csproj 路径
  -h, --help               显示帮助
EOF
}

while [[ $# -gt 0 ]]; do
  case "$1" in
    --domain)
      DOMAIN="${2:-}"; shift 2 ;;
    --email)
      EMAIL="${2:-}"; shift 2 ;;
    --no-https)
      ENABLE_HTTPS="false"; shift 1 ;;
    --app-port)
      APP_PORT="${2:-}"; shift 2 ;;
    --install-dir)
      INSTALL_DIR="${2:-}"; shift 2 ;;
    --source-dir)
      SOURCE_DIR="${2:-}"; shift 2 ;;
    --repo-url)
      REPO_URL="${2:-}"; shift 2 ;;
    --branch)
      BRANCH="${2:-}"; shift 2 ;;
    --project)
      PROJECT_REL_PATH="${2:-}"; shift 2 ;;
    -h|--help)
      usage; exit 0 ;;
    *)
      echo "Unknown option: $1" >&2
      usage
      exit 1 ;;
  esac
done

if [[ "$EUID" -ne 0 ]]; then
  echo "请使用 sudo/root 运行该脚本。" >&2
  exit 1
fi

echo "==> [1/8] 安装系统依赖"
apt-get update
apt-get install -y nginx unzip curl ca-certificates gnupg lsb-release libreoffice git rsync

echo "==> [2/8] 安装 .NET 8 SDK (如未安装)"
if ! command -v dotnet >/dev/null 2>&1; then
  wget -q https://packages.microsoft.com/config/ubuntu/"$(lsb_release -rs)"/packages-microsoft-prod.deb -O /tmp/packages-microsoft-prod.deb
  dpkg -i /tmp/packages-microsoft-prod.deb
  apt-get update
fi

if ! dotnet --list-sdks 2>/dev/null | grep -q '^8\.'; then
  apt-get install -y dotnet-sdk-8.0
fi

echo "==> [2.1/8] 确保 .NET 8 运行时完整"
if ! dotnet --list-runtimes 2>/dev/null | grep -q '^Microsoft.NETCore.App 8\.'; then
  apt-get install -y dotnet-runtime-8.0
fi

if ! dotnet --list-runtimes 2>/dev/null | grep -q '^Microsoft.AspNetCore.App 8\.'; then
  apt-get install -y aspnetcore-runtime-8.0
fi

echo "==> [3/8] 拉取最新源码"
if [[ -d "${SOURCE_DIR}/.git" ]]; then
  git -C "$SOURCE_DIR" fetch --all --prune
  git -C "$SOURCE_DIR" checkout "$BRANCH"
  git -C "$SOURCE_DIR" pull --ff-only origin "$BRANCH"
else
  rm -rf "$SOURCE_DIR"
  git clone --branch "$BRANCH" --depth 1 "$REPO_URL" "$SOURCE_DIR"
fi

PROJECT_PATH="${SOURCE_DIR}/${PROJECT_REL_PATH}"
if [[ ! -f "$PROJECT_PATH" ]]; then
  echo "未找到项目文件: $PROJECT_PATH" >&2
  exit 1
fi

SOURCE_COMMIT="$(git -C "$SOURCE_DIR" rev-parse --short HEAD)"
SOURCE_SUBJECT="$(git -C "$SOURCE_DIR" log -1 --pretty=%s)"

echo "==> [4/8] 发布应用"
rm -rf "$PUBLISH_DIR"
mkdir -p "$PUBLISH_DIR"
dotnet publish "$PROJECT_PATH" -c Release -o "$PUBLISH_DIR"

echo "==> [5/8] 同步到安装目录: $INSTALL_DIR"
mkdir -p "$INSTALL_DIR"
rsync -a --delete "$PUBLISH_DIR"/ "$INSTALL_DIR"/
chown -R "$APP_USER":"$APP_GROUP" "$INSTALL_DIR"

SERVICE_FILE="/etc/systemd/system/${APP_NAME}.service"
echo "==> [6/8] 配置 systemd: $SERVICE_FILE"
cat > "$SERVICE_FILE" <<EOF
[Unit]
Description=WordNormalizer Web
After=network.target

[Service]
WorkingDirectory=${INSTALL_DIR}
ExecStart=/usr/bin/dotnet ${INSTALL_DIR}/WordNormalizer.Web.dll
Restart=always
RestartSec=5
Environment=ASPNETCORE_URLS=http://127.0.0.1:${APP_PORT}
Environment=ASPNETCORE_ENVIRONMENT=Production
User=${APP_USER}
Group=${APP_GROUP}

[Install]
WantedBy=multi-user.target
EOF

systemctl daemon-reload
systemctl enable --now "${APP_NAME}"
systemctl restart "${APP_NAME}"

NGINX_SITE="/etc/nginx/sites-available/${APP_NAME}"
SERVER_NAME="${DOMAIN:-_}"
echo "==> [7/8] 配置 Nginx: $NGINX_SITE"
cat > "$NGINX_SITE" <<EOF
server {
    listen 80;
    server_name ${SERVER_NAME};

    client_max_body_size 256m;

    location / {
        proxy_pass         http://127.0.0.1:${APP_PORT};
        proxy_http_version 1.1;
        proxy_set_header   Host \$host;
        proxy_set_header   X-Forwarded-For \$proxy_add_x_forwarded_for;
        proxy_set_header   X-Forwarded-Proto \$scheme;
    }
}
EOF

ln -sf "$NGINX_SITE" "/etc/nginx/sites-enabled/${APP_NAME}"
rm -f /etc/nginx/sites-enabled/default
nginx -t
systemctl reload nginx

echo "==> [8/8] 可选 HTTPS 配置"
if [[ "$ENABLE_HTTPS" == "true" && -n "$DOMAIN" && -n "$EMAIL" ]]; then
  apt-get install -y certbot python3-certbot-nginx
  certbot --nginx -d "$DOMAIN" --non-interactive --agree-tos -m "$EMAIL" --redirect
  systemctl reload nginx
  echo "HTTPS 已配置: https://${DOMAIN}"
else
  echo "跳过 HTTPS 自动签发。"
  if [[ -z "$DOMAIN" ]]; then
    echo "提示: 传入 --domain 和 --email 可自动启用 HTTPS。"
  fi
fi

SERVICE_PID="$(systemctl show -p MainPID --value "${APP_NAME}")"
DLL_MTIME="$(stat -c '%y' "$DLL_PATH")"

echo
echo "部署完成。"
echo "- 服务状态: systemctl status ${APP_NAME}"
echo "- 当前源码提交: ${SOURCE_COMMIT} ${SOURCE_SUBJECT}"
echo "- 当前运行 PID: ${SERVICE_PID}"
echo "- 发布文件: ${DLL_PATH}"
echo "- 发布文件时间: ${DLL_MTIME}"
echo "- 健康检查: curl -sS http://127.0.0.1:${APP_PORT}/api/health"
if [[ -n "$DOMAIN" ]]; then
  echo "- 访问地址: http://${DOMAIN}"
else
  echo "- 访问地址: http://<Lightsail公网IP>"
fi
