# WordNormalizer.Web

基于 `.NET 8` 的 Word 文档规范化服务，包含上传页面与后端处理 API。

## 功能

- 英文标点转中文（默认开启；不转换 `.`、`-`、`<>`）
- 标点字体统一（默认 `auto` 自动识别中文正文主字体）
- 数字统一为 `Times New Roman`（默认开启）
- 英文统一为 `Times New Roman`（默认开启）
- 同行空格规则处理
- `—` 统一为 `-`
- 支持 `.docx`，以及 `.doc`（需系统安装 `LibreOffice/soffice`）

## 本地运行

```bash
dotnet restore
dotnet run --project WordNormalizer.Web.csproj
```

打开 `http://localhost:5000` 或终端输出的 URL。

## API

### `POST /api/normalize`

`multipart/form-data` 字段：

- `file`：`.doc/.docx`
- `replaceEnglishPunctuation`：`true/false`（默认 `true`）
- `punctuationFont`：`auto` / 字体名 / `none`（默认 `auto`）
- `numberFont`：字体名 / `none`（默认 `Times New Roman`）
- `englishFont`：字体名 / `none`（默认 `Times New Roman`）

返回：

- `downloadUrl`：处理后文档下载地址
- `log`：本次处理日志

### `GET /api/files/{id}`

下载处理后的 `.docx` 文件。

## 发布到 Lightsail（Ubuntu）

以下假设你使用 Nginx + systemd：

1. 安装运行时与依赖

```bash
sudo apt update
sudo apt install -y nginx unzip
sudo apt install -y libreoffice
```

安装 .NET 8 Runtime（按微软官方仓库步骤执行）。

2. 发布程序（在你的开发机）

```bash
dotnet publish -c Release -o ./publish
```

把 `publish/` 上传到服务器，例如 `/opt/word-normalizer`。

3. 创建 systemd 服务 `/etc/systemd/system/word-normalizer.service`

```ini
[Unit]
Description=WordNormalizer Web
After=network.target

[Service]
WorkingDirectory=/opt/word-normalizer
ExecStart=/usr/bin/dotnet /opt/word-normalizer/WordNormalizer.Web.dll
Restart=always
RestartSec=5
Environment=ASPNETCORE_URLS=http://127.0.0.1:5080
Environment=ASPNETCORE_ENVIRONMENT=Production
User=www-data
Group=www-data

[Install]
WantedBy=multi-user.target
```

启动服务：

```bash
sudo systemctl daemon-reload
sudo systemctl enable --now word-normalizer
sudo systemctl status word-normalizer
```

4. 配置 Nginx 反向代理 `/etc/nginx/sites-available/word-normalizer`

```nginx
server {
    listen 80;
    server_name your-domain.com;

    client_max_body_size 50m;

    location / {
        proxy_pass         http://127.0.0.1:5080;
        proxy_http_version 1.1;
        proxy_set_header   Host $host;
        proxy_set_header   X-Forwarded-For $proxy_add_x_forwarded_for;
        proxy_set_header   X-Forwarded-Proto $scheme;
    }
}
```

启用并重载：

```bash
sudo ln -s /etc/nginx/sites-available/word-normalizer /etc/nginx/sites-enabled/
sudo nginx -t
sudo systemctl reload nginx
```

5. 配置 HTTPS（推荐）

使用 `certbot` 为域名签发证书并自动改写 Nginx 配置。

