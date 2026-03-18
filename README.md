# Outlook IMAP 邮件读取示例（OAuth2 + SQLite）

这是一个使用 Python 标准库实现的 Outlook IMAP OAuth2 登录与邮件读取示例，无需额外安装第三方依赖。

## 功能

- 使用 `client_id + refresh_token` 换取 `access_token`
- 使用 OAuth2 `XOAUTH2` 方式登录 Outlook IMAP
- 成功刷新后自动保存最新 `refresh_token` 到 SQLite
- 本地按 `client_id + email + tenant` 关联保存 token
- 支持从文件导入初始 token 数据到 SQLite
- 导入时会先刷新一次 token，刷新成功后才写入 SQLite
- 按搜索条件读取最近若干封邮件
- 输出邮件主题、发件人、日期
- 可选输出正文摘要
- `OutlookMailProvider.wait_for_otp()` 会自动按顺序检查 `INBOX`、`Junk Email`、`Junk`、`Spam`

## 环境要求

- Python 3.6+
- Outlook / Microsoft 365 邮箱已启用 IMAP
- 已有可用的 OAuth2 `client_id`
- 已有可用的 OAuth2 `refresh_token`
- `refresh_token` 对应的授权包含 IMAP 权限

默认服务地址：

- Token: `https://login.microsoftonline.com/{tenant}/oauth2/v2.0/token`
- IMAP Host: `outlook.office365.com`
- IMAP Port: `993`

## SQLite 存储

默认会在**程序运行目录**生成：

- `outlook_tokens.db`

可以通过以下方式自定义：

- 参数：`--token-db /path/to/outlook_tokens.db`
- 环境变量：`OUTLOOK_TOKEN_DB`

表设计：

- 表名：`oauth_tokens`
- 唯一键：`client_id + email + tenant`
- 主要字段：`client_id`、`email`、`tenant`、`scope`、`refresh_token`、`updated_at`、`is_used`

## 导入初始数据

支持先从文件读取，再刷新一次 token；只有刷新成功才会写入 SQLite。

### 文件格式一：四段格式

```txt
your_email@outlook.com----your_password----your_client_id----your_refresh_token
```

说明：

- 第二段 `password` 当前只做兼容读取，不参与 OAuth2 刷新
- `client_id` 可以来自文件，也可以通过 `--client-id` 传入
- 如果文件里的 `client_id` 与命令行传入的不一致，程序会报错

### 文件格式二：键值格式

```txt
email=your_email@outlook.com
client_id=your-client-id
refresh_token=your-refresh-token
tenant=common
scope=https://outlook.office.com/IMAP.AccessAsUser.All offline_access
```

### 文件格式三：简化行格式

```txt
your_email@outlook.com
your-refresh-token
```

### 导入命令

```bash
python3 outlook_imap.py --import-file 202603161011107510.txt
```

或者显式指定数据库：

```bash
python3 outlook_imap.py --import-file 202603161011107510.txt --token-db outlook_tokens.db
```

导入成功后程序会退出，不会继续连接 IMAP。

## 使用方式

### 方式一：首次直接运行

```bash
python3 outlook_imap.py \
  --email your_email@outlook.com \
  --client-id 'your-client-id' \
  --refresh-token 'your-refresh-token' \
  --tenant common \
  --limit 5 \
  --include-body
```

### 方式二：先导入 SQLite，再运行

```bash
python3 outlook_imap.py --import-file 202603161011107510.txt
python3 outlook_imap.py \
  --email your_email@outlook.com \
  --client-id 'your-client-id' \
  --tenant common \
  --limit 5
```

## 邮箱使用状态

数据库新增了 `is_used` 字段，用于标记邮箱是否已被使用：

- 默认值：`0`，表示未使用
- 已使用：`1`

命令行更新接口：

```bash
python3 outlook_imap.py --email your_email@outlook.com --client-id your-client-id --tenant common --mark-used
python3 outlook_imap.py --email your_email@outlook.com --client-id your-client-id --tenant common --mark-unused
```

在 Python 类里也可以这样更新：

```python
provider.set_mailbox_used(True)
provider.set_mailbox_used(False)
```

## 常用参数

- `--email`：邮箱地址
- `--client-id`：OAuth2 应用 ID
- `--refresh-token`：刷新令牌；不传则尝试从 SQLite 读取
- `--client-secret`：可选
- `--tenant`：默认 `common`
- `--scope`：默认 `https://outlook.office.com/IMAP.AccessAsUser.All offline_access`
- `--token-db`：SQLite 数据库路径
- `--import-file`：从文件导入初始 token 数据
- `--no-save-refresh-token`：禁用自动保存
- `--mailbox`：邮箱文件夹，默认 `INBOX`
- `--mailboxes`：可选。逗号分隔多个文件夹，按顺序读取，例如 `INBOX,Junk Email`
- `--search`：IMAP 搜索条件，默认 `ALL`
- `--limit`：最多读取最近多少封邮件
- `--include-body`：输出正文摘要
- `--body-chars`：正文摘要长度，默认 `200`

## 常见问题

### 1. 导入为什么要先刷新 token

因为这样可以在写入 SQLite 前先验证这条 `refresh_token` 是否还能成功换取新的 `access_token`。只有刷新成功，才会把最新的 `refresh_token` 写入数据库。

### 2. 脚本如何保证 refresh_token 和 client_id 关联

SQLite 里使用唯一键 `client_id + email + tenant`，因此同一个 `client_id` 下的不同账户不会混在一起。

### 3. access_token 会保存吗

不会。脚本只保存 `refresh_token`，`access_token` 仍然现用现取，不落盘。

## Python 类封装

新增了一个更接近业务调用方式的类：`outlook_mail_provider.py`。

主要能力：

- `create()`：从数据库中取一条未使用邮箱并返回 provider
- `fetch_emails()`：按顺序从一个或多个文件夹读取邮件
- `fetch_latest_email()`：读取最新一封邮件
- `wait_for_otp()`：轮询等待 OTP 验证码，并自动回退检查垃圾邮件文件夹
- `is_mailbox_used()`：读取邮箱是否已使用
- `set_mailbox_used()`：更新邮箱使用状态

最小示例：

```python
from outlook_mail_provider import OutlookMailProvider

provider = OutlookMailProvider.create(
    token_db="outlook_tokens.db",
    tenant="common",
    mark_used=True,
)
print(provider.email_address)

latest_email = provider.fetch_latest_email()
print(latest_email)
```

如果要显式指定多个文件夹：

```python
from outlook_mail_provider import OutlookMailProvider

provider = OutlookMailProvider(
    email_address="your_email@outlook.com",
    client_id="your-client-id",
    token_db="outlook_tokens.db",
    mailboxes=["INBOX", "Junk Email"],
)

otp = provider.wait_for_otp()
print(otp)
```

如果你已经知道邮箱，也可以直接实例化：

```python
from outlook_mail_provider import OutlookMailProvider

provider = OutlookMailProvider(
    email_address="your_email@outlook.com",
    client_id="your-client-id",
    token_db="outlook_tokens.db",
)

provider.set_mailbox_used(True)
```

## 文件说明

- `outlook_imap.py`：主程序
- `outlook_tokens.db`：默认生成的 SQLite token 数据库
