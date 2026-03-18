#!/usr/bin/env python3

import argparse
import datetime
import email
import imaplib
import json
import os
import shlex
import sqlite3
import ssl
import sys
from email.header import decode_header
from email.message import Message
from typing import Dict, Iterable, List, Optional, Tuple
from urllib.error import HTTPError, URLError
from urllib.parse import urlencode
from urllib.request import Request, urlopen


DEFAULT_IMAP_HOST = "outlook.office365.com"
DEFAULT_IMAP_PORT = 993
DEFAULT_TENANT = "common"
DEFAULT_SCOPE = "https://outlook.office.com/IMAP.AccessAsUser.All offline_access"
DEFAULT_TOKEN_BASE_URL = "https://login.microsoftonline.com"
DEFAULT_TOKEN_DB = os.path.join(os.getcwd(), "outlook_tokens.db")
DEFAULT_MAILBOX = "INBOX"
DEFAULT_OTP_MAILBOX_FALLBACKS = ("Junk Email", "Junk", "Spam")


class ImapConfig(object):
    def __init__(
        self,
        email_address,
        client_id,
        refresh_token=None,
        client_secret=None,
        tenant=DEFAULT_TENANT,
        token_base_url=DEFAULT_TOKEN_BASE_URL,
        scope=DEFAULT_SCOPE,
        host=DEFAULT_IMAP_HOST,
        port=DEFAULT_IMAP_PORT,
        mailbox=DEFAULT_MAILBOX,
        mailboxes=None,
        search="ALL",
        limit=10,
        include_body=False,
        body_chars=200,
        timeout=30,
        token_db=DEFAULT_TOKEN_DB,
        save_refresh_token=True,
    ):
        self.email_address = email_address
        self.client_id = client_id
        self.refresh_token = refresh_token
        self.client_secret = client_secret
        self.tenant = tenant
        self.token_base_url = token_base_url.rstrip("/")
        self.scope = scope
        self.host = host
        self.port = port
        self.mailbox = mailbox
        self.mailboxes = normalize_mailboxes(mailboxes or [mailbox])
        self.search = search
        self.limit = limit
        self.include_body = include_body
        self.body_chars = body_chars
        self.timeout = timeout
        self.token_db = token_db
        self.save_refresh_token = save_refresh_token


def build_parser():
    parser = argparse.ArgumentParser(
        description="使用 OAuth2 登录 Outlook IMAP 并读取邮件。"
    )
    parser.add_argument(
        "--email",
        default=os.getenv("OUTLOOK_EMAIL"),
        help="邮箱地址，也可通过环境变量 OUTLOOK_EMAIL 提供。",
    )
    parser.add_argument(
        "--client-id",
        default=os.getenv("OUTLOOK_CLIENT_ID"),
        help="Azure / Entra 应用的 client_id，也可通过环境变量 OUTLOOK_CLIENT_ID 提供。",
    )
    parser.add_argument(
        "--refresh-token",
        default=os.getenv("OUTLOOK_REFRESH_TOKEN"),
        help="OAuth2 refresh_token；不传时会尝试从 SQLite 按 client_id + email + tenant 读取。",
    )
    parser.add_argument(
        "--client-secret",
        default=os.getenv("OUTLOOK_CLIENT_SECRET"),
        help="可选。Confidential Client 场景需要；也可通过环境变量 OUTLOOK_CLIENT_SECRET 提供。",
    )
    parser.add_argument(
        "--tenant",
        default=os.getenv("OUTLOOK_TENANT", DEFAULT_TENANT),
        help="租户，默认 common；也可填 organizations、consumers 或具体 tenant id。",
    )
    parser.add_argument(
        "--scope",
        default=os.getenv("OUTLOOK_SCOPE", DEFAULT_SCOPE),
        help="刷新 access_token 时请求的 scope。默认适用于 Outlook IMAP。",
    )
    parser.add_argument(
        "--token-base-url",
        default=os.getenv("OUTLOOK_TOKEN_BASE_URL", DEFAULT_TOKEN_BASE_URL),
        help="OAuth2 token 基础地址，默认 https://login.microsoftonline.com",
    )
    parser.add_argument(
        "--token-db",
        default=os.getenv("OUTLOOK_TOKEN_DB", DEFAULT_TOKEN_DB),
        help="SQLite token 数据库路径，默认当前运行目录下的 outlook_tokens.db",
    )
    parser.add_argument(
        "--no-save-refresh-token",
        action="store_true",
        help="不保存 token 接口返回的最新 refresh_token。",
    )
    parser.add_argument(
        "--import-file",
        help="从文件导入初始 token 数据；会先刷新一次 token，成功后再写入 SQLite。",
    )
    parser.add_argument(
        "--mark-used",
        action="store_true",
        help="将指定邮箱标记为已使用。",
    )
    parser.add_argument(
        "--mark-unused",
        action="store_true",
        help="将指定邮箱标记为未使用。",
    )
    parser.add_argument(
        "--host",
        default=os.getenv("OUTLOOK_IMAP_HOST", DEFAULT_IMAP_HOST),
        help="IMAP 主机，默认 {}。".format(DEFAULT_IMAP_HOST),
    )
    parser.add_argument(
        "--port",
        type=int,
        default=int(os.getenv("OUTLOOK_IMAP_PORT", str(DEFAULT_IMAP_PORT))),
        help="IMAP 端口，默认 {}。".format(DEFAULT_IMAP_PORT),
    )
    parser.add_argument(
        "--mailbox",
        default=os.getenv("OUTLOOK_MAILBOX", DEFAULT_MAILBOX),
        help="要读取的主邮箱文件夹，默认 {}。".format(DEFAULT_MAILBOX),
    )
    parser.add_argument(
        "--mailboxes",
        default=os.getenv("OUTLOOK_MAILBOXES"),
        help="可选。按逗号分隔指定多个邮箱文件夹，按顺序依次读取，例如: INBOX,Junk Email。",
    )
    parser.add_argument(
        "--search",
        default=os.getenv("OUTLOOK_SEARCH", "ALL"),
        help='IMAP 搜索条件，默认 "ALL"。例如: UNSEEN、FROM "someone@example.com"。',
    )
    parser.add_argument(
        "--limit",
        type=int,
        default=int(os.getenv("OUTLOOK_LIMIT", "10")),
        help="最多读取最近多少封邮件，默认 10。",
    )
    parser.add_argument(
        "--include-body",
        action="store_true",
        help="输出邮件正文摘要。",
    )
    parser.add_argument(
        "--body-chars",
        type=int,
        default=int(os.getenv("OUTLOOK_BODY_CHARS", "200")),
        help="正文摘要最大字符数，默认 200。",
    )
    parser.add_argument(
        "--timeout",
        type=int,
        default=int(os.getenv("OUTLOOK_TIMEOUT", "30")),
        help="网络请求超时秒数，默认 30。",
    )
    return parser


def parse_args():
    parser = build_parser()
    args = parser.parse_args()

    if args.mark_used and args.mark_unused:
        parser.error("--mark-used 和 --mark-unused 不能同时使用。")

    if args.import_file:
        if args.timeout <= 0:
            parser.error("--timeout 必须大于 0。")
        return args

    if args.mark_used or args.mark_unused:
        if not args.email:
            parser.error("使用标记接口时，必须提供 --email，或设置 OUTLOOK_EMAIL。")
        if not args.client_id:
            parser.error("使用标记接口时，必须提供 --client-id，或设置 OUTLOOK_CLIENT_ID。")
        return args

    if not args.email:
        parser.error("必须提供 --email，或设置 OUTLOOK_EMAIL。")
    if not args.client_id:
        parser.error("必须提供 --client-id，或设置 OUTLOOK_CLIENT_ID。")
    if args.limit <= 0:
        parser.error("--limit 必须大于 0。")
    if args.body_chars <= 0:
        parser.error("--body-chars 必须大于 0。")
    if args.timeout <= 0:
        parser.error("--timeout 必须大于 0。")

    return args


def build_config(args):
    mailboxes = parse_mailboxes_arg(args.mailboxes)
    return ImapConfig(
        email_address=args.email,
        client_id=args.client_id,
        refresh_token=args.refresh_token,
        client_secret=args.client_secret,
        tenant=args.tenant,
        token_base_url=args.token_base_url,
        scope=args.scope,
        host=args.host,
        port=args.port,
        mailbox=args.mailbox,
        mailboxes=mailboxes or [args.mailbox],
        search=args.search,
        limit=args.limit,
        include_body=args.include_body,
        body_chars=args.body_chars,
        timeout=args.timeout,
        token_db=args.token_db,
        save_refresh_token=not args.no_save_refresh_token,
    )


def utc_timestamp():
    # type: () -> str
    return datetime.datetime.utcnow().replace(microsecond=0).isoformat() + "Z"


def normalize_email(value):
    # type: (str) -> str
    return value.strip().lower()


def normalize_mailboxes(values):
    # type: (Iterable[str]) -> List[str]
    mailboxes = []  # type: List[str]
    seen = set()
    for value in values:
        if value is None:
            continue
        mailbox = value.strip()
        if not mailbox:
            continue
        lookup_key = mailbox.lower()
        if lookup_key in seen:
            continue
        seen.add(lookup_key)
        mailboxes.append(mailbox)
    return mailboxes


def parse_mailboxes_arg(raw_value):
    # type: (Optional[str]) -> List[str]
    if not raw_value:
        return []
    return normalize_mailboxes(raw_value.split(","))


def extend_mailboxes(base_mailboxes, extra_mailboxes):
    # type: (Iterable[str], Iterable[str]) -> List[str]
    return normalize_mailboxes(list(base_mailboxes) + list(extra_mailboxes))


def connect_token_db(path):
    # type: (str) -> sqlite3.Connection
    directory = os.path.dirname(os.path.abspath(path))
    if directory and not os.path.exists(directory):
        os.makedirs(directory)

    connection = sqlite3.connect(path)
    connection.row_factory = sqlite3.Row
    initialize_token_db(connection)
    return connection


def initialize_token_db(connection):
    # type: (sqlite3.Connection) -> None
    connection.execute(
        """
        CREATE TABLE IF NOT EXISTS oauth_tokens (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            client_id TEXT NOT NULL,
            email TEXT NOT NULL,
            tenant TEXT NOT NULL,
            scope TEXT NOT NULL,
            refresh_token TEXT NOT NULL,
            updated_at TEXT NOT NULL,
            is_used INTEGER NOT NULL DEFAULT 0,
            UNIQUE(client_id, email, tenant)
        )
        """
    )

    columns = [row[1] for row in connection.execute("PRAGMA table_info(oauth_tokens)").fetchall()]
    if "is_used" not in columns:
        connection.execute("ALTER TABLE oauth_tokens ADD COLUMN is_used INTEGER NOT NULL DEFAULT 0")

    connection.commit()


def upsert_refresh_token(token_db_path, client_id, email_address, tenant, scope, refresh_token):
    # type: (str, str, str, str, str, str) -> None
    connection = connect_token_db(token_db_path)
    try:
        connection.execute(
            """
            INSERT INTO oauth_tokens (client_id, email, tenant, scope, refresh_token, updated_at, is_used)
            VALUES (?, ?, ?, ?, ?, ?, 0)
            ON CONFLICT(client_id, email, tenant)
            DO UPDATE SET
                scope = excluded.scope,
                refresh_token = excluded.refresh_token,
                updated_at = excluded.updated_at
            """,
            (
                client_id,
                normalize_email(email_address),
                tenant,
                scope,
                refresh_token,
                utc_timestamp(),
            ),
        )
        connection.commit()
    finally:
        connection.close()


def get_stored_refresh_token(token_db_path, client_id, email_address, tenant):
    # type: (str, str, str, str) -> Optional[str]
    if not os.path.exists(token_db_path):
        return None

    connection = connect_token_db(token_db_path)
    try:
        row = connection.execute(
            """
            SELECT refresh_token
            FROM oauth_tokens
            WHERE client_id = ? AND email = ? AND tenant = ?
            """,
            (client_id, normalize_email(email_address), tenant),
        ).fetchone()
    finally:
        connection.close()

    if row is None:
        return None
    return row["refresh_token"]



def update_email_used_status(token_db_path, client_id, email_address, tenant, is_used):
    # type: (str, str, str, str, bool) -> int
    connection = connect_token_db(token_db_path)
    try:
        cursor = connection.execute(
            """
            UPDATE oauth_tokens
            SET is_used = ?, updated_at = ?
            WHERE client_id = ? AND email = ? AND tenant = ?
            """,
            (1 if is_used else 0, utc_timestamp(), client_id, normalize_email(email_address), tenant),
        )
        connection.commit()
        return cursor.rowcount
    finally:
        connection.close()


def get_email_usage_status(token_db_path, client_id, email_address, tenant):
    # type: (str, str, str, str) -> Optional[int]
    if not os.path.exists(token_db_path):
        return None

    connection = connect_token_db(token_db_path)
    try:
        row = connection.execute(
            """
            SELECT is_used
            FROM oauth_tokens
            WHERE client_id = ? AND email = ? AND tenant = ?
            """,
            (client_id, normalize_email(email_address), tenant),
        ).fetchone()
    finally:
        connection.close()

    if row is None:
        return None
    return row["is_used"]


def parse_delimited_import_line(line):
    # type: (str) -> Optional[Dict[str, str]]
    if "----" not in line:
        return None

    parts = line.split("----", 3)
    if len(parts) != 4:
        raise RuntimeError("导入文件四段格式应为：邮箱----密码----client_id----refresh_token")

    email_address = parts[0].strip()
    password = parts[1].strip()
    client_id = parts[2].strip()
    refresh_token = parts[3].strip()
    if not email_address or not client_id or not refresh_token:
        raise RuntimeError("导入文件四段格式缺少 email、client_id 或 refresh_token。")

    return {
        "email": email_address,
        "password": password,
        "client_id": client_id,
        "refresh_token": refresh_token,
        "tenant": DEFAULT_TENANT,
        "scope": DEFAULT_SCOPE,
    }


def parse_key_value_import(lines):
    # type: (List[str]) -> Optional[Dict[str, str]]
    parsed = {}  # type: Dict[str, str]
    for line in lines:
        if line.startswith("#"):
            continue
        if "=" in line:
            key, value = line.split("=", 1)
        elif ":" in line:
            key, value = line.split(":", 1)
        else:
            continue
        key = key.strip().lower().replace("-", "_")
        parsed[key] = value.strip().strip('"').strip("'")

    if not parsed:
        return None

    email_address = parsed.get("email") or parsed.get("mail") or parsed.get("username") or parsed.get("outlook_email")
    refresh_token = parsed.get("refresh_token") or parsed.get("refreshtoken") or parsed.get("outlook_refresh_token")
    client_id = parsed.get("client_id") or parsed.get("clientid") or parsed.get("outlook_client_id")
    tenant = parsed.get("tenant") or parsed.get("outlook_tenant") or DEFAULT_TENANT
    scope = parsed.get("scope") or parsed.get("outlook_scope") or DEFAULT_SCOPE
    password = parsed.get("pwd") or parsed.get("password") or ""
    if not email_address or not refresh_token:
        raise RuntimeError("导入文件缺少 email 或 refresh_token。")

    return {
        "email": email_address,
        "password": password,
        "client_id": client_id,
        "refresh_token": refresh_token,
        "tenant": tenant,
        "scope": scope,
    }


def parse_simple_import(lines):
    # type: (List[str]) -> Dict[str, str]
    if len(lines) < 2:
        raise RuntimeError("导入文件至少需要两行：email 和 refresh_token。")

    email_address = lines[0]
    tenant = DEFAULT_TENANT
    refresh_token = lines[-1]
    if len(lines) >= 3 and lines[1] in ("common", "organizations", "consumers"):
        tenant = lines[1]

    return {
        "email": email_address,
        "password": "",
        "client_id": "",
        "refresh_token": refresh_token,
        "tenant": tenant,
        "scope": DEFAULT_SCOPE,
    }


def parse_import_file(path):
    # type: (str) -> Dict[str, str]
    if not os.path.exists(path):
        raise RuntimeError("导入文件不存在: {}".format(path))

    with open(path, "r") as handle:
        lines = [line.strip() for line in handle.read().splitlines() if line.strip()]

    if not lines:
        raise RuntimeError("导入文件为空: {}".format(path))

    delimited = parse_delimited_import_line(lines[0])
    if delimited:
        return delimited

    key_value = parse_key_value_import(lines)
    if key_value:
        return key_value

    return parse_simple_import(lines)


def resolve_import_client_id(args, import_data):
    # type: (argparse.Namespace, Dict[str, str]) -> str
    file_client_id = import_data.get("client_id") or ""
    if args.client_id and file_client_id and args.client_id != file_client_id:
        raise RuntimeError("命令行 client_id 与导入文件中的 client_id 不一致。")
    resolved_client_id = args.client_id or file_client_id
    if not resolved_client_id:
        raise RuntimeError("导入文件中缺少 client_id，且命令行也未提供 --client-id。")
    return resolved_client_id


def resolve_refresh_token(config):
    # type: (ImapConfig) -> str
    if config.refresh_token:
        return config.refresh_token

    stored_refresh_token = get_stored_refresh_token(
        config.token_db,
        config.client_id,
        config.email_address,
        config.tenant,
    )
    if stored_refresh_token:
        return stored_refresh_token

    raise RuntimeError(
        "未提供 refresh_token，且 SQLite 数据库中未找到与 client_id + email + tenant 关联的可用 refresh_token。"
    )


def decode_mime_words(value):
    # type: (Optional[str]) -> str
    if not value:
        return ""

    chunks = []  # type: List[str]
    for part, encoding in decode_header(value):
        if isinstance(part, bytes):
            chunks.append(part.decode(encoding or "utf-8", errors="replace"))
        else:
            chunks.append(part)
    return "".join(chunks)


def extract_text_body(message):
    # type: (Message) -> str
    if message.is_multipart():
        parts = message.walk()  # type: Iterable[Message]
    else:
        parts = [message]

    body_parts = []  # type: List[str]
    for part in parts:
        content_type = part.get_content_type()
        content_disposition = (part.get("Content-Disposition") or "").lower()
        if content_type != "text/plain" or "attachment" in content_disposition:
            continue

        payload = part.get_payload(decode=True)
        if payload is None:
            continue

        charset = part.get_content_charset() or "utf-8"
        body_parts.append(payload.decode(charset, errors="replace").strip())

    return "\n".join([item for item in body_parts if item]).strip()


def format_preview(text, max_chars):
    # type: (str, int) -> str
    compact = " ".join(text.split())
    if len(compact) <= max_chars:
        return compact
    return compact[: max_chars - 3] + "..."


def parse_search_criteria(search_criteria):
    # type: (str) -> List[str]
    parts = shlex.split(search_criteria)
    return parts or ["ALL"]


def build_token_url(config):
    # type: (ImapConfig) -> str
    return "{}/{}/oauth2/v2.0/token".format(config.token_base_url, config.tenant)


def fetch_token_data(config):
    # type: (ImapConfig) -> Dict[str, object]
    form_data = {
        "client_id": config.client_id,
        "grant_type": "refresh_token",
        "refresh_token": resolve_refresh_token(config),
        "scope": config.scope,
    }
    if config.client_secret:
        form_data["client_secret"] = config.client_secret

    payload = urlencode(form_data).encode("utf-8")
    request = Request(
        build_token_url(config),
        data=payload,
        headers={"Content-Type": "application/x-www-form-urlencoded"},
        method="POST",
    )

    try:
        response = urlopen(request, timeout=config.timeout)
        raw_body = response.read().decode("utf-8")
    except HTTPError as exc:
        error_body = exc.read().decode("utf-8", errors="replace")
        raise RuntimeError("获取 access_token 失败: HTTP {} {}".format(exc.code, error_body))
    except URLError as exc:
        raise RuntimeError("访问 token 接口失败: {}".format(exc))

    try:
        token_data = json.loads(raw_body)
    except ValueError:
        raise RuntimeError("token 接口返回了无法解析的 JSON: {}".format(raw_body))

    access_token = token_data.get("access_token")
    if not access_token:
        raise RuntimeError("token 接口未返回 access_token: {}".format(raw_body))

    token_data["effective_refresh_token"] = token_data.get("refresh_token") or form_data["refresh_token"]
    return token_data


def request_access_token(config):
    # type: (ImapConfig) -> Dict[str, object]
    token_data = fetch_token_data(config)
    if config.save_refresh_token:
        upsert_refresh_token(
            token_db_path=config.token_db,
            client_id=config.client_id,
            email_address=config.email_address,
            tenant=config.tenant,
            scope=config.scope,
            refresh_token=token_data["effective_refresh_token"],
        )
    return token_data


def import_initial_token(args):
    # type: (argparse.Namespace) -> Tuple[str, str, str]
    data = parse_import_file(args.import_file)
    client_id = resolve_import_client_id(args, data)
    email_address = data["email"]
    tenant = data.get("tenant") or args.tenant or DEFAULT_TENANT
    scope = data.get("scope") or args.scope or DEFAULT_SCOPE

    config = ImapConfig(
        email_address=email_address,
        client_id=client_id,
        refresh_token=data["refresh_token"],
        client_secret=args.client_secret,
        tenant=tenant,
        token_base_url=args.token_base_url,
        scope=scope,
        timeout=args.timeout,
        token_db=args.token_db,
        save_refresh_token=False,
    )

    token_data = fetch_token_data(config)
    upsert_refresh_token(
        token_db_path=args.token_db,
        client_id=client_id,
        email_address=email_address,
        tenant=tenant,
        scope=scope,
        refresh_token=token_data["effective_refresh_token"],
    )
    return client_id, email_address, tenant


def build_xoauth2_string(email_address, access_token):
    # type: (str, str) -> bytes
    auth_string = "user={0}\x01auth=Bearer {1}\x01\x01".format(email_address, access_token)
    return auth_string.encode("utf-8")


def fetch_message_ids(connection, search_criteria):
    # type: (imaplib.IMAP4_SSL, str) -> List[bytes]
    status, data = connection.search(None, *parse_search_criteria(search_criteria))
    if status != "OK":
        raise RuntimeError("搜索邮件失败: {!r}".format(data))

    if not data or not data[0]:
        return []

    return data[0].split()


def fetch_messages_from_mailbox(
    connection,
    mailbox,
    search_criteria,
    limit,
    include_body,
    body_chars,
    full_body=False,
):
    # type: (imaplib.IMAP4_SSL, str, str, int, bool, int, bool) -> List[Dict[str, str]]
    status, data = connection.select(mailbox, readonly=True)
    if status != "OK":
        raise RuntimeError("打开邮箱文件夹失败 [{}]: {!r}".format(mailbox, data))

    message_ids = fetch_message_ids(connection, search_criteria)
    latest_ids = list(reversed(message_ids[-limit:]))
    messages = []  # type: List[Dict[str, str]]

    for message_id in latest_ids:
        status, response = connection.fetch(message_id, "(RFC822)")
        if status != "OK":
            raise RuntimeError(
                "读取邮件 {} 失败: {!r}".format(message_id.decode(), response)
            )

        raw_message = None
        for part in response:
            if isinstance(part, tuple) and len(part) > 1 and isinstance(part[1], bytes):
                raw_message = part[1]
                break

        if raw_message is None:
            continue

        message = email.message_from_bytes(raw_message)
        record = {
            "mailbox": mailbox,
            "seq": message_id.decode(),
            "subject": decode_mime_words(message.get("Subject")) or "(无主题)",
            "from": decode_mime_words(message.get("From")) or "",
            "date": decode_mime_words(message.get("Date")) or "",
        }

        if include_body:
            body = extract_text_body(message)
            body_key = "body" if full_body else "body_preview"
            record[body_key] = body if full_body else (format_preview(body, body_chars) if body else "")

        messages.append(record)

    return messages


def fetch_latest_messages(config, access_token):
    # type: (ImapConfig, str) -> List[Dict[str, str]]
    ssl_context = ssl.create_default_context()
    connection = imaplib.IMAP4_SSL(config.host, config.port, ssl_context=ssl_context)

    try:
        xoauth2_bytes = build_xoauth2_string(config.email_address, access_token)
        connection.authenticate("XOAUTH2", lambda unused: xoauth2_bytes)

        messages = []  # type: List[Dict[str, str]]
        last_error = None  # type: Optional[Exception]
        selected_mailbox_count = 0

        for mailbox in config.mailboxes:
            if len(messages) >= config.limit:
                break
            try:
                mailbox_messages = fetch_messages_from_mailbox(
                    connection=connection,
                    mailbox=mailbox,
                    search_criteria=config.search,
                    limit=config.limit - len(messages),
                    include_body=config.include_body,
                    body_chars=config.body_chars,
                    full_body=False,
                )
            except (RuntimeError, imaplib.IMAP4.error) as exc:
                last_error = RuntimeError(
                    "打开邮箱文件夹失败 [{}]: {}".format(mailbox, exc)
                )
                continue

            selected_mailbox_count += 1
            messages.extend(mailbox_messages)

        if not messages and selected_mailbox_count == 0 and last_error is not None:
            raise last_error

        return messages
    finally:
        try:
            connection.logout()
        except Exception:
            pass


def print_messages(messages, include_body, body_chars=200):
    # type: (List[Dict[str, str]], bool, int) -> None
    if not messages:
        print("没有匹配到邮件。")
        return

    for index, message in enumerate(messages, start=1):
        print("[{}] Seq: {}".format(index, message["seq"]))
        mailbox = message.get("mailbox")
        if mailbox:
            print("Mailbox: {}".format(mailbox))
        print("Subject: {}".format(message["subject"]))
        print("From:    {}".format(message["from"]))
        print("Date:    {}".format(message["date"]))
        if include_body:
            preview = message.get("body_preview")
            if preview is None:
                preview = format_preview(message.get("body") or "", body_chars)
            if not preview:
                preview = "(无可提取正文)"
            print("Body:    {}".format(preview))
        print("-" * 60)


def main():
    # type: () -> int
    args = parse_args()

    if args.import_file:
        try:
            client_id, email_address, tenant = import_initial_token(args)
        except Exception as exc:
            print("导入初始 token 失败: {}".format(exc), file=sys.stderr)
            return 1
        print("已导入初始 token 到 SQLite: {}".format(args.token_db))
        print("client_id: {}".format(client_id))
        print("email: {}".format(email_address))
        print("tenant: {}".format(tenant))
        return 0

    if args.mark_used or args.mark_unused:
        is_used = bool(args.mark_used)
        try:
            rowcount = update_email_used_status(
                token_db_path=args.token_db,
                client_id=args.client_id,
                email_address=args.email,
                tenant=args.tenant,
                is_used=is_used,
            )
        except Exception as exc:
            print("更新邮箱使用状态失败: {}".format(exc), file=sys.stderr)
            return 1

        if rowcount == 0:
            print("未找到对应邮箱记录，无法更新使用状态。", file=sys.stderr)
            return 1

        status_text = "已使用" if is_used else "未使用"
        print("邮箱使用状态已更新为: {}".format(status_text))
        print("client_id: {}".format(args.client_id))
        print("email: {}".format(normalize_email(args.email)))
        print("tenant: {}".format(args.tenant))
        return 0

    config = build_config(args)
    try:
        from outlook_mail_provider import OutlookMailProvider

        provider = OutlookMailProvider(
            email_address=config.email_address,
            client_id=config.client_id,
            token_db=config.token_db,
            client_secret=config.client_secret,
            tenant=config.tenant,
            scope=config.scope,
            token_base_url=config.token_base_url,
            host=config.host,
            port=config.port,
            mailbox=config.mailbox,
            mailboxes=config.mailboxes,
            timeout=config.timeout,
            save_refresh_token=config.save_refresh_token,
        )
        messages = provider.fetch_emails(
            search=config.search,
            limit=config.limit,
            include_body=config.include_body,
            mailboxes=config.mailboxes,
        )
    except imaplib.IMAP4.error as exc:
        print("IMAP OAuth2 认证失败: {}".format(exc), file=sys.stderr)
        print(
            "请确认邮箱地址、IMAP 权限、scope 与 refresh_token 属于同一个账户，并且租户允许 IMAP OAuth2。",
            file=sys.stderr,
        )
        return 1
    except Exception as exc:
        print("程序执行失败: {}".format(exc), file=sys.stderr)
        return 1

    print_messages(
        messages,
        include_body=config.include_body,
        body_chars=config.body_chars,
    )
    if config.save_refresh_token:
        print("最新 refresh_token 已保存到 SQLite: {}".format(config.token_db), file=sys.stderr)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
