#!/usr/bin/env python3
"""
Outlook 邮箱服务 - OAuth2 IMAP 收件 & OTP 获取
复用现有的 Outlook IMAP + SQLite token 能力
"""

import imaplib
import logging
import re
import sqlite3
import ssl
import time
from typing import Dict, List, Optional

from outlook_imap import (
    DEFAULT_IMAP_HOST,
    DEFAULT_MAILBOX,
    DEFAULT_IMAP_PORT,
    DEFAULT_OTP_MAILBOX_FALLBACKS,
    DEFAULT_SCOPE,
    DEFAULT_TENANT,
    DEFAULT_TOKEN_BASE_URL,
    DEFAULT_TOKEN_DB,
    ImapConfig,
    build_xoauth2_string,
    extend_mailboxes,
    fetch_messages_from_mailbox,
    normalize_mailboxes,
    get_email_usage_status,
    request_access_token,
    update_email_used_status,
)

logger = logging.getLogger(__name__)


class OutlookMailProvider(object):
    """Outlook 邮箱提供者"""

    @classmethod
    def create(cls, token_db=DEFAULT_TOKEN_DB, tenant=DEFAULT_TENANT, mark_used=True):
        # type: (str, str, bool) -> "OutlookMailProvider"
        connection = sqlite3.connect(token_db)
        try:
            row = connection.execute(
                """
                SELECT email, client_id
                FROM oauth_tokens
                WHERE tenant = ? AND is_used = 0
                ORDER BY updated_at ASC, id ASC
                LIMIT 1
                """,
                (tenant,),
            ).fetchone()
        finally:
            connection.close()

        if row is None:
            raise RuntimeError("没有可用的未使用邮箱: tenant={}".format(tenant))

        provider = cls(
            email_address=row[0],
            client_id=row[1],
            token_db=token_db,
            tenant=tenant,
        )
        if mark_used:
            provider.set_mailbox_used(True)
        return provider

    def __init__(
        self,
        email_address,
        client_id,
        token_db=DEFAULT_TOKEN_DB,
        client_secret=None,
        tenant=DEFAULT_TENANT,
        scope=DEFAULT_SCOPE,
        token_base_url=DEFAULT_TOKEN_BASE_URL,
        host=DEFAULT_IMAP_HOST,
        port=DEFAULT_IMAP_PORT,
        mailbox=DEFAULT_MAILBOX,
        mailboxes=None,
        poll_interval=3,
        timeout=30,
        save_refresh_token=True,
    ):
        self.email_address = email_address.strip().lower()
        self.client_id = client_id
        self.token_db = token_db
        self.client_secret = client_secret
        self.tenant = tenant
        self.scope = scope
        self.token_base_url = token_base_url
        self.host = host
        self.port = port
        self.mailbox = mailbox
        self.mailboxes = normalize_mailboxes(mailboxes or [mailbox])
        self.poll_interval = poll_interval
        self.timeout = timeout
        self.save_refresh_token = save_refresh_token

    def _build_config(self, search="ALL", limit=10, include_body=True, mailboxes=None):
        # type: (str, int, bool, Optional[List[str]]) -> ImapConfig
        resolved_mailboxes = normalize_mailboxes(mailboxes or self.mailboxes or [self.mailbox])
        return ImapConfig(
            email_address=self.email_address,
            client_id=self.client_id,
            client_secret=self.client_secret,
            tenant=self.tenant,
            token_base_url=self.token_base_url,
            scope=self.scope,
            host=self.host,
            port=self.port,
            mailbox=resolved_mailboxes[0],
            mailboxes=resolved_mailboxes,
            search=search,
            limit=limit,
            include_body=include_body,
            timeout=self.timeout,
            token_db=self.token_db,
            save_refresh_token=self.save_refresh_token,
        )

    def _fetch_emails(self, search="ALL", limit=10, include_body=True, mailboxes=None):
        # type: (str, int, bool, Optional[List[str]]) -> List[Dict[str, str]]
        config = self._build_config(
            search=search,
            limit=limit,
            include_body=include_body,
            mailboxes=mailboxes,
        )
        token_data = request_access_token(config)
        access_token = token_data["access_token"]

        ssl_context = ssl.create_default_context()
        connection = imaplib.IMAP4_SSL(self.host, self.port, ssl_context=ssl_context)

        try:
            xoauth2_bytes = build_xoauth2_string(self.email_address, access_token)
            connection.authenticate("XOAUTH2", lambda unused: xoauth2_bytes)

            messages = []  # type: List[Dict[str, str]]
            last_error = None  # type: Optional[Exception]
            selected_mailbox_count = 0

            for mailbox in config.mailboxes:
                if len(messages) >= limit:
                    break
                try:
                    mailbox_messages = fetch_messages_from_mailbox(
                        connection=connection,
                        mailbox=mailbox,
                        search_criteria=search,
                        limit=limit - len(messages),
                        include_body=include_body,
                        body_chars=config.body_chars,
                        full_body=True,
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

    def fetch_latest_email(self, search="ALL", include_body=True):
        # type: (str, bool) -> Optional[Dict[str, str]]
        emails = self._fetch_emails(search=search, limit=1, include_body=include_body)
        if not emails:
            return None
        return emails[0]

    def fetch_emails(self, search="ALL", limit=10, include_body=True, mailboxes=None):
        # type: (str, int, bool, Optional[List[str]]) -> List[Dict[str, str]]
        return self._fetch_emails(
            search=search,
            limit=limit,
            include_body=include_body,
            mailboxes=mailboxes,
        )

    def _build_otp_mailboxes(self):
        # type: () -> List[str]
        return extend_mailboxes(self.mailboxes, DEFAULT_OTP_MAILBOX_FALLBACKS)

    @staticmethod
    def _extract_otp(content):
        # type: (str) -> Optional[str]
        patterns = [r"代码为\s*(\d{6})", r"code is\s*(\d{6})", r"\b(\d{6})\b"]
        for pattern in patterns:
            matches = re.findall(pattern, content, flags=re.IGNORECASE)
            if matches:
                return matches[0]
        return None

    def wait_for_otp(
        self,
        timeout=120,
        search="UNSEEN",
        sender_keyword=None,
        subject_keyword=None,
    ):
        # type: (int, str, Optional[str], Optional[str]) -> str
        logger.info("等待 Outlook OTP 验证码 (最长 %ss)...", timeout)
        start = time.time()
        sender_keyword = (sender_keyword or "").lower()
        subject_keyword = (subject_keyword or "").lower()
        otp_mailboxes = self._build_otp_mailboxes()

        while time.time() - start < timeout:
            emails = self._fetch_emails(
                search=search,
                limit=10,
                include_body=True,
                mailboxes=otp_mailboxes,
            )
            for item in emails:
                sender = item.get("from", "").lower()
                subject = item.get("subject", "").lower()
                body = item.get("body", "")
                haystack = "\n".join([sender, subject, body]).lower()

                if sender_keyword and sender_keyword not in sender:
                    continue
                if subject_keyword and subject_keyword not in subject:
                    continue

                otp = self._extract_otp(haystack)
                if otp:
                    logger.info(
                        "收到 Outlook OTP: %s (mailbox=%s)",
                        otp,
                        item.get("mailbox", ""),
                    )
                    return otp

            time.sleep(self.poll_interval)

        raise TimeoutError("等待 OTP 超时 ({}s)".format(timeout))

    def is_mailbox_used(self):
        # type: () -> Optional[bool]
        status = get_email_usage_status(
            token_db_path=self.token_db,
            client_id=self.client_id,
            email_address=self.email_address,
            tenant=self.tenant,
        )
        if status is None:
            return None
        return bool(status)

    def set_mailbox_used(self, is_used=True):
        # type: (bool) -> None
        rowcount = update_email_used_status(
            token_db_path=self.token_db,
            client_id=self.client_id,
            email_address=self.email_address,
            tenant=self.tenant,
            is_used=is_used,
        )
        if rowcount == 0:
            raise RuntimeError(
                "未找到对应邮箱记录: client_id={}, email={}, tenant={}".format(
                    self.client_id,
                    self.email_address,
                    self.tenant,
                )
            )
        logger.info("邮箱使用状态已更新: %s -> %s", self.email_address, is_used)
