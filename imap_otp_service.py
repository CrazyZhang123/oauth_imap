"""IMAP helpers for polling OpenAI verification emails."""

from __future__ import annotations

from dataclasses import dataclass
from datetime import datetime, timedelta, timezone
import email
from email.header import decode_header
from email.utils import getaddresses, parsedate_to_datetime
import html
import imaplib
import json
import re
import socket
import time
from typing import Any
from urllib.error import HTTPError, URLError
from urllib.parse import urlencode
from urllib.request import Request, urlopen

from core.base_mailbox import MailboxAccount


OPENAI_SENDERS = (
    "otp@tm1.openai.com",
    "noreply@tm.openai.com",
    "noreply@openai.com",
    "no-reply@openai.com",
)
OTP_PATTERN = re.compile(r"\b(\d{6})\b")
OPENAI_OTP_EMAIL_KINDS = ("chatgpt_code", "temporary_login_code")
MICROSOFT_TOKEN_URL = "https://login.microsoftonline.com/common/oauth2/v2.0/token"
MICROSOFT_IMAP_SCOPE = "https://outlook.office.com/.default offline_access"


@dataclass(frozen=True)
class OpenAIEmailSnapshot:
    email_id: str
    message_id: str
    sender: str
    recipient: str
    subject: str
    body_preview: str
    otp: str
    email_kind: str
    received_at: datetime | None

    def to_dict(self) -> dict[str, Any]:
        return {
            "email_id": self.email_id,
            "message_id": self.message_id,
            "from": self.sender,
            "to": self.recipient,
            "subject": self.subject,
            "body_preview": self.body_preview,
            "otp": self.otp,
            "email_kind": self.email_kind,
            "received_at": self.received_at.isoformat() if self.received_at is not None else "",
        }


class IMAPOTPService:
    """Small IMAP client focused on recent OpenAI verification mail."""

    def __init__(
        self,
        *,
        email_address: str,
        app_password: str,
        imap_host: str,
        imap_port: int = 993,
        recent_limit: int = 120,
        auth_method: str = "password",
        oauth_client_id: str = "",
        oauth_refresh_token: str = "",
        oauth_token_url: str = MICROSOFT_TOKEN_URL,
        oauth_scope: str = MICROSOFT_IMAP_SCOPE,
        request_timeout_seconds: int = 15,
    ) -> None:
        self.email_address = str(email_address or "").strip()
        self.app_password = str(app_password or "").strip()
        self.imap_host = str(imap_host or "").strip()
        self.imap_port = int(imap_port or 993)
        self.recent_limit = max(1, int(recent_limit))
        self.auth_method = str(auth_method or "password").strip().lower() or "password"
        self.oauth_client_id = str(oauth_client_id or "").strip()
        self.oauth_refresh_token = str(oauth_refresh_token or "").strip()
        self.oauth_token_url = str(oauth_token_url or MICROSOFT_TOKEN_URL).strip() or MICROSOFT_TOKEN_URL
        self.oauth_scope = str(oauth_scope or MICROSOFT_IMAP_SCOPE).strip() or MICROSOFT_IMAP_SCOPE
        self.request_timeout_seconds = max(5, int(request_timeout_seconds or 15))

    def _get_microsoft_access_token(self) -> str:
        if not self.oauth_client_id or not self.oauth_refresh_token:
            raise ValueError("Microsoft OAuth IMAP credentials are incomplete")
        payload = urlencode(
            {
                "client_id": self.oauth_client_id,
                "refresh_token": self.oauth_refresh_token,
                "grant_type": "refresh_token",
                "scope": self.oauth_scope,
            }
        ).encode("utf-8")
        request = Request(
            self.oauth_token_url,
            data=payload,
            headers={"content-type": "application/x-www-form-urlencoded"},
            method="POST",
        )
        try:
            with urlopen(request, timeout=self.request_timeout_seconds) as response:
                raw_body = response.read().decode("utf-8", errors="ignore")
        except HTTPError as exc:
            body = exc.read().decode("utf-8", errors="ignore")
            raise RuntimeError(f"Microsoft token request failed: HTTP {exc.code}: {body[:240]}") from exc
        except URLError as exc:
            raise RuntimeError(f"Microsoft token request failed: {exc}") from exc
        try:
            payload_data = json.loads(raw_body)
        except Exception as exc:
            raise RuntimeError("Microsoft token response is not valid JSON") from exc
        access_token = str(payload_data.get("access_token") or "").strip()
        if not access_token:
            raise RuntimeError(f"Microsoft token response missing access_token: {payload_data}")
        return access_token

    def _xoauth2_string(self, access_token: str) -> bytes:
        return f"user={self.email_address}\x01auth=Bearer {access_token}\x01\x01".encode("utf-8")

    def _connect(self) -> imaplib.IMAP4_SSL:
        socket.setdefaulttimeout(30)
        client = imaplib.IMAP4_SSL(self.imap_host, self.imap_port)
        if self.auth_method == "microsoft_oauth":
            access_token = self._get_microsoft_access_token()
            client.authenticate("XOAUTH2", lambda _unused: self._xoauth2_string(access_token))
        else:
            client.login(self.email_address, self.app_password)
        client.select("INBOX")
        return client

    def _safe_logout(self, client: imaplib.IMAP4_SSL | None) -> None:
        if client is None:
            return
        try:
            client.logout()
        except Exception:
            return

    def _decode_header(self, value: str) -> str:
        if not value:
            return ""
        result: list[str] = []
        for part, charset in decode_header(value):
            if isinstance(part, bytes):
                try:
                    result.append(part.decode(charset or "utf-8", errors="ignore"))
                except Exception:
                    result.append(part.decode("utf-8", errors="ignore"))
            else:
                result.append(str(part))
        return "".join(result)

    def _normalize_text(self, value: str) -> str:
        normalized = html.unescape(value or "")
        normalized = re.sub(r"<[^>]+>", " ", normalized)
        normalized = re.sub(r"\s+", " ", normalized)
        return normalized.strip()

    def _extract_body(self, message: email.message.Message) -> str:
        parts: list[str] = []
        if message.is_multipart():
            for part in message.walk():
                content_disposition = str(part.get("Content-Disposition") or "")
                if "attachment" in content_disposition.lower():
                    continue
                if part.get_content_type() not in {"text/plain", "text/html"}:
                    continue
                payload = part.get_payload(decode=True)
                if payload is None:
                    continue
                charset = part.get_content_charset() or "utf-8"
                try:
                    parts.append(payload.decode(charset, errors="ignore"))
                except Exception:
                    parts.append(payload.decode("utf-8", errors="ignore"))
        else:
            payload = message.get_payload(decode=True)
            if payload is not None:
                charset = message.get_content_charset() or "utf-8"
                try:
                    parts.append(payload.decode(charset, errors="ignore"))
                except Exception:
                    parts.append(payload.decode("utf-8", errors="ignore"))
        return "\n".join(part for part in parts if part)

    def _classify_email_kind(self, subject: str, body: str) -> str:
        normalized = f"{subject}\n{body}".lower()
        if ("temporary" in normalized and "login code" in normalized) or ("临时" in normalized and "登录代码" in normalized):
            return "temporary_login_code"
        if "chatgpt" in normalized and ("代码" in normalized or "code" in normalized):
            return "chatgpt_code"
        return "unknown"

    def _extract_otp(self, value: str, *, email_kind: str | None = None) -> str:
        normalized = self._normalize_text(value)
        if not normalized:
            return ""
        patterns: list[str] = []
        if email_kind == "temporary_login_code":
            patterns.extend(
                [
                    r"输入此临时验证码以继续[:： ]*([0-9]{6})",
                    r"临时(?: ChatGPT)? 登录代码[^0-9]{0,40}([0-9]{6})",
                    r"temporary(?: chatgpt)? login code[^0-9]{0,40}([0-9]{6})",
                ]
            )
        if email_kind == "chatgpt_code":
            patterns.extend(
                [
                    r"ChatGPT 代码为[:： ]*([0-9]{6})",
                    r"code for ChatGPT is[:： ]*([0-9]{6})",
                    r"代码为[:： ]*([0-9]{6})",
                ]
            )
        patterns.append(r"(?:验证码|代码|code)[^0-9]{0,20}([0-9]{6})")
        for pattern in patterns:
            match = re.search(pattern, normalized, flags=re.IGNORECASE)
            if match:
                return str(match.group(1) or "").strip()
        fallback = OTP_PATTERN.search(normalized)
        return str(fallback.group(1) or "").strip() if fallback else ""

    def _extract_datetime(self, message: email.message.Message) -> datetime | None:
        raw_value = str(message.get("Date") or "").strip()
        if not raw_value:
            return None
        try:
            parsed = parsedate_to_datetime(raw_value)
        except Exception:
            return None
        if parsed is None:
            return None
        if parsed.tzinfo is not None:
            parsed = parsed.astimezone(timezone.utc).replace(tzinfo=None)
        return parsed

    def _recipient_matches(self, message: email.message.Message, target_email: str) -> bool:
        target = str(target_email or "").strip().lower()
        if not target:
            return True
        for header_name in ("To", "Cc", "Bcc", "Delivered-To", "X-Original-To"):
            decoded_value = self._decode_header(str(message.get(header_name, "") or ""))
            if target in decoded_value.lower():
                return True
            try:
                addresses = getaddresses([decoded_value])
            except Exception:
                addresses = []
            for _name, address in addresses:
                if str(address or "").strip().lower() == target:
                    return True
        return False

    def _sender_matches(self, sender: str) -> bool:
        normalized = str(sender or "").strip().lower()
        if not normalized:
            return False
        if any(candidate in normalized for candidate in OPENAI_SENDERS):
            return True
        return "openai" in normalized

    def _coerce_not_before(self, not_before_timestamp: float | None) -> datetime | None:
        if not_before_timestamp is None:
            return None
        try:
            timestamp = float(not_before_timestamp)
        except (TypeError, ValueError):
            return None
        if timestamp <= 0:
            return None
        return datetime.fromtimestamp(timestamp, tz=timezone.utc).replace(tzinfo=None)

    def list_openai_messages(
        self,
        *,
        target_email: str,
        limit: int | None = None,
        max_age_minutes: int = 30,
        allowed_email_kinds: tuple[str, ...] | None = None,
        not_before_timestamp: float | None = None,
    ) -> list[OpenAIEmailSnapshot]:
        last_error: Exception | None = None
        for attempt in range(1, 3):
            client: imaplib.IMAP4_SSL | None = None
            try:
                client = self._connect()
                status, messages = client.uid("search", None, "ALL")
                if status != "OK" or not messages or not messages[0]:
                    return []
                all_uids = messages[0].split()
                recent_uids = list(reversed(all_uids[-max(1, int(limit or self.recent_limit)):]))
                cutoff = datetime.utcnow() - timedelta(minutes=max(1, int(max_age_minutes)))
                not_before = self._coerce_not_before(not_before_timestamp)
                if not_before is not None and not_before > cutoff:
                    cutoff = not_before
                collected: list[OpenAIEmailSnapshot] = []
                for email_uid in recent_uids:
                    status, msg_data = client.uid("fetch", email_uid, "(RFC822)")
                    if status != "OK":
                        continue
                    for response_part in msg_data:
                        if not isinstance(response_part, tuple):
                            continue
                        message = email.message_from_bytes(response_part[1])
                        sender = self._decode_header(str(message.get("From", "") or ""))
                        if not self._sender_matches(sender):
                            continue
                        if not self._recipient_matches(message, target_email):
                            continue
                        received_at = self._extract_datetime(message)
                        if received_at is None and not_before is not None:
                            continue
                        if received_at is not None and received_at < cutoff:
                            continue
                        subject = self._decode_header(str(message.get("Subject", "") or ""))
                        body = self._extract_body(message)
                        email_kind = self._classify_email_kind(subject, body)
                        if allowed_email_kinds and email_kind not in allowed_email_kinds:
                            continue
                        otp = self._extract_otp(subject, email_kind=email_kind) or self._extract_otp(body, email_kind=email_kind)
                        collected.append(
                            OpenAIEmailSnapshot(
                                email_id=email_uid.decode("utf-8", errors="ignore"),
                                message_id=self._decode_header(str(message.get("Message-ID", "") or "")),
                                sender=sender,
                                recipient=self._decode_header(str(message.get("To", "") or "")),
                                subject=subject,
                                body_preview=body[:500],
                                otp=otp,
                                email_kind=email_kind,
                                received_at=received_at,
                            )
                        )
                        break
                collected.sort(
                    key=lambda item: (
                        item.received_at.timestamp() if item.received_at is not None else float("-inf"),
                        int(item.email_id) if item.email_id.isdigit() else -1,
                    ),
                    reverse=True,
                )
                return collected
            except (imaplib.IMAP4.abort, OSError) as exc:
                last_error = exc
                if attempt >= 2:
                    raise
                time.sleep(float(attempt))
            finally:
                self._safe_logout(client)
        if last_error is not None:
            raise last_error
        return []

    def get_latest_openai_email(
        self,
        *,
        target_email: str,
        limit: int | None = None,
        max_age_minutes: int = 30,
        allowed_email_kinds: tuple[str, ...] | None = None,
        not_before_timestamp: float | None = None,
    ) -> OpenAIEmailSnapshot | None:
        messages = self.list_openai_messages(
            target_email=target_email,
            limit=limit,
            max_age_minutes=max_age_minutes,
            allowed_email_kinds=allowed_email_kinds,
            not_before_timestamp=not_before_timestamp,
        )
        return messages[0] if messages else None

    def test_connection(self) -> tuple[bool, str]:
        if not self.email_address:
            return False, "IMAP credentials are incomplete"
        if self.auth_method == "microsoft_oauth":
            if not self.oauth_client_id or not self.oauth_refresh_token:
                return False, "Microsoft OAuth IMAP credentials are incomplete"
        elif not self.app_password:
            return False, "IMAP credentials are incomplete"
        client: imaplib.IMAP4_SSL | None = None
        try:
            client = self._connect()
            status, messages = client.search(None, "ALL")
            total = len(messages[0].split()) if status == "OK" and messages and messages[0] else 0
            return True, f"connected, inbox has {total} messages"
        except imaplib.IMAP4.error as exc:
            return False, f"IMAP error: {exc}"
        except Exception as exc:
            return False, f"connection failed: {exc}"
        finally:
            self._safe_logout(client)


class IMAPOpenAIMailbox:
    """Mailbox adapter compatible with RegistrationEngine mailbox hooks."""

    def __init__(
        self,
        otp_service: IMAPOTPService,
        *,
        recent_limit: int = 120,
        poll_interval_seconds: float = 5.0,
        max_age_minutes: int = 30,
    ) -> None:
        self.otp_service = otp_service
        self.recent_limit = max(1, int(recent_limit))
        self.poll_interval_seconds = max(0.5, float(poll_interval_seconds))
        self.max_age_minutes = max(1, int(max_age_minutes))
        self.last_wait_diagnostics: dict[str, Any] = {}

    def get_current_ids(self, account: MailboxAccount) -> set[str]:
        messages = self.otp_service.list_openai_messages(
            target_email=account.email,
            limit=self.recent_limit,
            max_age_minutes=self.max_age_minutes,
            allowed_email_kinds=OPENAI_OTP_EMAIL_KINDS,
        )
        return {message.email_id for message in messages if message.email_id}

    def wait_for_code(
        self,
        account: MailboxAccount,
        keyword: str = "",
        timeout: int = 120,
        before_ids: set[str] | None = None,
        not_before_timestamp: float | None = None,
    ) -> str:
        baseline_ids = set(before_ids or set())
        started_at = time.time()
        first_seen_at: float | None = None
        matched_at: float | None = None
        poll_count = 0
        message_scan_count = 0
        lowered_keyword = str(keyword or "").strip().lower()
        self.last_wait_diagnostics = {
            "aborted": False,
            "abort_reason": "",
            "first_message_seen_at": None,
            "matched_message_at": None,
            "poll_count": 0,
            "message_scan_count": 0,
        }
        while time.time() - started_at < max(1, int(timeout)):
            poll_count += 1
            messages = self.otp_service.list_openai_messages(
                target_email=account.email,
                limit=self.recent_limit,
                max_age_minutes=self.max_age_minutes,
                allowed_email_kinds=OPENAI_OTP_EMAIL_KINDS,
                not_before_timestamp=not_before_timestamp,
            )
            message_scan_count += len(messages)
            for message in reversed(messages):
                if message.email_id in baseline_ids:
                    continue
                if first_seen_at is None:
                    first_seen_at = time.time()
                if lowered_keyword:
                    haystack = "\n".join((message.subject, message.sender, message.body_preview)).lower()
                    if lowered_keyword not in haystack:
                        continue
                if message.otp:
                    matched_at = time.time()
                    self.last_wait_diagnostics = {
                        "aborted": False,
                        "abort_reason": "",
                        "first_message_seen_at": first_seen_at,
                        "matched_message_at": matched_at,
                        "poll_count": poll_count,
                        "message_scan_count": message_scan_count,
                    }
                    return message.otp
            self.last_wait_diagnostics = {
                "aborted": False,
                "abort_reason": "",
                "first_message_seen_at": first_seen_at,
                "matched_message_at": matched_at,
                "poll_count": poll_count,
                "message_scan_count": message_scan_count,
            }
            time.sleep(self.poll_interval_seconds)
        return ""
