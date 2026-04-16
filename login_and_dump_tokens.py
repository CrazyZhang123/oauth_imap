#!/usr/bin/env python3
"""Login existing ChatGPT accounts with IMAP-backed OTP polling."""

from __future__ import annotations

import argparse
from datetime import datetime
import json
import os
from pathlib import Path
import sys
from typing import Any


if __package__ in {None, ""}:
    CURRENT_DIR = Path(__file__).resolve().parent
    PROJECT_ROOT = CURRENT_DIR
    if str(PROJECT_ROOT) not in sys.path:
        sys.path.insert(0, str(PROJECT_ROOT))
    from config import (
        LoginConfig,
        LoginTarget,
        MicrosoftIMAPAccount,
        load_login_config,
        parse_microsoft_imap_account,
    )
    from imap_otp_service import IMAPOTPService, IMAPOpenAIMailbox
else:
    from .config import (
        LoginConfig,
        LoginTarget,
        MicrosoftIMAPAccount,
        load_login_config,
        parse_microsoft_imap_account,
    )
    from .imap_otp_service import IMAPOTPService, IMAPOpenAIMailbox

from core.base_mailbox import MailboxAccount
from platforms.chatgpt.register import RegistrationEngine


def _stream_log(message: str) -> None:
    print(message, file=sys.stderr, flush=True)


class FixedIMAPEmailService:
    """Provide a pre-existing email account to RegistrationEngine."""

    def __init__(self, target: LoginTarget, mailbox: IMAPOpenAIMailbox) -> None:
        self.target = target
        self.mailbox = mailbox
        self._account = MailboxAccount(
            email=target.email,
            account_id=target.email,
            extra={"provider": "imap", "alias": target.alias},
        )

    def create_email(self, config: dict[str, Any] | None = None) -> dict[str, Any]:
        del config
        self._account = MailboxAccount(
            email=self.target.email,
            account_id=self.target.email,
            extra={"provider": "imap", "alias": self.target.alias},
        )
        return {
            "email": self.target.email,
            "service_id": self.target.email,
            "token": self.target.email,
        }

    def get_verification_code(
        self,
        email: str | None = None,
        email_id: str | None = None,
        timeout: int = 120,
        pattern: str | None = None,
        otp_sent_at: float | None = None,
    ) -> str:
        del email, email_id, pattern
        return self.mailbox.wait_for_code(
            self._account,
            keyword="openai",
            timeout=timeout,
            not_before_timestamp=otp_sent_at,
        )


def _apply_engine_env(config: LoginConfig) -> None:
    os.environ["ZHUCE6_WAIT_OTP_TIMEOUT_SECONDS"] = str(config.wait_otp_timeout_seconds)
    os.environ["ZHUCE6_ADD_PHONE_OAUTH_OTP_TIMEOUT_SECONDS"] = str(config.add_phone_oauth_otp_timeout_seconds)
    os.environ["ZHUCE6_ADD_PHONE_OAUTH_MAX_ATTEMPTS"] = str(config.add_phone_oauth_max_attempts)
    os.environ["ZHUCE6_POST_CREATE_LOGIN_DELAY_SECONDS"] = str(config.post_create_login_delay_seconds)


def build_imap_mailbox(
    config: LoginConfig,
    *,
    microsoft_account: MicrosoftIMAPAccount | None = None,
) -> IMAPOpenAIMailbox:
    if microsoft_account is not None:
        otp_service = IMAPOTPService(
            email_address=microsoft_account.email,
            app_password="",
            imap_host="outlook.office365.com",
            imap_port=993,
            auth_method="microsoft_oauth",
            oauth_client_id=microsoft_account.client_id,
            oauth_refresh_token=microsoft_account.refresh_token,
        )
    else:
        otp_service = IMAPOTPService(
            email_address=config.imap_user,
            app_password=config.imap_app_password,
            imap_host=config.imap_host,
            imap_port=config.imap_port,
        )
    return IMAPOpenAIMailbox(otp_service)


def _payload_from_result(
    result: Any,
    *,
    target: LoginTarget,
    imap_ok: bool,
    imap_message: str,
    latest_email: dict[str, Any] | None,
) -> dict[str, Any]:
    raw = result.to_dict() if hasattr(result, "to_dict") else dict(result or {})
    metadata = raw.get("metadata") if isinstance(raw.get("metadata"), dict) else {}
    logs = raw.get("logs") if isinstance(raw.get("logs"), list) else []
    payload = {
        "success": bool(raw.get("success")),
        "stage": str(raw.get("stage") or ""),
        "email": str(raw.get("email") or target.email),
        "account_id": str(raw.get("account_id") or ""),
        "access_token": str(raw.get("access_token") or ""),
        "refresh_token": str(raw.get("refresh_token") or ""),
        "id_token": str(raw.get("id_token") or ""),
        "session_token": str(raw.get("session_token") or ""),
        "expired": str(metadata.get("expired") or ""),
        "last_refresh": str(metadata.get("last_refresh") or ""),
        "source": str(raw.get("source") or ""),
        "error_message": str(raw.get("error_message") or ""),
        "logs_tail": logs[-20:],
        "imap_ok": imap_ok,
        "imap_message": imap_message,
        "latest_openai_email": latest_email or {},
    }
    return payload


def write_result(payload: dict[str, Any], output_dir: Path, *, alias: str) -> Path:
    output_dir.mkdir(parents=True, exist_ok=True)
    timestamp = datetime.now().strftime("%Y%m%dT%H%M%S")
    filename = f"{alias}-{timestamp}.json"
    target_path = output_dir / filename
    target_path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    return target_path


def execute_login(
    *,
    alias: str | None = None,
    email: str | None = None,
    password: str | None = None,
    env_path: str | Path | None = None,
    proxy: str | None = None,
    output_dir: str | Path | None = None,
    test_imap_only: bool = False,
    microsoft_account: str | None = None,
    engine_cls: type[RegistrationEngine] = RegistrationEngine,
) -> dict[str, Any]:
    config = load_login_config(env_path)
    _apply_engine_env(config)
    microsoft_imap_account = parse_microsoft_imap_account(microsoft_account or config.microsoft_imap_account)
    resolved_email = str(email or "").strip() or (
        microsoft_imap_account.email if microsoft_imap_account is not None else ""
    )
    if (
        microsoft_imap_account is not None
        and resolved_email
        and resolved_email.strip().lower() != microsoft_imap_account.email.strip().lower()
    ):
        raise ValueError("Explicit --email does not match Microsoft IMAP account email")
    target = config.resolve_target(alias=alias, email=resolved_email or None, password=password)
    resolved_output_dir = Path(output_dir).expanduser().resolve() if output_dir else config.output_dir
    _stream_log(
        f"[imap-login] target={target.email} alias={target.alias} "
        f"proxy={'set' if (proxy or config.login_proxy) else 'none'} "
        f"imap_auth={'microsoft_oauth' if microsoft_imap_account is not None else 'password'} "
        f"wait_otp={config.wait_otp_timeout_seconds}s "
        f"oauth_wait_otp={config.add_phone_oauth_otp_timeout_seconds}s"
    )
    mailbox = build_imap_mailbox(config, microsoft_account=microsoft_imap_account)
    otp_service = getattr(mailbox, "otp_service", None)
    imap_host = str(getattr(otp_service, "imap_host", "") or config.imap_host).strip()
    imap_port = int(getattr(otp_service, "imap_port", 0) or config.imap_port)
    imap_receiver = str(getattr(otp_service, "email_address", "") or config.imap_user).strip()
    _stream_log(
        f"[imap-login] testing IMAP connectivity via "
        f"{imap_host}:{imap_port} "
        f"for receiver {imap_receiver}"
    )
    imap_ok, imap_message = mailbox.otp_service.test_connection()
    _stream_log(f"[imap-login] imap_ok={imap_ok} message={imap_message}")
    latest_email_snapshot = None
    if imap_ok:
        _stream_log(f"[imap-login] fetching latest OpenAI email snapshot for {target.email}")
        latest_email_snapshot = mailbox.otp_service.get_latest_openai_email(
            target_email=target.email,
            limit=120,
            max_age_minutes=60 * 24 * 30,
        )
    latest_email = latest_email_snapshot.to_dict() if latest_email_snapshot is not None else {}
    if latest_email_snapshot is not None:
        _stream_log(
            "[imap-login] latest_openai_email="
            f"{latest_email_snapshot.email_kind} "
            f"otp={latest_email_snapshot.otp or '-'} "
            f"received_at={latest_email_snapshot.received_at.isoformat() if latest_email_snapshot.received_at else '-'} "
            f"subject={latest_email_snapshot.subject}"
        )
    else:
        _stream_log("[imap-login] latest_openai_email=none")
    if not imap_ok:
        payload = {
            "success": False,
            "stage": "imap_connection",
            "email": target.email,
            "account_id": "",
            "access_token": "",
            "refresh_token": "",
            "id_token": "",
            "session_token": "",
            "expired": "",
            "last_refresh": "",
            "source": "imap_oauth_login",
            "error_message": imap_message,
            "logs_tail": [],
            "imap_ok": False,
            "imap_message": imap_message,
            "latest_openai_email": latest_email,
        }
        payload["output_file"] = str(write_result(payload, resolved_output_dir, alias=target.alias))
        _stream_log(f"[imap-login] wrote result to {payload['output_file']}")
        return payload
    if test_imap_only:
        payload = {
            "success": True,
            "stage": "imap_tested",
            "email": target.email,
            "account_id": "",
            "access_token": "",
            "refresh_token": "",
            "id_token": "",
            "session_token": "",
            "expired": "",
            "last_refresh": "",
            "source": "imap_oauth_login",
            "error_message": "",
            "logs_tail": [],
            "imap_ok": True,
            "imap_message": imap_message,
            "latest_openai_email": latest_email,
        }
        payload["output_file"] = str(write_result(payload, resolved_output_dir, alias=target.alias))
        _stream_log(f"[imap-login] wrote result to {payload['output_file']}")
        return payload
    service = FixedIMAPEmailService(target, mailbox)
    engine = engine_cls(
        email_service=service,
        proxy_url=str(proxy or config.login_proxy or "").strip() or None,
        callback_logger=_stream_log,
    )
    engine.email = target.email
    engine.password = target.password
    try:
        payload = _payload_from_result(
            engine.run(),
            target=target,
            imap_ok=imap_ok,
            imap_message=imap_message,
            latest_email=latest_email,
        )
    except Exception as exc:
        _stream_log(f"[imap-login] unexpected_error={exc}")
        payload = {
            "success": False,
            "stage": "unexpected_error",
            "email": target.email,
            "account_id": "",
            "access_token": "",
            "refresh_token": "",
            "id_token": "",
            "session_token": "",
            "expired": "",
            "last_refresh": "",
            "source": "imap_oauth_login",
            "error_message": str(exc),
            "logs_tail": [],
            "imap_ok": imap_ok,
            "imap_message": imap_message,
            "latest_openai_email": latest_email,
        }
    payload["output_file"] = str(write_result(payload, resolved_output_dir, alias=target.alias))
    _stream_log(
        f"[imap-login] finished success={payload['success']} "
        f"stage={payload['stage']} output={payload['output_file']}"
    )
    return payload


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description="Login ChatGPT account with IMAP-backed OTP polling")
    parser.add_argument("--alias", default="a01", help="Email alias under OPENAI_LOGIN_DOMAIN")
    parser.add_argument("--email", default=None, help="Explicit email address")
    parser.add_argument("--password", default=None, help="Explicit password override")
    parser.add_argument(
        "--microsoft-account",
        default=None,
        help="Microsoft IMAP account line: email----mailbox_password----client_id----refresh_token",
    )
    parser.add_argument("--proxy", default=None, help="Optional proxy override")
    parser.add_argument("--env-file", default=None, help="Path to the local .env file")
    parser.add_argument("--output-dir", default=None, help="Directory for JSON output")
    parser.add_argument("--test-imap-only", action="store_true", help="Only test IMAP access and dump the latest mail snapshot")
    return parser


def main() -> None:
    args = build_parser().parse_args()
    payload = execute_login(
        alias=str(args.alias or "").strip() or None,
        email=str(args.email or "").strip() or None,
        password=str(args.password or "").strip() or None,
        microsoft_account=str(args.microsoft_account or "").strip() or None,
        env_path=args.env_file,
        proxy=str(args.proxy or "").strip() or None,
        output_dir=args.output_dir,
        test_imap_only=bool(args.test_imap_only),
    )
    print(json.dumps(payload, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
