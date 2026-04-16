#!/usr/bin/env python3
"""Batch login existing ChatGPT accounts with IMAP-backed OTP polling."""

from __future__ import annotations

import argparse
from dataclasses import dataclass
from datetime import datetime
import json
from pathlib import Path
import sys
from typing import Any, Callable


CURRENT_DIR = Path(__file__).resolve().parent
PROJECT_ROOT = CURRENT_DIR

if __package__ in {None, ""}:
    if str(PROJECT_ROOT) not in sys.path:
        sys.path.insert(0, str(PROJECT_ROOT))
    from config import (
        LoginConfig,
        MicrosoftIMAPAccount,
        load_login_config,
        parse_microsoft_imap_account,
    )
    from login_and_dump_tokens import execute_login
else:
    from .config import (
        LoginConfig,
        MicrosoftIMAPAccount,
        load_login_config,
        parse_microsoft_imap_account,
    )
    from .login_and_dump_tokens import execute_login


def _stream_log(message: str) -> None:
    print(message, file=sys.stderr, flush=True)


@dataclass(frozen=True)
class BatchAccountEntry:
    raw_input: str
    provider: str
    email: str
    alias: str
    password: str | None = None
    microsoft_account: str | None = None


def _timestamp() -> str:
    return datetime.now().strftime("%Y%m%dT%H%M%S")


def _split_account_line(value: str) -> list[str]:
    return [part.strip() for part in str(value or "").strip().rstrip("$").split("----")]


def _normalize_alias(email: str) -> str:
    return str(email or "").strip().split("@", 1)[0].strip().lower()


def resolve_account_file_path(account_file: str | Path, *, project_root: str | Path | None = None) -> Path:
    raw_path = Path(str(account_file or "").strip()).expanduser()
    if not str(raw_path):
        raise ValueError("account file path is empty")
    candidate_paths: list[Path] = []
    if raw_path.is_absolute():
        candidate_paths.append(raw_path.resolve())
    else:
        candidate_paths.append((CURRENT_DIR / raw_path).resolve())
        if project_root is not None:
            candidate_paths.append((Path(project_root).expanduser().resolve() / raw_path).resolve())
        candidate_paths.append((Path.cwd() / raw_path).resolve())
    unique_candidates: list[Path] = []
    seen: set[str] = set()
    for path in candidate_paths:
        key = str(path)
        if key in seen:
            continue
        seen.add(key)
        unique_candidates.append(path)
    for candidate in unique_candidates:
        if candidate.is_file():
            return candidate
    searched = ", ".join(str(path) for path in unique_candidates)
    raise FileNotFoundError(f"account file not found; searched: {searched}")


def _expand_email(identifier: str, *, login_domain: str) -> str:
    candidate = str(identifier or "").strip()
    if not candidate:
        raise ValueError("account identifier is empty")
    if "@" in candidate:
        return candidate
    resolved_domain = str(login_domain or "").strip().lower()
    if not resolved_domain:
        raise ValueError("login_domain is required for alias-only batch entries")
    return f"{candidate}@{resolved_domain}"


def parse_domain_batch_entry(
    raw_line: str,
    *,
    login_domain: str,
    default_password: str | None = None,
) -> BatchAccountEntry:
    parts = _split_account_line(raw_line)
    if not parts or not parts[0]:
        raise ValueError("domain batch line is empty")
    if len(parts) > 2:
        raise ValueError("domain batch line supports only 'alias', 'email', or 'email----password'")
    email = _expand_email(parts[0], login_domain=login_domain)
    password = str(parts[1] if len(parts) == 2 else (default_password or "")).strip() or None
    return BatchAccountEntry(
        raw_input=str(raw_line or "").strip(),
        provider="domain",
        email=email,
        alias=_normalize_alias(email),
        password=password,
    )


def parse_microsoft_batch_entry(
    raw_line: str,
    *,
    default_password: str | None = None,
) -> BatchAccountEntry:
    account = parse_microsoft_imap_account(raw_line)
    if account is None:
        raise ValueError("microsoft batch line is empty")
    return BatchAccountEntry(
        raw_input=str(raw_line or "").strip(),
        provider="microsoft",
        email=account.email,
        alias=_normalize_alias(account.email),
        password=str(default_password or "").strip() or None,
        microsoft_account=str(raw_line or "").strip(),
    )


def parse_batch_account_entry(
    raw_line: str,
    *,
    provider_mode: str,
    login_domain: str,
    default_password: str | None = None,
) -> BatchAccountEntry:
    normalized_mode = str(provider_mode or "auto").strip().lower() or "auto"
    if normalized_mode == "domain":
        return parse_domain_batch_entry(raw_line, login_domain=login_domain, default_password=default_password)
    if normalized_mode == "microsoft":
        return parse_microsoft_batch_entry(raw_line, default_password=default_password)
    parts = _split_account_line(raw_line)
    if len(parts) == 4:
        try:
            account = parse_microsoft_imap_account(raw_line)
        except Exception:
            account = None
        if account is not None:
            return BatchAccountEntry(
                raw_input=str(raw_line or "").strip(),
                provider="microsoft",
                email=account.email,
                alias=_normalize_alias(account.email),
                password=str(default_password or "").strip() or None,
                microsoft_account=str(raw_line or "").strip(),
            )
    return parse_domain_batch_entry(raw_line, login_domain=login_domain, default_password=default_password)


def load_batch_entries(
    account_file: str | Path,
    *,
    provider_mode: str,
    login_domain: str,
    default_password: str | None = None,
    project_root: str | Path | None = None,
) -> list[BatchAccountEntry]:
    account_path = resolve_account_file_path(account_file, project_root=project_root)
    entries: list[BatchAccountEntry] = []
    for line_number, raw_line in enumerate(account_path.read_text(encoding="utf-8").splitlines(), start=1):
        stripped = raw_line.strip()
        if not stripped or stripped.startswith("#"):
            continue
        try:
            entry = parse_batch_account_entry(
                stripped,
                provider_mode=provider_mode,
                login_domain=login_domain,
                default_password=default_password,
            )
        except Exception as exc:
            raise ValueError(f"invalid batch entry at line {line_number}: {exc}") from exc
        entries.append(entry)
    if not entries:
        raise ValueError("account file contains no usable entries")
    return entries


def _result_item_from_payload(payload: dict[str, Any], entry: BatchAccountEntry) -> dict[str, Any]:
    return {
        "provider": entry.provider,
        "raw_input": entry.raw_input,
        "email": str(payload.get("email") or entry.email),
        "alias": entry.alias,
        "success": bool(payload.get("success")),
        "stage": str(payload.get("stage") or ""),
        "account_id": str(payload.get("account_id") or ""),
        "access_token": str(payload.get("access_token") or ""),
        "refresh_token": str(payload.get("refresh_token") or ""),
        "id_token": str(payload.get("id_token") or ""),
        "session_token": str(payload.get("session_token") or ""),
        "error_message": str(payload.get("error_message") or ""),
        "output_file": str(payload.get("output_file") or ""),
        "imap_ok": bool(payload.get("imap_ok")),
        "imap_message": str(payload.get("imap_message") or ""),
    }


def _payload_logs_text(payload: dict[str, Any]) -> str:
    logs_tail = payload.get("logs_tail") or []
    if not isinstance(logs_tail, list):
        logs_tail = []
    lines = [str(item) for item in logs_tail if str(item or "").strip()]
    lines.append(str(payload.get("error_message") or ""))
    return "\n".join(lines).strip().lower()


def _should_retry_microsoft_with_default_password(
    payload: dict[str, Any],
    *,
    fallback_password: str | None = None,
) -> bool:
    if not fallback_password:
        return False
    if bool(payload.get("success")):
        return False
    haystack = _payload_logs_text(payload)
    if not haystack:
        return False
    indicators = (
        "invalid_username_or_password",
        "password verify status=401",
        "login failed. please try again or seek help",
    )
    return any(indicator in haystack for indicator in indicators)


def _write_batch_summary(summary: dict[str, Any], output_dir: Path) -> Path:
    output_dir.mkdir(parents=True, exist_ok=True)
    summary_path = output_dir / f"batch-summary-{_timestamp()}.json"
    summary_path.write_text(json.dumps(summary, ensure_ascii=False, indent=2), encoding="utf-8")
    return summary_path


def execute_batch_login(
    *,
    account_file: str | Path,
    provider_mode: str = "auto",
    login_domain: str | None = None,
    default_password: str | None = None,
    env_path: str | Path | None = None,
    proxy: str | None = None,
    output_dir: str | Path | None = None,
    test_imap_only: bool = False,
    stop_on_error: bool = False,
    execute_login_fn: Callable[..., dict[str, Any]] = execute_login,
) -> dict[str, Any]:
    config = load_login_config(env_path)
    effective_domain = str(login_domain or config.login_domain or config.imap_target_domain).strip().lower()
    resolved_output_dir = Path(output_dir).expanduser().resolve() if output_dir else config.output_dir
    resolved_default_password = str(default_password or "").strip() or None
    entries = load_batch_entries(
        account_file,
        provider_mode=provider_mode,
        login_domain=effective_domain,
        default_password=resolved_default_password,
        project_root=config.project_root,
    )
    account_path = resolve_account_file_path(account_file, project_root=config.project_root)
    _stream_log(
        f"[imap-batch] account_file={account_path} total={len(entries)} "
        f"provider_mode={str(provider_mode or 'auto').strip().lower() or 'auto'} "
        f"domain={effective_domain or '-'} "
        f"test_imap_only={bool(test_imap_only)}"
    )
    result_items: list[dict[str, Any]] = []
    for index, entry in enumerate(entries, start=1):
        _stream_log(
            f"[imap-batch] ({index}/{len(entries)}) provider={entry.provider} "
            f"email={entry.email} alias={entry.alias}"
        )
        try:
            if entry.provider == "microsoft":
                payload = execute_login_fn(
                    email=entry.email,
                    microsoft_account=entry.microsoft_account,
                    env_path=config.env_path,
                    proxy=proxy,
                    output_dir=resolved_output_dir,
                    test_imap_only=test_imap_only,
                )
                if (
                    not test_imap_only
                    and _should_retry_microsoft_with_default_password(
                        payload,
                        fallback_password=entry.password,
                    )
                ):
                    _stream_log(
                        f"[imap-batch] ({index}/{len(entries)}) microsoft password fallback "
                        f"retry for {entry.email}"
                    )
                    payload = execute_login_fn(
                        email=entry.email,
                        password=entry.password,
                        microsoft_account=entry.microsoft_account,
                        env_path=config.env_path,
                        proxy=proxy,
                        output_dir=resolved_output_dir,
                        test_imap_only=test_imap_only,
                    )
            else:
                payload = execute_login_fn(
                    email=entry.email,
                    password=entry.password,
                    env_path=config.env_path,
                    proxy=proxy,
                    output_dir=resolved_output_dir,
                    test_imap_only=test_imap_only,
                )
        except Exception as exc:
            payload = {
                "success": False,
                "stage": "unexpected_error",
                "email": entry.email,
                "account_id": "",
                "access_token": "",
                "refresh_token": "",
                "id_token": "",
                "session_token": "",
                "error_message": str(exc),
                "imap_ok": False,
                "imap_message": "",
                "output_file": "",
            }
        result_item = _result_item_from_payload(payload, entry)
        result_items.append(result_item)
        _stream_log(
            f"[imap-batch] ({index}/{len(entries)}) success={result_item['success']} "
            f"stage={result_item['stage']} email={result_item['email']}"
        )
        if stop_on_error and not result_item["success"]:
            _stream_log("[imap-batch] stop_on_error triggered; aborting remaining entries")
            break
    success_count = sum(1 for item in result_items if item["success"])
    failure_count = len(result_items) - success_count
    summary = {
        "success": failure_count == 0 and len(result_items) == len(entries),
        "stage": "completed" if failure_count == 0 and len(result_items) == len(entries) else "partial_failure",
        "provider_mode": str(provider_mode or "auto").strip().lower() or "auto",
        "account_file": str(account_path),
        "login_domain": effective_domain,
        "default_password_applied": bool(resolved_default_password),
        "test_imap_only": bool(test_imap_only),
        "stop_on_error": bool(stop_on_error),
        "total_requested": len(entries),
        "total_processed": len(result_items),
        "success_count": success_count,
        "failure_count": failure_count,
        "output_dir": str(resolved_output_dir),
        "results": result_items,
    }
    summary_path = _write_batch_summary(summary, resolved_output_dir)
    summary["summary_file"] = str(summary_path)
    _stream_log(
        f"[imap-batch] finished processed={summary['total_processed']} "
        f"success={success_count} failure={failure_count} summary={summary_path}"
    )
    summary_path.write_text(json.dumps(summary, ensure_ascii=False, indent=2), encoding="utf-8")
    return summary


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description="Batch login ChatGPT accounts with IMAP-backed OTP polling")
    parser.add_argument("--account-file", required=True, help="Path to the batch account list file")
    parser.add_argument(
        "--provider-mode",
        default="auto",
        choices=("auto", "domain", "microsoft"),
        help="How to interpret account lines",
    )
    parser.add_argument("--domain", default=None, help="Custom default domain for alias-only domain entries")
    parser.add_argument(
        "--default-password",
        default=None,
        help="Default ChatGPT password for domain entries and microsoft fallback retry",
    )
    parser.add_argument("--proxy", default=None, help="Optional proxy override")
    parser.add_argument("--env-file", default=None, help="Path to the local .env file")
    parser.add_argument("--output-dir", default=None, help="Directory for per-account JSON output and batch summary")
    parser.add_argument("--test-imap-only", action="store_true", help="Only test IMAP access and dump the latest mail snapshot")
    parser.add_argument("--stop-on-error", action="store_true", help="Stop the batch immediately after the first failure")
    return parser


def main() -> None:
    args = build_parser().parse_args()
    summary = execute_batch_login(
        account_file=args.account_file,
        provider_mode=str(args.provider_mode or "").strip() or "auto",
        login_domain=str(args.domain or "").strip() or None,
        default_password=str(args.default_password or "").strip() or None,
        env_path=args.env_file,
        proxy=str(args.proxy or "").strip() or None,
        output_dir=args.output_dir,
        test_imap_only=bool(args.test_imap_only),
        stop_on_error=bool(args.stop_on_error),
    )
    print(json.dumps(summary, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
