"""Configuration helpers for the ChatGPT IMAP login script."""

from __future__ import annotations

from dataclasses import dataclass
import os
from pathlib import Path


DEFAULT_SHARED_PASSWORD = "zxcvbnm12345"
DEFAULT_LOGIN_ALIASES = ("a01", "a02", "a03")
MICROSOFT_EMAIL_DOMAINS = ("hotmail.com", "outlook.com", "live.com", "msn.com")


def load_env_file(path: Path) -> None:
    if not path.is_file():
        return
    for raw_line in path.read_text(encoding="utf-8").splitlines():
        line = raw_line.strip()
        if not line or line.startswith("#"):
            continue
        if line.startswith("export "):
            line = line[7:]
        key, sep, value = line.partition("=")
        if not sep:
            continue
        cleaned_key = key.strip()
        cleaned_value = value.strip().strip('"').strip("'")
        if cleaned_key and cleaned_key not in os.environ:
            os.environ[cleaned_key] = cleaned_value


@dataclass(frozen=True)
class LoginTarget:
    email: str
    password: str
    alias: str


@dataclass(frozen=True)
class MicrosoftIMAPAccount:
    email: str
    mailbox_password: str
    client_id: str
    refresh_token: str


@dataclass(frozen=True)
class LoginConfig:
    env_path: Path
    project_root: Path
    login_domain: str
    login_password: str
    login_proxy: str | None
    imap_user: str
    imap_app_password: str
    imap_host: str
    imap_port: int
    imap_target_domain: str
    microsoft_imap_account: str
    output_dir: Path
    wait_otp_timeout_seconds: int
    add_phone_oauth_otp_timeout_seconds: int
    add_phone_oauth_max_attempts: int
    post_create_login_delay_seconds: int

    def resolve_email(self, *, alias: str | None = None, email: str | None = None) -> str:
        explicit_email = str(email or "").strip()
        if explicit_email:
            return explicit_email
        alias_text = str(alias or "").strip().lower()
        if not alias_text:
            alias_text = DEFAULT_LOGIN_ALIASES[0]
        if "@" in alias_text:
            return alias_text
        domain = str(self.login_domain or self.imap_target_domain or "").strip().lower()
        if not domain:
            raise ValueError("OPENAI_LOGIN_DOMAIN is required")
        return f"{alias_text}@{domain}"

    def resolve_password(
        self,
        password: str | None = None,
        *,
        email: str | None = None,
    ) -> str:
        resolved = str(password or "").strip()
        if resolved:
            return resolved
        resolved_email = str(email or "").strip()
        if is_microsoft_consumer_email(resolved_email):
            local_part = resolved_email.split("@", 1)[0].strip()
            if local_part:
                return local_part
        shared = str(self.login_password or "").strip()
        if shared:
            return shared
        return DEFAULT_SHARED_PASSWORD

    def resolve_target(self, *, alias: str | None = None, email: str | None = None, password: str | None = None) -> LoginTarget:
        resolved_email = self.resolve_email(alias=alias, email=email)
        local_part = resolved_email.split("@", 1)[0].strip().lower()
        return LoginTarget(
            email=resolved_email,
            password=self.resolve_password(password, email=resolved_email),
            alias=local_part or str(alias or "").strip().lower() or DEFAULT_LOGIN_ALIASES[0],
        )


def is_microsoft_consumer_email(email: str | None) -> bool:
    normalized = str(email or "").strip().lower()
    if "@" not in normalized:
        return False
    domain = normalized.rsplit("@", 1)[-1].strip()
    return domain in MICROSOFT_EMAIL_DOMAINS


def parse_microsoft_imap_account(value: str | None) -> MicrosoftIMAPAccount | None:
    raw = str(value or "").strip().rstrip("$")
    if not raw:
        return None
    parts = [part.strip() for part in raw.split("----")]
    if len(parts) != 4:
        raise ValueError(f"Microsoft IMAP account format requires 4 segments, got {len(parts)}")
    email, mailbox_password, client_id, refresh_token = parts
    if not email or "@" not in email:
        raise ValueError("Microsoft IMAP account email is invalid")
    if not client_id:
        raise ValueError("Microsoft IMAP account client_id is required")
    if not refresh_token:
        raise ValueError("Microsoft IMAP account refresh_token is required")
    return MicrosoftIMAPAccount(
        email=email,
        mailbox_password=mailbox_password,
        client_id=client_id,
        refresh_token=refresh_token,
    )


def _env_int(name: str, default: int) -> int:
    raw = str(os.getenv(name, str(default))).strip()
    try:
        value = int(raw)
    except ValueError:
        return default
    return value if value > 0 else default


def _resolve_path(value: str | None, *, default: Path, base_dir: Path) -> Path:
    raw = str(value or "").strip()
    candidate = Path(raw).expanduser() if raw else default
    if not candidate.is_absolute():
        candidate = (base_dir / candidate).resolve()
    else:
        candidate = candidate.resolve()
    return candidate


def load_login_config(env_path: str | Path | None = None) -> LoginConfig:
    script_dir = Path(__file__).resolve().parent
    resolved_env_path = Path(env_path).expanduser().resolve() if env_path else (script_dir / ".env").resolve()
    load_env_file(resolved_env_path)
    project_root = script_dir
    default_output_dir = script_dir / "output"
    output_dir = _resolve_path(
        os.getenv("OPENAI_OUTPUT_DIR"),
        default=default_output_dir,
        base_dir=project_root,
    )
    return LoginConfig(
        env_path=resolved_env_path,
        project_root=project_root,
        login_domain=str(os.getenv("OPENAI_LOGIN_DOMAIN", "crazyzhang.shop")).strip().lower() or "crazyzhang.shop",
        login_password=str(os.getenv("OPENAI_LOGIN_PASSWORD", DEFAULT_SHARED_PASSWORD)).strip() or DEFAULT_SHARED_PASSWORD,
        login_proxy=str(os.getenv("OPENAI_LOGIN_PROXY", "")).strip() or None,
        imap_user=str(os.getenv("OPENAI_IMAP_USER", "")).strip(),
        imap_app_password=str(os.getenv("OPENAI_IMAP_APP_PASSWORD", "")).strip(),
        imap_host=str(os.getenv("OPENAI_IMAP_HOST", "imap.qq.com")).strip() or "imap.qq.com",
        imap_port=_env_int("OPENAI_IMAP_PORT", 993),
        imap_target_domain=str(os.getenv("OPENAI_IMAP_TARGET_DOMAIN", "crazyzhang.shop")).strip().lower() or "crazyzhang.shop",
        microsoft_imap_account=str(os.getenv("OPENAI_MICROSOFT_IMAP_ACCOUNT", "")).strip(),
        output_dir=output_dir,
        wait_otp_timeout_seconds=_env_int("OPENAI_WAIT_OTP_TIMEOUT_SECONDS", 180),
        add_phone_oauth_otp_timeout_seconds=_env_int("OPENAI_ADD_PHONE_OAUTH_OTP_TIMEOUT_SECONDS", 90),
        add_phone_oauth_max_attempts=_env_int("OPENAI_ADD_PHONE_OAUTH_MAX_ATTEMPTS", 2),
        post_create_login_delay_seconds=_env_int("OPENAI_POST_CREATE_LOGIN_DELAY_SECONDS", 8),
    )
