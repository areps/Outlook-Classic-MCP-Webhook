from __future__ import annotations

import os
from dataclasses import dataclass
from pathlib import Path
from urllib.parse import urlsplit

from dotenv import load_dotenv

APP_DIRECTORY_NAME = "OutlookClassicMCPWebhook"


class ConfigError(ValueError):
    """Raised when webhook configuration is invalid."""


def default_data_dir() -> Path:
    local_app_data = os.environ.get("LOCALAPPDATA")
    base = Path(local_app_data) if local_app_data else Path.home() / "AppData" / "Local"
    return base / APP_DIRECTORY_NAME


def load_environment() -> Path | None:
    explicit = os.environ.get("OUTLOOK_WEBHOOK_CONFIG") or os.environ.get(
        "BRIDGE_CONFIG"
    )
    candidates = (
        [Path(explicit)]
        if explicit
        else [Path.cwd() / ".env", default_data_dir() / ".env"]
    )
    for candidate in candidates:
        if candidate.is_file():
            load_dotenv(candidate, override=False)
            return candidate
    return None


def _value(name: str, legacy_name: str | None = None) -> str | None:
    value = os.environ.get(name)
    if value is None and legacy_name:
        value = os.environ.get(legacy_name)
    return value


def _bool_env(name: str, default: bool, legacy_name: str | None = None) -> bool:
    raw = _value(name, legacy_name)
    if raw is None:
        return default
    value = raw.strip().lower()
    if value in {"1", "true", "yes", "on"}:
        return True
    if value in {"0", "false", "no", "off"}:
        return False
    raise ConfigError(f"{name} must be true or false, got {raw!r}")


def _float_env(
    name: str,
    default: float,
    minimum: float,
    legacy_name: str | None = None,
) -> float:
    raw = _value(name, legacy_name)
    if raw is None:
        return default
    try:
        value = float(raw)
    except ValueError as exc:
        raise ConfigError(f"{name} must be a number, got {raw!r}") from exc
    if value < minimum:
        raise ConfigError(f"{name} must be at least {minimum}")
    return value


def _int_env(
    name: str,
    default: int,
    minimum: int,
    legacy_name: str | None = None,
) -> int:
    return int(_float_env(name, float(default), float(minimum), legacy_name))


def _csv_env(name: str, legacy_name: str | None = None) -> tuple[str, ...]:
    raw = _value(name, legacy_name)
    if not raw:
        return ()
    return tuple(part.strip() for part in raw.split(",") if part.strip())


def _reminder_minutes() -> tuple[int, ...]:
    raw = (
        _value(
            "OUTLOOK_WEBHOOK_REMINDER_MINUTES",
            "BRIDGE_CALENDAR_REMINDER_MINUTES",
        )
        or "15,5"
    )
    values: set[int] = set()
    for part in raw.split(","):
        part = part.strip()
        if not part:
            continue
        try:
            minute = int(part)
        except ValueError as exc:
            raise ConfigError(
                "OUTLOOK_WEBHOOK_REMINDER_MINUTES must be comma-separated integers"
            ) from exc
        if minute < 0 or minute > 10080:
            raise ConfigError("Calendar reminder minutes must be between 0 and 10080")
        values.add(minute)
    return tuple(sorted(values, reverse=True))


@dataclass(frozen=True, slots=True)
class Settings:
    webhook_url: str
    data_dir: Path
    config_path: Path | None
    poll_seconds: float
    calendar_enabled: bool
    calendar_lookahead_hours: int
    reminder_minutes: tuple[int, ...]
    max_reminder_lateness_seconds: int
    calendar_paths: tuple[str, ...]
    include_archive_calendars: bool
    mail_enabled: bool
    mail_folders: tuple[str, ...]
    include_archive_mail: bool
    request_timeout_seconds: float
    log_level: str

    @property
    def database_path(self) -> Path:
        return self.data_dir / "bridge.sqlite3"

    @property
    def log_path(self) -> Path:
        return self.data_dir / "bridge.log"

    @property
    def webhook_origin(self) -> str:
        if not self.webhook_url:
            return "not configured"
        parsed = urlsplit(self.webhook_url)
        return f"{parsed.scheme}://{parsed.netloc}/..."

    @classmethod
    def from_env(cls, *, require_webhook: bool = True) -> "Settings":
        config_path = load_environment()
        webhook_url = (
            _value("OPENBOT_WEBHOOK_URL") or _value("OUTLOOK_WEBHOOK_URL") or ""
        ).strip()
        if require_webhook and not webhook_url:
            raise ConfigError(
                "OPENBOT_WEBHOOK_URL is required for watch and test-event modes"
            )
        if webhook_url:
            parsed = urlsplit(webhook_url)
            is_local_http = parsed.scheme == "http" and parsed.hostname in {
                "localhost",
                "127.0.0.1",
                "::1",
            }
            if parsed.scheme != "https" and not is_local_http:
                raise ConfigError("OPENBOT_WEBHOOK_URL must use HTTPS")
            if not parsed.netloc:
                raise ConfigError("OPENBOT_WEBHOOK_URL is not a valid URL")

        log_level = (
            (_value("OUTLOOK_WEBHOOK_LOG_LEVEL", "BRIDGE_LOG_LEVEL") or "INFO")
            .strip()
            .upper()
        )
        if log_level not in {"DEBUG", "INFO", "WARNING", "ERROR"}:
            raise ConfigError(
                "OUTLOOK_WEBHOOK_LOG_LEVEL must be DEBUG, INFO, WARNING, or ERROR"
            )

        return cls(
            webhook_url=webhook_url,
            data_dir=Path(
                _value("OUTLOOK_WEBHOOK_DATA_DIR", "BRIDGE_DATA_DIR")
                or str(default_data_dir())
            ).expanduser(),
            config_path=config_path,
            poll_seconds=_float_env(
                "OUTLOOK_WEBHOOK_POLL_SECONDS",
                30.0,
                5.0,
                "BRIDGE_POLL_SECONDS",
            ),
            calendar_enabled=_bool_env(
                "OUTLOOK_WEBHOOK_CALENDAR_ENABLED",
                True,
                "BRIDGE_CALENDAR_ENABLED",
            ),
            calendar_lookahead_hours=_int_env(
                "OUTLOOK_WEBHOOK_CALENDAR_LOOKAHEAD_HOURS",
                24,
                1,
                "BRIDGE_CALENDAR_LOOKAHEAD_HOURS",
            ),
            reminder_minutes=_reminder_minutes(),
            max_reminder_lateness_seconds=_int_env(
                "OUTLOOK_WEBHOOK_MAX_REMINDER_LATENESS_SECONDS",
                300,
                0,
                "BRIDGE_MAX_REMINDER_LATENESS_SECONDS",
            ),
            calendar_paths=_csv_env("OUTLOOK_WEBHOOK_CALENDAR_PATHS"),
            include_archive_calendars=_bool_env(
                "OUTLOOK_WEBHOOK_INCLUDE_ARCHIVE_CALENDARS",
                True,
            ),
            mail_enabled=_bool_env(
                "OUTLOOK_WEBHOOK_MAIL_ENABLED",
                True,
                "BRIDGE_MAIL_ENABLED",
            ),
            mail_folders=_csv_env("OUTLOOK_WEBHOOK_MAIL_FOLDERS"),
            include_archive_mail=_bool_env(
                "OUTLOOK_WEBHOOK_INCLUDE_ARCHIVE_MAIL",
                False,
            ),
            request_timeout_seconds=_float_env(
                "OUTLOOK_WEBHOOK_REQUEST_TIMEOUT_SECONDS",
                10.0,
                1.0,
                "BRIDGE_REQUEST_TIMEOUT_SECONDS",
            ),
            log_level=log_level,
        )
