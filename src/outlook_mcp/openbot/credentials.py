from __future__ import annotations

import os
from dataclasses import dataclass

import keyring
import keyring.errors

SERVICE_NAME = "outlook-classic-mcp-webhook"
ACCOUNT_NAME = "openbot-webhook"


class CredentialError(RuntimeError):
    """Raised when the OpenBot webhook secret cannot be read or stored."""


@dataclass(frozen=True, slots=True)
class Secret:
    value: str
    source: str


def read_secret(*, required: bool = True) -> Secret | None:
    environment_secret = os.environ.get("OPENBOT_WEBHOOK_SECRET", "").strip()
    if environment_secret:
        return Secret(environment_secret, "environment")

    try:
        stored_secret = keyring.get_password(SERVICE_NAME, ACCOUNT_NAME)
    except keyring.errors.KeyringError as exc:
        raise CredentialError(
            f"Could not read Windows Credential Manager: {exc}"
        ) from exc

    if stored_secret:
        return Secret(stored_secret, "Windows Credential Manager")
    if required:
        raise CredentialError(
            "OpenBot webhook secret is not configured. "
            "Run `outlook-mcp-openbot set-secret` first."
        )
    return None


def store_secret(secret: str) -> None:
    secret = secret.strip()
    if not secret.startswith("whsec_") or len(secret) < 16:
        raise CredentialError("The OpenBot secret should start with `whsec_`")
    try:
        keyring.set_password(SERVICE_NAME, ACCOUNT_NAME, secret)
    except keyring.errors.KeyringError as exc:
        raise CredentialError(
            f"Could not write Windows Credential Manager: {exc}"
        ) from exc


def delete_secret() -> bool:
    try:
        if keyring.get_password(SERVICE_NAME, ACCOUNT_NAME) is None:
            return False
        keyring.delete_password(SERVICE_NAME, ACCOUNT_NAME)
        return True
    except keyring.errors.KeyringError as exc:
        raise CredentialError(
            f"Could not update Windows Credential Manager: {exc}"
        ) from exc
