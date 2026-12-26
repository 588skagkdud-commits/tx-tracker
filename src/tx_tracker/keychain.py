from __future__ import annotations

import sys
import keyring
from keyring.backends.fail import Keyring as FailKeyring

SERVICE_NAME = "tx-tracker"
ACCOUNT_KEY = "bank_excel_password"


def get_keychain_label() -> str:
    if sys.platform == "win32":
        return "Windows 자격 증명 저장소"
    if sys.platform == "darwin":
        return "Mac 키체인"
    return "OS 비밀번호 저장소"


def is_keychain_available() -> bool:
    """Verify a real OS keyring backend (Windows Credential Manager / macOS Keychain) is active."""
    try:
        kr = keyring.get_keyring()
        if isinstance(kr, FailKeyring):
            return False
        name = type(kr).__module__ + "." + type(kr).__name__
        if "plaintext" in name.lower():
            return False
        return True
    except Exception:
        return False


def get_saved_password() -> str | None:
    """Load saved password from OS keyring; return None gracefully on denial/lock/error."""
    if not is_keychain_available():
        return None
    try:
        pw = keyring.get_password(SERVICE_NAME, ACCOUNT_KEY)
        return pw if pw else None
    except Exception:
        return None


def save_password(password: str) -> bool:
    """Store password in OS keyring. Never falls back to plaintext files."""
    if not password or not is_keychain_available():
        return False
    try:
        keyring.set_password(SERVICE_NAME, ACCOUNT_KEY, password)
        return True
    except Exception:
        return False
