from __future__ import annotations

import io
import msoffcrypto


class PasswordRequiredError(Exception):
    """Raised when an Office file is encrypted and no password was provided."""


class InvalidPasswordError(Exception):
    """Raised when the provided password cannot decrypt the Office file."""


def is_ole2(data: bytes) -> bool:
    return len(data) >= 4 and data[:4] == b"\xd0\xcf\x11\xe0"


def is_zip_ooxml(data: bytes) -> bool:
    return len(data) >= 4 and data[:4] == b"PK\x03\x04"


def is_encrypted_office_bytes(data: bytes) -> bool:
    """Return True if raw bytes represent an encrypted OLE2/OOXML Office file (in memory)."""
    if not is_ole2(data):
        return False
    buf = io.BytesIO(data)
    try:
        return bool(msoffcrypto.OfficeFile(buf).is_encrypted())
    except Exception:
        return False


def decrypt_office_bytes(data: bytes, password: str | None = None) -> tuple[bytes, bool]:
    """
    Decrypt an encrypted OLE2/OOXML Office file strictly in memory (io.BytesIO).
    Returns (decrypted_bytes, was_encrypted).
    Never writes decrypted bytes or passwords to disk.
    """
    if not is_ole2(data):
        return data, False

    buf = io.BytesIO(data)
    try:
        office_file = msoffcrypto.OfficeFile(buf)
        encrypted = office_file.is_encrypted()
    except Exception:
        # Plain legacy BIFF8 .xls or non-encrypted OLE2 container
        return data, False

    if not encrypted:
        return data, False

    if not password:
        raise PasswordRequiredError("암호가 설정된 파일입니다. 비밀번호를 입력해 주세요.")

    try:
        office_file.load_key(password=password)
        out = io.BytesIO()
        office_file.decrypt(out)
        return out.getvalue(), True
    except Exception as exc:
        raise InvalidPasswordError("파일 비밀번호가 올바르지 않습니다.") from exc
