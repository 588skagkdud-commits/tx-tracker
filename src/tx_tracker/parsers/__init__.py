from __future__ import annotations

import io
import warnings as py_warnings
import openpyxl
import xlrd

from ..models import ParsedFile
from .crypto import (
    InvalidPasswordError,
    PasswordRequiredError,
    decrypt_office_bytes,
    is_ole2,
    is_zip_ooxml,
)
from . import (
    banksalad_xlsx,
    hana_xlsx,
    kakaobank_xlsx,
    kb_bank,
    kbank_xlsx,
    nhbank_xlsx,
    nhsec_xlsx,
    shinhan_xls,
    tossbank_xlsx,
)

__all__ = [
    "SUPPORTED_INSTITUTIONS",
    "UnsupportedFormatError",
    "PasswordRequiredError",
    "InvalidPasswordError",
    "parse_financial_file",
]

SUPPORTED_INSTITUTIONS = [
    "KB국민은행",
    "신한은행",
    "카카오뱅크",
    "토스뱅크",
    "케이뱅크",
    "하나은행",
    "농협은행",
    "NH투자증권(나무)",
    "뱅크샐러드",
]


class UnsupportedFormatError(Exception):
    """Raised when a file does not match any supported institution parser."""


def parse_financial_file(raw_bytes: bytes, filename: str = "", password: str | None = None) -> ParsedFile:
    """
    Auto-detect container format (BIFF8 .xls vs encrypted/plain OOXML .xlsx),
    decrypt strictly in memory if needed, inspect sheets/headers, and dispatch
    to the matching institution parser.
    """
    decrypted_bytes, _was_encrypted = decrypt_office_bytes(raw_bytes, password=password)

    if is_ole2(decrypted_bytes):
        try:
            wb = xlrd.open_workbook(file_contents=decrypted_bytes)
        except Exception as exc:
            raise UnsupportedFormatError(f"구형 엑셀(.xls) 파일을 읽을 수 없습니다: {exc}") from exc
        if shinhan_xls.can_parse_xls(wb):
            return shinhan_xls.parse_shinhan_xls(decrypted_bytes, filename=filename)
        if kb_bank.can_parse_xls(wb):
            return kb_bank.parse_kb_xls(decrypted_bytes, filename=filename)
        raise UnsupportedFormatError(
            "아직 지원하지 않는 .xls 양식입니다. (현재 .xls 지원: KB국민은행, 신한은행)"
        )

    if is_zip_ooxml(decrypted_bytes):
        try:
            with py_warnings.catch_warnings():
                py_warnings.simplefilter("ignore")
                wb = openpyxl.load_workbook(io.BytesIO(decrypted_bytes), data_only=True)
        except Exception as exc:
            raise UnsupportedFormatError(f"엑셀(.xlsx) 파일을 읽을 수 없습니다: {exc}") from exc

        for mod, fn in (
            (banksalad_xlsx, banksalad_xlsx.parse_banksalad_xlsx),
            (kb_bank, kb_bank.parse_kb_xlsx),
            (kakaobank_xlsx, kakaobank_xlsx.parse_kakaobank_xlsx),
            (tossbank_xlsx, tossbank_xlsx.parse_tossbank_xlsx),
            (kbank_xlsx, kbank_xlsx.parse_kbank_xlsx),
            (hana_xlsx, hana_xlsx.parse_hana_xlsx),
            (nhbank_xlsx, nhbank_xlsx.parse_nhbank_xlsx),
            (nhsec_xlsx, nhsec_xlsx.parse_nhsec_xlsx),
        ):
            if mod.can_parse_xlsx(wb):
                return fn(decrypted_bytes, filename=filename)
        raise UnsupportedFormatError(
            "아직 지원하지 않는 .xlsx 양식입니다. (현재 지원: "
            + ", ".join(SUPPORTED_INSTITUTIONS)
            + ")"
        )

    raise UnsupportedFormatError("엑셀(.xls / .xlsx) 형식이 아니거나 손상된 파일입니다.")
