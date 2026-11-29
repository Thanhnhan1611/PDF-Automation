"""Password hashing and role-permission helpers for the local payroll app."""
from __future__ import annotations

import hashlib
import hmac
import secrets

PASSWORD_ITERATIONS = 310_000
ROLES = {"admin", "hr", "accountant", "employee"}
ROLE_LABELS = {
    "admin": "Quản trị viên",
    "hr": "Nhân sự",
    "accountant": "Kế toán",
    "employee": "Nhân viên",
}


def hash_password(password: str, salt: bytes | None = None) -> tuple[str, str]:
    if len(password) < 12:
        raise ValueError("Mật khẩu phải có ít nhất 12 ký tự.")
    if len(password) > 128:
        raise ValueError("Mật khẩu không được vượt quá 128 ký tự.")
    salt = salt or secrets.token_bytes(16)
    digest = hashlib.pbkdf2_hmac("sha256", password.encode("utf-8"), salt, PASSWORD_ITERATIONS)
    return salt.hex(), digest.hex()


def verify_password(password: str, salt_hex: str, password_hash: str) -> bool:
    if len(password) > 128:
        return False
    try:
        salt = bytes.fromhex(salt_hex)
    except ValueError:
        return False
    candidate = hashlib.pbkdf2_hmac("sha256", password.encode("utf-8"), salt, PASSWORD_ITERATIONS).hex()
    return hmac.compare_digest(candidate, password_hash)


def can_access_all_payroll(role: str) -> bool:
    return role in {"admin", "hr", "accountant"}


def can_generate_payroll(role: str) -> bool:
    return role in {"admin", "hr"}
