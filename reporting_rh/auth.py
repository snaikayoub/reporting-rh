from __future__ import annotations

import base64
import hashlib
import hmac
import json
import os
from dataclasses import dataclass
from datetime import datetime
from datetime import timedelta

import streamlit as st

from reporting_rh.database import connect


PBKDF2_ITERS = 260_000
MAX_FAILED_LOGINS = 5
LOCKOUT_MINUTES = 10


def validate_password(password: str) -> list[str]:
    issues: list[str] = []
    if len(password) < 8:
        issues.append("Au moins 8 caracteres")
    if password.lower() == password or password.upper() == password:
        issues.append("Inclure majuscules et minuscules")
    if not any(ch.isdigit() for ch in password):
        issues.append("Inclure au moins un chiffre")
    if not any(not ch.isalnum() for ch in password):
        issues.append("Inclure au moins un caractere special")
    if password.strip().lower() in {"admin", "password", "12345678"}:
        issues.append("Mot de passe trop faible")
    return issues


def _get_lock_state(username: str) -> tuple[int, datetime | None]:
    with connect() as connection:
        row = connection.execute(
            "SELECT failed_attempts, locked_until FROM login_failures WHERE username = ?",
            (username.strip(),),
        ).fetchone()
    if row is None:
        return (0, None)
    failed = int(row["failed_attempts"] or 0)
    locked_until_s = row["locked_until"]
    locked_until = datetime.fromisoformat(locked_until_s) if locked_until_s else None
    return (failed, locked_until)


def _set_lock_state(username: str, failed_attempts: int, locked_until: datetime | None) -> None:
    now = datetime.now().isoformat(timespec="seconds")
    with connect() as connection:
        connection.execute(
            """
            INSERT INTO login_failures (username, failed_attempts, locked_until, updated_at)
            VALUES (?, ?, ?, ?)
            ON CONFLICT(username) DO UPDATE SET
                failed_attempts=excluded.failed_attempts,
                locked_until=excluded.locked_until,
                updated_at=excluded.updated_at
            """,
            (
                username.strip(),
                int(failed_attempts),
                locked_until.isoformat(timespec="seconds") if locked_until else None,
                now,
            ),
        )


def _clear_lock_state(username: str) -> None:
    with connect() as connection:
        connection.execute("DELETE FROM login_failures WHERE username = ?", (username.strip(),))


@dataclass(frozen=True)
class User:
    id: int
    username: str
    full_name: str
    role: str
    allowed_pages: list[str]
    locked_org_level: str | None
    locked_scope_value: str | None


def _b64(data: bytes) -> str:
    return base64.urlsafe_b64encode(data).decode("ascii").rstrip("=")


def _b64d(text: str) -> bytes:
    pad = "=" * (-len(text) % 4)
    return base64.urlsafe_b64decode((text + pad).encode("ascii"))


def hash_password(password: str) -> str:
    salt = os.urandom(16)
    dk = hashlib.pbkdf2_hmac("sha256", password.encode("utf-8"), salt, PBKDF2_ITERS)
    return f"pbkdf2_sha256${PBKDF2_ITERS}${_b64(salt)}${_b64(dk)}"


def verify_password(password: str, stored: str) -> bool:
    try:
        scheme, iters_s, salt_s, hash_s = stored.split("$", 3)
        if scheme != "pbkdf2_sha256":
            return False
        iters = int(iters_s)
        salt = _b64d(salt_s)
        expected = _b64d(hash_s)
        dk = hashlib.pbkdf2_hmac("sha256", password.encode("utf-8"), salt, iters)
        return hmac.compare_digest(dk, expected)
    except Exception:
        return False


def get_user_by_username(username: str) -> User | None:
    with connect() as connection:
        row = connection.execute(
            """
            SELECT id, username, full_name, role, allowed_pages, locked_org_level, locked_scope_value, is_active
            FROM users
            WHERE username = ?
            """,
            (username.strip(),),
        ).fetchone()
    if row is None:
        return None
    if int(row["is_active"]) != 1:
        return None
    try:
        pages = json.loads(row["allowed_pages"]) if row["allowed_pages"] else []
    except json.JSONDecodeError:
        pages = []
    return User(
        id=int(row["id"]),
        username=str(row["username"]),
        full_name=str(row["full_name"] or ""),
        role=str(row["role"]),
        allowed_pages=[str(p) for p in pages],
        locked_org_level=str(row["locked_org_level"]) if row["locked_org_level"] else None,
        locked_scope_value=str(row["locked_scope_value"]) if row["locked_scope_value"] else None,
    )


def users_exist() -> bool:
    with connect() as connection:
        row = connection.execute("SELECT 1 FROM users LIMIT 1").fetchone()
    return row is not None


def create_user(
    *,
    username: str,
    full_name: str,
    password: str,
    role: str,
    allowed_pages: list[str],
    locked_org_level: str | None,
    locked_scope_value: str | None,
    is_active: bool = True,
) -> None:
    issues = validate_password(password)
    if issues:
        raise ValueError("Mot de passe invalide: " + ", ".join(issues))
    now = datetime.now().isoformat(timespec="seconds")
    payload = json.dumps(allowed_pages, ensure_ascii=True)
    with connect() as connection:
        connection.execute(
            """
            INSERT INTO users (
                username, full_name, password_hash, role, allowed_pages,
                locked_org_level, locked_scope_value, is_active, created_at, updated_at
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                username.strip(),
                full_name.strip(),
                hash_password(password),
                role.strip(),
                payload,
                locked_org_level,
                locked_scope_value,
                1 if is_active else 0,
                now,
                now,
            ),
        )


def set_password(user_id: int, new_password: str) -> None:
    issues = validate_password(new_password)
    if issues:
        raise ValueError("Mot de passe invalide: " + ", ".join(issues))
    now = datetime.now().isoformat(timespec="seconds")
    with connect() as connection:
        connection.execute(
            "UPDATE users SET password_hash = ?, updated_at = ? WHERE id = ?",
            (hash_password(new_password), now, int(user_id)),
        )


def update_user_access(
    *,
    user_id: int,
    full_name: str,
    role: str,
    allowed_pages: list[str],
    locked_org_level: str | None,
    locked_scope_value: str | None,
    is_active: bool,
) -> None:
    now = datetime.now().isoformat(timespec="seconds")
    payload = json.dumps(allowed_pages, ensure_ascii=True)
    with connect() as connection:
        connection.execute(
            """
            UPDATE users
            SET full_name = ?, role = ?, allowed_pages = ?, locked_org_level = ?, locked_scope_value = ?,
                is_active = ?, updated_at = ?
            WHERE id = ?
            """,
            (
                full_name.strip(),
                role.strip(),
                payload,
                locked_org_level,
                locked_scope_value,
                1 if is_active else 0,
                now,
                int(user_id),
            ),
        )


def list_users() -> list[dict[str, object]]:
    with connect() as connection:
        rows = connection.execute(
            """
            SELECT id, username, full_name, role, allowed_pages, locked_org_level, locked_scope_value, is_active, updated_at
            FROM users
            ORDER BY username
            """
        ).fetchall()
    out: list[dict[str, object]] = []
    for row in rows:
        try:
            pages = json.loads(row["allowed_pages"]) if row["allowed_pages"] else []
        except json.JSONDecodeError:
            pages = []
        out.append(
            {
                "id": int(row["id"]),
                "username": str(row["username"]),
                "full_name": str(row["full_name"] or ""),
                "role": str(row["role"]),
                "allowed_pages": ", ".join([str(p) for p in pages]) if pages else "(tous)",
                "locked_org_level": row["locked_org_level"],
                "locked_scope_value": row["locked_scope_value"],
                "is_active": int(row["is_active"]),
                "updated_at": str(row["updated_at"]),
            }
        )
    return out


def delete_user(user_id: int) -> None:
    with connect() as connection:
        connection.execute("DELETE FROM users WHERE id = ?", (int(user_id),))


def count_active_admins() -> int:
    with connect() as connection:
        row = connection.execute(
            "SELECT COUNT(*) AS cnt FROM users WHERE role = 'admin' AND is_active = 1"
        ).fetchone()
    return int(row["cnt"]) if row else 0


def authenticate(username: str, password: str) -> User | None:
    failed, locked_until = _get_lock_state(username)
    if locked_until and datetime.now() < locked_until:
        return None

    with connect() as connection:
        row = connection.execute(
            """
            SELECT id, username, full_name, role, allowed_pages, locked_org_level, locked_scope_value, password_hash, is_active
            FROM users
            WHERE username = ?
            """,
            (username.strip(),),
        ).fetchone()
    if row is None or int(row["is_active"]) != 1:
        _set_lock_state(username, failed + 1, None)
        return None
    if not verify_password(password, str(row["password_hash"])):
        failed_next = failed + 1
        locked_next = None
        if failed_next >= MAX_FAILED_LOGINS:
            locked_next = datetime.now() + timedelta(minutes=LOCKOUT_MINUTES)
            failed_next = 0
        _set_lock_state(username, failed_next, locked_next)
        return None

    _clear_lock_state(username)
    try:
        pages = json.loads(row["allowed_pages"]) if row["allowed_pages"] else []
    except json.JSONDecodeError:
        pages = []
    return User(
        id=int(row["id"]),
        username=str(row["username"]),
        full_name=str(row["full_name"] or ""),
        role=str(row["role"]),
        allowed_pages=[str(p) for p in pages],
        locked_org_level=str(row["locked_org_level"]) if row["locked_org_level"] else None,
        locked_scope_value=str(row["locked_scope_value"]) if row["locked_scope_value"] else None,
    )


def get_current_user() -> User | None:
    payload = st.session_state.get("auth_user")
    if not payload:
        return None
    try:
        data = json.loads(payload)
        return User(
            id=int(data["id"]),
            username=str(data["username"]),
            full_name=str(data.get("full_name") or ""),
            role=str(data["role"]),
            allowed_pages=[str(p) for p in data.get("allowed_pages") or []],
            locked_org_level=data.get("locked_org_level"),
            locked_scope_value=data.get("locked_scope_value"),
        )
    except Exception:
        return None


def set_current_user(user: User) -> None:
    st.session_state["auth_user"] = json.dumps(
        {
            "id": user.id,
            "username": user.username,
            "full_name": user.full_name,
            "role": user.role,
            "allowed_pages": user.allowed_pages,
            "locked_org_level": user.locked_org_level,
            "locked_scope_value": user.locked_scope_value,
        },
        ensure_ascii=True,
    )


def logout() -> None:
    for key in ("auth_user",):
        if key in st.session_state:
            del st.session_state[key]
