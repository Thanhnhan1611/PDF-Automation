"""SQLite-backed history for the local PDF-Automation web app."""
from __future__ import annotations

import json
import sqlite3
import re
from contextlib import closing
from datetime import datetime
from pathlib import Path
from typing import Any

from pdf_automation.security import ROLES, hash_password, verify_password


def now_iso() -> str:
    return datetime.now().astimezone().isoformat(timespec="seconds")


class HistoryStore:
    def __init__(self, db_path: Path) -> None:
        self.db_path = Path(db_path)
        self.db_path.parent.mkdir(parents=True, exist_ok=True)
        self.initialize()

    def connect(self) -> sqlite3.Connection:
        conn = sqlite3.connect(self.db_path, timeout=10)
        conn.row_factory = sqlite3.Row
        conn.execute("PRAGMA foreign_keys = ON")
        return conn

    def initialize(self) -> None:
        with closing(self.connect()) as conn, conn:
            conn.execute("""
                CREATE TABLE IF NOT EXISTS payroll_jobs (
                    job_id TEXT PRIMARY KEY,
                    created_at TEXT NOT NULL,
                    finished_at TEXT,
                    source_filename TEXT NOT NULL,
                    pay_month TEXT NOT NULL,
                    employee_count INTEGER NOT NULL DEFAULT 0,
                    pdf_count INTEGER NOT NULL DEFAULT 0,
                    status TEXT NOT NULL,
                    error_message TEXT,
                    output_dir TEXT NOT NULL,
                    pdf_filenames_json TEXT NOT NULL DEFAULT '[]'
                )
            """)
            conn.execute("""
                CREATE TABLE IF NOT EXISTS payroll_events (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    job_id TEXT NOT NULL,
                    occurred_at TEXT NOT NULL,
                    event_type TEXT NOT NULL,
                    detail TEXT,
                    FOREIGN KEY(job_id) REFERENCES payroll_jobs(job_id) ON DELETE CASCADE
                )
            """)
            conn.execute("CREATE INDEX IF NOT EXISTS idx_payroll_jobs_created ON payroll_jobs(created_at DESC)")
            conn.execute("CREATE INDEX IF NOT EXISTS idx_payroll_events_job ON payroll_events(job_id, id DESC)")
            conn.execute("""CREATE TABLE IF NOT EXISTS users (
                user_id INTEGER PRIMARY KEY AUTOINCREMENT,
                username TEXT NOT NULL UNIQUE COLLATE NOCASE,
                password_salt TEXT NOT NULL,
                password_hash TEXT NOT NULL,
                role TEXT NOT NULL CHECK(role IN ('admin','hr','accountant','employee')),
                employee_id TEXT,
                is_active INTEGER NOT NULL DEFAULT 1,
                session_version INTEGER NOT NULL DEFAULT 0,
                created_at TEXT NOT NULL,
                updated_at TEXT NOT NULL
            )""")
            conn.execute("CREATE INDEX IF NOT EXISTS idx_users_role ON users(role)")
            user_columns = {row[1] for row in conn.execute("PRAGMA table_info(users)")}
            if "session_version" not in user_columns:
                conn.execute("ALTER TABLE users ADD COLUMN session_version INTEGER NOT NULL DEFAULT 0")
            conn.execute("""CREATE TABLE IF NOT EXISTS login_attempts (
                username TEXT PRIMARY KEY COLLATE NOCASE,
                failed_count INTEGER NOT NULL DEFAULT 0,
                locked_until TEXT,
                updated_at TEXT NOT NULL
            )""")
            conn.execute("""CREATE TABLE IF NOT EXISTS security_events (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                occurred_at TEXT NOT NULL,
                actor TEXT NOT NULL,
                event_type TEXT NOT NULL,
                target TEXT NOT NULL DEFAULT '',
                detail TEXT NOT NULL DEFAULT ''
            )""")
            conn.execute("CREATE INDEX IF NOT EXISTS idx_security_events_time ON security_events(occurred_at DESC)")
            conn.execute("""CREATE TABLE IF NOT EXISTS payroll_policies (
                policy_id TEXT NOT NULL,
                version INTEGER NOT NULL,
                name TEXT NOT NULL,
                effective_from TEXT NOT NULL,
                effective_to TEXT,
                config_json TEXT NOT NULL,
                status TEXT NOT NULL CHECK(status IN ('draft','illustrative','active','archived')),
                source_notes TEXT NOT NULL DEFAULT '',
                created_by TEXT NOT NULL DEFAULT 'system',
                created_at TEXT NOT NULL,
                PRIMARY KEY(policy_id, version)
            )""")
            # Migrations for databases created by earlier project versions.
            columns = {row[1] for row in conn.execute("PRAGMA table_info(payroll_jobs)")}
            for column, definition in (
                ("created_by", "TEXT"),
                ("policy_id", "TEXT"),
                ("policy_version", "INTEGER"),
                ("policy_snapshot", "TEXT"),
            ):
                if column not in columns:
                    conn.execute(f"ALTER TABLE payroll_jobs ADD COLUMN {column} {definition}")

    def create_job(self, *, job_id: str, source_filename: str, pay_month: str, output_dir: Path,
                   created_by: str | None = None, policy_id: str | None = None,
                   policy_version: int | None = None, policy_snapshot: dict[str, Any] | None = None) -> None:
        now = now_iso()
        with closing(self.connect()) as conn, conn:
            conn.execute("""
                INSERT INTO payroll_jobs
                (job_id, created_at, source_filename, pay_month, status, output_dir,
                 created_by, policy_id, policy_version, policy_snapshot)
                VALUES (?, ?, ?, ?, 'running', ?, ?, ?, ?, ?)
            """, (job_id, now, source_filename, pay_month, str(output_dir), created_by,
                  policy_id, policy_version,
                  json.dumps(policy_snapshot, ensure_ascii=False) if policy_snapshot else None))
            conn.execute("""
                INSERT INTO payroll_events (job_id, occurred_at, event_type, detail)
                VALUES (?, ?, 'processing_started', ?)
            """, (job_id, now, f"Bắt đầu xử lý file {source_filename}"))

    def update_success(self, *, job_id: str, employee_count: int, pdf_filenames: list[str]) -> None:
        now = now_iso()
        names_json = json.dumps(pdf_filenames, ensure_ascii=False)
        with closing(self.connect()) as conn, conn:
            conn.execute("""
                UPDATE payroll_jobs
                SET finished_at = ?, employee_count = ?, pdf_count = ?, status = 'success',
                    error_message = NULL, pdf_filenames_json = ?
                WHERE job_id = ?
            """, (now, employee_count, len(pdf_filenames), names_json, job_id))
            conn.execute("""
                INSERT INTO payroll_events (job_id, occurred_at, event_type, detail)
                VALUES (?, ?, 'processing_succeeded', ?)
            """, (job_id, now, f"Tạo thành công {len(pdf_filenames)} file PDF cho {employee_count} dòng nhân viên"))

    def update_failure(self, *, job_id: str, error_message: str) -> None:
        now = now_iso()
        with closing(self.connect()) as conn, conn:
            conn.execute("""
                UPDATE payroll_jobs SET finished_at = ?, status = 'failed', error_message = ?
                WHERE job_id = ?
            """, (now, error_message[:1500], job_id))
            conn.execute("""
                INSERT INTO payroll_events (job_id, occurred_at, event_type, detail)
                VALUES (?, ?, 'processing_failed', ?)
            """, (job_id, now, error_message[:1500]))

    def add_event(self, job_id: str, event_type: str, detail: str = "") -> None:
        with closing(self.connect()) as conn, conn:
            conn.execute("""
                INSERT INTO payroll_events (job_id, occurred_at, event_type, detail)
                VALUES (?, ?, ?, ?)
            """, (job_id, now_iso(), event_type, detail[:1000]))

    def create_user(self, username: str, password: str, role: str, employee_id: str | None = None) -> int:
        username = username.strip()
        if not re.fullmatch(r"[A-Za-z0-9_.-]{3,40}", username):
            raise ValueError("Tên đăng nhập phải có 3–40 ký tự: chữ, số, dấu chấm, gạch ngang hoặc gạch dưới.")
        if role not in ROLES:
            raise ValueError("Vai trò không hợp lệ.")
        if role == "employee":
            if not (employee_id or "").strip():
                raise ValueError("Tài khoản nhân viên phải gắn với mã nhân viên.")
            if not re.fullmatch(r"[A-Za-z0-9_-]{1,40}", employee_id.strip()):
                raise ValueError("Mã nhân viên chỉ được gồm chữ, số, dấu gạch ngang và gạch dưới.")
        if role != "employee":
            employee_id = None
        salt, digest = hash_password(password)
        now = now_iso()
        with closing(self.connect()) as conn, conn:
            if employee_id:
                duplicate = conn.execute(
                    "SELECT user_id FROM users WHERE employee_id = ? COLLATE NOCASE AND role = 'employee'",
                    (employee_id.strip(),),
                ).fetchone()
                if duplicate:
                    raise ValueError("Mã nhân viên đã được gắn với một tài khoản khác.")
            cursor = conn.execute("""INSERT INTO users
                (username, password_salt, password_hash, role, employee_id, created_at, updated_at)
                VALUES (?, ?, ?, ?, ?, ?, ?)""",
                (username, salt, digest, role, employee_id.strip() if employee_id else None, now, now))
            return int(cursor.lastrowid)

    def ensure_bootstrap_admin(self, username: str | None, password: str | None) -> None:
        if not username or not password:
            return
        with closing(self.connect()) as conn:
            exists = conn.execute("SELECT 1 FROM users WHERE role='admin' LIMIT 1").fetchone()
        if exists:
            return
        try:
            self.create_user(username, password, "admin")
        except sqlite3.IntegrityError:
            return

    def authenticate_user(self, username: str, password: str) -> dict[str, Any] | None:
        with closing(self.connect()) as conn:
            row = conn.execute("SELECT * FROM users WHERE username = ? COLLATE NOCASE", (username.strip(),)).fetchone()
        if row is None or not row["is_active"]:
            return None
        if not verify_password(password, row["password_salt"], row["password_hash"]):
            return None
        return {"user_id": row["user_id"], "username": row["username"], "role": row["role"],
                "employee_id": row["employee_id"], "is_active": bool(row["is_active"]),
                "session_version": row["session_version"]}

    def get_user(self, user_id: int) -> dict[str, Any] | None:
        with closing(self.connect()) as conn:
            row = conn.execute("SELECT user_id, username, role, employee_id, is_active, session_version, created_at FROM users WHERE user_id = ?", (user_id,)).fetchone()
        return dict(row) if row else None

    def login_is_locked(self, username: str) -> bool:
        with closing(self.connect()) as conn:
            row = conn.execute("SELECT locked_until FROM login_attempts WHERE username = ? COLLATE NOCASE",
                               (username.strip(),)).fetchone()
        if row is None or not row["locked_until"]:
            return False
        try:
            return datetime.fromisoformat(row["locked_until"]) > datetime.now().astimezone()
        except ValueError:
            return False

    def record_login_failure(self, username: str) -> None:
        from datetime import timedelta
        now = datetime.now().astimezone()
        now_text = now.isoformat(timespec="seconds")
        with closing(self.connect()) as conn, conn:
            row = conn.execute("SELECT failed_count, locked_until FROM login_attempts WHERE username = ? COLLATE NOCASE",
                               (username.strip(),)).fetchone()
            lock_expired = False
            if row and row["locked_until"]:
                try:
                    lock_expired = datetime.fromisoformat(row["locked_until"]) <= now
                except ValueError:
                    lock_expired = True
            if lock_expired:
                previous_count = 0
            else:
                previous_count = int(row["failed_count"]) if row else 0
            count = previous_count + 1
            locked_until = (now + timedelta(minutes=15)).isoformat(timespec="seconds") if count >= 5 else None
            conn.execute("""INSERT INTO login_attempts(username, failed_count, locked_until, updated_at)
                VALUES (?, ?, ?, ?) ON CONFLICT(username) DO UPDATE SET
                failed_count=excluded.failed_count, locked_until=excluded.locked_until,
                updated_at=excluded.updated_at""", (username.strip(), count, locked_until, now_text))

    def clear_login_failures(self, username: str) -> None:
        with closing(self.connect()) as conn, conn:
            conn.execute("DELETE FROM login_attempts WHERE username = ? COLLATE NOCASE", (username.strip(),))

    def add_security_event(self, actor: str, event_type: str, target: str = "", detail: str = "") -> None:
        with closing(self.connect()) as conn, conn:
            conn.execute("INSERT INTO security_events(occurred_at, actor, event_type, target, detail) VALUES (?, ?, ?, ?, ?)",
                         (now_iso(), actor[:100], event_type[:80], target[:120], detail[:1000]))

    def list_security_events(self, limit: int = 100) -> list[dict[str, Any]]:
        limit = max(1, min(int(limit), 500))
        with closing(self.connect()) as conn:
            rows = conn.execute("SELECT * FROM security_events ORDER BY id DESC LIMIT ?", (limit,)).fetchall()
        return [dict(row) for row in rows]

    def list_users(self) -> list[dict[str, Any]]:
        with closing(self.connect()) as conn:
            rows = conn.execute("SELECT user_id, username, role, employee_id, is_active, created_at FROM users ORDER BY username COLLATE NOCASE").fetchall()
        return [dict(row) for row in rows]

    def update_user(self, user_id: int, *, role: str, employee_id: str | None, is_active: bool,
                    new_password: str | None = None) -> None:
        if role not in ROLES:
            raise ValueError("Vai trò không hợp lệ.")
        if role == "employee":
            if not (employee_id or "").strip():
                raise ValueError("Tài khoản nhân viên phải gắn với mã nhân viên.")
            if not re.fullmatch(r"[A-Za-z0-9_-]{1,40}", employee_id.strip()):
                raise ValueError("Mã nhân viên chỉ được gồm chữ, số, dấu gạch ngang và gạch dưới.")
        now = now_iso()
        with closing(self.connect()) as conn, conn:
            existing = conn.execute("SELECT role, employee_id, is_active FROM users WHERE user_id=?", (user_id,)).fetchone()
            if existing is None:
                raise ValueError("Không tìm thấy tài khoản.")
            employee_value = employee_id.strip() if role == "employee" and employee_id else None
            if employee_value:
                duplicate = conn.execute(
                    "SELECT user_id FROM users WHERE employee_id = ? COLLATE NOCASE "
                    "AND role = 'employee' AND user_id != ?",
                    (employee_value, user_id),
                ).fetchone()
                if duplicate:
                    raise ValueError("Mã nhân viên đã được gắn với một tài khoản khác.")
            security_change = (existing["role"] != role or existing["employee_id"] != employee_value
                               or bool(existing["is_active"]) != bool(is_active) or bool(new_password))
            conn.execute("UPDATE users SET role=?, employee_id=?, is_active=?, updated_at=?, session_version=session_version+? WHERE user_id=?",
                         (role, employee_value, int(is_active), now, int(security_change), user_id))
            if new_password:
                salt, digest = hash_password(new_password)
                conn.execute("UPDATE users SET password_salt=?, password_hash=?, updated_at=? WHERE user_id=?",
                             (salt, digest, now, user_id))

    def list_jobs(self, limit: int = 100) -> list[dict[str, Any]]:
        """Return a bounded number of recent jobs."""
        limit = max(1, min(int(limit), 500))
        with closing(self.connect()) as conn, conn:
            rows = conn.execute(
                "SELECT * FROM payroll_jobs ORDER BY created_at DESC LIMIT ?", (limit,)
            ).fetchall()
        result = []
        for row in rows:
            item = dict(row)
            item["pdf_filenames"] = json.loads(item.pop("pdf_filenames_json", "[]") or "[]")
            item["policy_snapshot"] = json.loads(item["policy_snapshot"]) if item.get("policy_snapshot") else None
            result.append(item)
        return result

    def get_job(self, job_id: str) -> dict[str, Any] | None:
        with closing(self.connect()) as conn, conn:
            row = conn.execute("SELECT * FROM payroll_jobs WHERE job_id = ?", (job_id,)).fetchone()
            if row is None:
                return None
            item = dict(row)
            item["pdf_filenames"] = json.loads(item.pop("pdf_filenames_json", "[]") or "[]")
            item["policy_snapshot"] = json.loads(item["policy_snapshot"]) if item.get("policy_snapshot") else None
            events = conn.execute(
                "SELECT occurred_at, event_type, detail FROM payroll_events WHERE job_id = ? ORDER BY id DESC",
                (job_id,),
            ).fetchall()
        item["events"] = [dict(event) for event in events]
        return item
