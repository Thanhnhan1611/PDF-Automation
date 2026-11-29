"""Versioned payroll-policy snapshots persisted in the application's SQLite database."""
from __future__ import annotations

import json
import sqlite3
from contextlib import closing
from datetime import datetime
from decimal import Decimal
from pathlib import Path
from typing import Any
from uuid import uuid4

from .config import PayrollConfig


def config_to_dict(config: PayrollConfig) -> dict[str, Any]:
    return {
        "social_insurance_rate": str(config.social_insurance_rate),
        "health_insurance_rate": str(config.health_insurance_rate),
        "unemployment_insurance_rate": str(config.unemployment_insurance_rate),
        "personal_deduction": str(config.personal_deduction),
        "dependent_deduction": str(config.dependent_deduction),
        "tax_brackets": [[str(upper), str(rate)] for upper, rate in config.tax_brackets],
    }


def config_from_dict(data: dict[str, Any]) -> PayrollConfig:
    return PayrollConfig(
        social_insurance_rate=Decimal(str(data["social_insurance_rate"])),
        health_insurance_rate=Decimal(str(data["health_insurance_rate"])),
        unemployment_insurance_rate=Decimal(str(data["unemployment_insurance_rate"])),
        personal_deduction=Decimal(str(data["personal_deduction"])),
        dependent_deduction=Decimal(str(data["dependent_deduction"])),
        tax_brackets=tuple((Decimal(str(row[0])), Decimal(str(row[1]))) for row in data["tax_brackets"]),
    )


class PayrollPolicyStore:
    def __init__(self, db_path: Path) -> None:
        self.db_path = Path(db_path)
        self.db_path.parent.mkdir(parents=True, exist_ok=True)
        self.initialize()

    def connect(self) -> sqlite3.Connection:
        conn = sqlite3.connect(self.db_path, timeout=10)
        conn.row_factory = sqlite3.Row
        return conn

    def initialize(self) -> None:
        with closing(self.connect()) as conn, conn:
            conn.execute("""CREATE TABLE IF NOT EXISTS payroll_policies (
                policy_id TEXT NOT NULL, version INTEGER NOT NULL, name TEXT NOT NULL,
                effective_from TEXT NOT NULL, effective_to TEXT, config_json TEXT NOT NULL,
                status TEXT NOT NULL CHECK(status IN ('draft','illustrative','active','archived')),
                source_notes TEXT NOT NULL DEFAULT '', created_by TEXT NOT NULL DEFAULT 'system',
                created_at TEXT NOT NULL, PRIMARY KEY(policy_id, version))""")
            row = conn.execute("SELECT 1 FROM payroll_policies WHERE policy_id='demo-policy' LIMIT 1").fetchone()
            if row is None:
                config_json = json.dumps(config_to_dict(PayrollConfig()), ensure_ascii=False)
                conn.execute("""INSERT INTO payroll_policies
                    (policy_id, version, name, effective_from, effective_to, config_json,
                     status, source_notes, created_by, created_at)
                    VALUES ('demo-policy', 1, 'Chính sách minh họa hiện tại', '2000-01', NULL,
                            ?, 'illustrative', ?, 'system', ?)""",
                    (config_json,
                     'Thông số kế thừa từ phiên bản gốc của đồ án; chưa xác minh pháp lý. Chỉ dùng dữ liệu giả lập.',
                     datetime.now().astimezone().isoformat(timespec='seconds')))

    def list_policies(self) -> list[dict[str, Any]]:
        with closing(self.connect()) as conn:
            rows = conn.execute("SELECT * FROM payroll_policies ORDER BY created_at DESC, version DESC").fetchall()
        result = []
        for row in rows:
            item = dict(row)
            item["config"] = json.loads(item.pop("config_json"))
            result.append(item)
        return result

    def create_policy(self, *, name: str, effective_from: str, effective_to: str | None,
                      config_data: dict[str, Any], source_notes: str, created_by: str,
                      activate: bool) -> dict[str, Any]:
        if not name.strip() or len(name) > 100:
            raise ValueError("Tên chính sách phải có từ 1 đến 100 ký tự.")
        for value in (effective_from, effective_to):
            if value and (len(value) != 7 or value[4] != "-" or not value[:4].isdigit()
                          or not value[5:].isdigit() or not 1 <= int(value[5:]) <= 12):
                raise ValueError("Ngày hiệu lực phải có định dạng YYYY-MM.")
        if effective_to and effective_to < effective_from:
            raise ValueError("Tháng kết thúc không được trước tháng bắt đầu.")
        if not source_notes.strip():
            raise ValueError("Cần ghi nguồn/căn cứ và ghi chú xác minh chính sách.")
        config = config_from_dict(config_data)
        normalized = config_to_dict(config)
        created_at = datetime.now().astimezone().isoformat(timespec='seconds')
        status = "active" if activate else "draft"
        with closing(self.connect()) as conn, conn:
            existing = conn.execute("""SELECT policy_id, MAX(version) AS max_version
                FROM payroll_policies WHERE name = ? COLLATE NOCASE GROUP BY policy_id""",
                (name.strip(),)).fetchone()
            policy_id = existing["policy_id"] if existing else uuid4().hex
            version = int(existing["max_version"] or 0) + 1 if existing else 1
            if activate:
                overlaps = conn.execute("""SELECT policy_id FROM payroll_policies
                    WHERE status='active' AND policy_id != ?
                    AND NOT (COALESCE(effective_to,'9999-12') < ? OR ? < effective_from)""",
                    (policy_id, effective_from, effective_to or "9999-12")).fetchone()
                if overlaps:
                    raise ValueError("Khoảng hiệu lực chồng lấn với một chính sách đang hoạt động.")
                conn.execute("UPDATE payroll_policies SET status='archived' WHERE policy_id=? AND status='active'", (policy_id,))
            conn.execute("""INSERT INTO payroll_policies
                (policy_id, version, name, effective_from, effective_to, config_json,
                 status, source_notes, created_by, created_at)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)""",
                (policy_id, version, name.strip(), effective_from, effective_to,
                 json.dumps(normalized, ensure_ascii=False), status, source_notes.strip(), created_by, created_at))
        return {"policy_id": policy_id, "version": version, "name": name.strip(), "status": status}

    def policy_for_month(self, pay_month: str) -> dict[str, Any]:
        with closing(self.connect()) as conn:
            row = conn.execute("""SELECT * FROM payroll_policies
                WHERE status IN ('active','archived') AND policy_id != 'demo-policy'
                  AND effective_from <= ? AND (effective_to IS NULL OR effective_to >= ?)
                ORDER BY CASE status WHEN 'active' THEN 0 ELSE 1 END,
                         effective_from DESC, version DESC, created_at DESC LIMIT 1""", (pay_month, pay_month)).fetchone()
            if row is None:
                row = conn.execute("SELECT * FROM payroll_policies WHERE policy_id='demo-policy' AND version=1").fetchone()
        if row is None:
            raise RuntimeError("Không có chính sách tính lương để áp dụng.")
        policy = dict(row)
        policy["config"] = json.loads(policy.pop("config_json"))
        policy["snapshot"] = {
            "policy_id": policy["policy_id"], "version": policy["version"],
            "name": policy["name"], "effective_from": policy["effective_from"],
            "effective_to": policy["effective_to"], "status": policy["status"],
            "source_notes": policy["source_notes"], "created_by": policy["created_by"],
            "created_at": policy["created_at"], "config": policy["config"],
        }
        policy["payroll_config"] = config_from_dict(policy["config"])
        return policy

