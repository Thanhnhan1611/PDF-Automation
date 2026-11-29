from pathlib import Path

import pytest

from history_store import HistoryStore


def test_history_store_tracks_job_and_events(tmp_path: Path):
    store = HistoryStore(tmp_path / "history.sqlite3")
    job_id = "a" * 32
    store.create_job(
        job_id=job_id,
        source_filename="sample.xlsx",
        pay_month="2026-10",
        output_dir=tmp_path / job_id,
    )
    store.update_success(job_id=job_id, employee_count=2, pdf_filenames=["E001.pdf", "E002.pdf"])
    store.add_event(job_id, "download_zip", "downloaded")

    item = store.get_job(job_id)
    assert item is not None
    assert item["status"] == "success"
    assert item["employee_count"] == 2
    assert item["pdf_count"] == 2
    assert item["pdf_filenames"] == ["E001.pdf", "E002.pdf"]
    assert [event["event_type"] for event in item["events"]] == [
        "download_zip",
        "processing_succeeded",
        "processing_started",
    ]


def test_history_store_records_failure(tmp_path: Path):
    store = HistoryStore(tmp_path / "history.sqlite3")
    job_id = "b" * 32
    store.create_job(
        job_id=job_id,
        source_filename="broken.xlsx",
        pay_month="2026-10",
        output_dir=tmp_path / job_id,
    )
    store.update_failure(job_id=job_id, error_message="Workbook invalid")
    assert store.get_job(job_id)["status"] == "failed"


def test_list_jobs_limit_is_bounded(tmp_path: Path):
    store = HistoryStore(tmp_path / "history.sqlite3")
    assert store.list_jobs(10_000) == []
    assert store.list_jobs(-10) == []


def test_store_migrates_existing_payroll_jobs_table(tmp_path: Path):
    import sqlite3

    db_path = tmp_path / "legacy.sqlite3"
    connection = sqlite3.connect(db_path)
    connection.execute("""CREATE TABLE payroll_jobs (
        job_id TEXT PRIMARY KEY, created_at TEXT NOT NULL, finished_at TEXT,
        source_filename TEXT NOT NULL, pay_month TEXT NOT NULL,
        employee_count INTEGER NOT NULL DEFAULT 0, pdf_count INTEGER NOT NULL DEFAULT 0,
        status TEXT NOT NULL, error_message TEXT, output_dir TEXT NOT NULL,
        pdf_filenames_json TEXT NOT NULL DEFAULT '[]')""")
    connection.commit()
    connection.close()

    HistoryStore(db_path)
    connection = sqlite3.connect(db_path)
    columns = {row[1] for row in connection.execute("PRAGMA table_info(payroll_jobs)")}
    connection.close()
    assert {"created_by", "policy_id", "policy_version", "policy_snapshot"} <= columns


def test_bootstrap_admin_is_created_only_when_no_admin_exists(tmp_path: Path):
    store = HistoryStore(tmp_path / "bootstrap.sqlite3")
    store.ensure_bootstrap_admin("firstadmin", "Strong-Bootstrap-Password-2026!")
    assert store.authenticate_user("firstadmin", "Strong-Bootstrap-Password-2026!")["role"] == "admin"
    store.ensure_bootstrap_admin("secondadmin", "Another-Strong-Password-2026!")
    assert store.authenticate_user("secondadmin", "Another-Strong-Password-2026!") is None


def test_employee_id_cannot_be_assigned_to_multiple_accounts(tmp_path):
    store = HistoryStore(tmp_path / "users.sqlite3")
    store.create_user("employee01", "EmployeePassword123!", "employee", "E001")
    with pytest.raises(ValueError, match="Mã nhân viên đã được gắn"):
        store.create_user("employee02", "EmployeePassword123!", "employee", "e001")
    second_id = store.create_user("employee02", "EmployeePassword123!", "employee", "E002")
    with pytest.raises(ValueError, match="Mã nhân viên đã được gắn"):
        store.update_user(second_id, role="employee", employee_id="E001", is_active=True)
