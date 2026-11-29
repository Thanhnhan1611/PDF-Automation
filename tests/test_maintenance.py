from datetime import datetime, timedelta
from pathlib import Path

import pytest

from maintenance import cleanup_expired_jobs, find_expired_jobs
from history_store import HistoryStore


def test_cleanup_defaults_to_dry_run(tmp_path: Path):
    job_root = tmp_path / "web_jobs"
    old_job = job_root / ("a" * 32)
    old_job.mkdir(parents=True)
    (old_job / "salary_slips.zip").write_text("sample", encoding="utf-8")
    old_time = (datetime.now().astimezone() - timedelta(days=45)).timestamp()
    import os
    os.utime(old_job, (old_time, old_time))

    found = cleanup_expired_jobs(job_root, 30)
    assert found == [old_job]
    assert old_job.exists()


def test_cleanup_apply_removes_expired_job_folder(tmp_path: Path):
    job_root = tmp_path / "web_jobs"
    old_job = job_root / ("b" * 32)
    old_job.mkdir(parents=True)
    cleanup_expired_jobs(job_root, 30, apply=True,
                         now=datetime.now().astimezone() + timedelta(days=60))
    assert not old_job.exists()


def test_cleanup_requires_positive_retention(tmp_path: Path):
    with pytest.raises(ValueError, match="at least 1"):
        find_expired_jobs(tmp_path, 0)


def test_cleanup_apply_removes_expired_web_pdfs_but_keeps_history(tmp_path):
    output_root = tmp_path / "output"
    job_root = output_root / "web_jobs"
    job_id = "c" * 32
    old_job = job_root / job_id
    old_job.mkdir(parents=True)
    month_dir = output_root / "2026-10"
    month_dir.mkdir(parents=True)
    shared_pdf = month_dir / "E001 (Web).pdf"
    shared_pdf.write_bytes(b"pdf")
    canonical_dir = old_job / "published"
    canonical_dir.mkdir()
    canonical_pdf = canonical_dir / shared_pdf.name
    canonical_pdf.write_bytes(b"pdf")
    db = HistoryStore(output_root / "payroll_history.sqlite3")
    db.create_job(job_id=job_id, source_filename="sample.xlsx", pay_month="2026-10", output_dir=canonical_dir)
    db.update_success(job_id=job_id, employee_count=1, pdf_filenames=[canonical_pdf.name])
    old_time = (datetime.now().astimezone() - timedelta(days=45)).timestamp()
    import os
    os.utime(old_job, (old_time, old_time))

    failures = cleanup_expired_jobs(job_root, 30, apply=True)

    assert failures == []
    assert not old_job.exists()
    assert not shared_pdf.exists()
    assert not canonical_pdf.exists()
    assert db.get_job(job_id)["status"] == "success"


def test_cleanup_does_not_delete_alias_overwritten_by_newer_job(tmp_path):
    output_root = tmp_path / "output"
    job_root = output_root / "web_jobs"
    job_id = "d" * 32
    old_job = job_root / job_id
    canonical_dir = old_job / "published"
    canonical_dir.mkdir(parents=True)
    month_dir = output_root / "2026-10"
    month_dir.mkdir(parents=True)
    canonical_pdf = canonical_dir / "E001 (Web).pdf"
    canonical_pdf.write_bytes(b"old-job-pdf")
    shared_pdf = month_dir / canonical_pdf.name
    shared_pdf.write_bytes(b"newer-job-pdf")
    db = HistoryStore(output_root / "payroll_history.sqlite3")
    db.create_job(job_id=job_id, source_filename="old.xlsx", pay_month="2026-10", output_dir=canonical_dir)
    db.update_success(job_id=job_id, employee_count=1, pdf_filenames=[canonical_pdf.name])
    old_time = (datetime.now().astimezone() - timedelta(days=45)).timestamp()
    import os
    os.utime(old_job, (old_time, old_time))

    cleanup_expired_jobs(job_root, 30, apply=True)

    assert not old_job.exists()
    assert shared_pdf.read_bytes() == b"newer-job-pdf"
