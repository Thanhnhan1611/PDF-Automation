"""Conservative cleanup for old web-job files; dry-run is the default."""
from __future__ import annotations

import argparse
import hashlib
import os
import re
import shutil
from datetime import datetime, timedelta
from pathlib import Path

from pdf_automation.config import DEFAULT_OUTPUT_DIR
from history_store import HistoryStore

OUTPUT_ROOT = Path(os.getenv("PAYROLL_OUTPUT_DIR", str(DEFAULT_OUTPUT_DIR))).expanduser().resolve()

JOB_ID_PATTERN = re.compile(r"^[a-f0-9]{32}$")


def find_expired_jobs(job_root: Path, retention_days: int = 30, now: datetime | None = None) -> list[Path]:
    if retention_days < 1:
        raise ValueError("retention_days must be at least 1.")
    job_root = Path(job_root)
    if not job_root.is_dir():
        return []
    current_time = now or datetime.now().astimezone()
    cutoff = current_time.timestamp() - timedelta(days=retention_days).total_seconds()
    expired = []
    for candidate in job_root.iterdir():
        if not candidate.is_dir() or not JOB_ID_PATTERN.fullmatch(candidate.name):
            continue
        try:
            if candidate.stat().st_mtime < cutoff:
                expired.append(candidate)
        except FileNotFoundError:
            continue
    return sorted(expired)


def cleanup_expired_jobs(
    job_root: Path,
    retention_days: int = 30,
    *,
    apply: bool = False,
    now: datetime | None = None,
) -> list[Path]:
    """List expired job folders; delete them only when apply=True."""
    expired = find_expired_jobs(job_root, retention_days, now)
    if apply:
        failed: list[Path] = []
        output_root = job_root.parent.resolve()
        database_path = output_root / "payroll_history.sqlite3"
        history = HistoryStore(database_path) if database_path.is_file() else None
        for path in expired:
            try:
                if history is not None:
                    job = history.get_job(path.name)
                    if job is not None:
                        canonical_dir = Path(job["output_dir"]).resolve()
                        expected_job_dir = path.resolve()
                        if canonical_dir.parent == expected_job_dir and canonical_dir.name == "published":
                            for filename in job["pdf_filenames"]:
                                if not filename.endswith(" (Web).pdf") or Path(filename).name != filename:
                                    continue
                                canonical_pdf = (canonical_dir / filename).resolve()
                                alias_pdf = (output_root / job["pay_month"] / filename).resolve()
                                if canonical_pdf.parent != canonical_dir or not canonical_pdf.is_file():
                                    continue
                                if alias_pdf.parent == (output_root / job["pay_month"]).resolve() and alias_pdf.is_file():
                                    canonical_hash = hashlib.sha256(canonical_pdf.read_bytes()).digest()
                                    alias_hash = hashlib.sha256(alias_pdf.read_bytes()).digest()
                                    if canonical_hash == alias_hash:
                                        alias_pdf.unlink()
                shutil.rmtree(path)
            except OSError:
                failed.append(path)
        return failed
    return expired


def main() -> int:
    parser = argparse.ArgumentParser(description="List or delete old PDF-Automation web job files.")
    parser.add_argument("--retention-days", type=int, default=30)
    parser.add_argument("--apply", action="store_true", help="Actually delete listed job folders.")
    args = parser.parse_args()
    job_root = OUTPUT_ROOT / "web_jobs"
    expired = cleanup_expired_jobs(
        job_root,
        args.retention_days,
        apply=args.apply,
    )
    if not expired:
        print("Không có thư mục job nào quá hạn.")
        return 0
    action = "Đã xóa" if args.apply else "Chế độ xem trước; chưa xóa"
    print(f"{action} {len(expired)} thư mục job:")
    for path in expired:
        print(f"- {path}")
    if not args.apply:
        print("Chạy lại với --apply để xác nhận xóa. Lịch sử SQLite vẫn được giữ.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
