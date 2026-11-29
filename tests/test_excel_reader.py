from pathlib import Path

import pytest

from pdf_automation.excel_reader import read_employees


def test_read_sample_workbook():
    project_root = Path(__file__).resolve().parents[1]
    frame = read_employees(project_root / "samples" / "employees_sample.xlsx")
    assert len(frame) > 0
    assert {"employee_id", "base_salary", "attendance_days"} <= set(frame.columns)


def test_missing_workbook_has_clear_error(tmp_path: Path):
    with pytest.raises(FileNotFoundError, match="Input workbook not found"):
        read_employees(tmp_path / "missing.xlsx")


def test_corrupt_workbook_has_clear_error(tmp_path: Path):
    bad_file = tmp_path / "broken.xlsx"
    bad_file.write_bytes(b"not an Excel workbook")
    with pytest.raises(ValueError, match="Could not read Excel workbook"):
        read_employees(bad_file)
