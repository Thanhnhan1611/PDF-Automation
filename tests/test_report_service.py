from decimal import Decimal

import pandas as pd
import pytest

from pdf_automation.report_service import employee_from_row, validate_pay_month


def test_employee_from_row_uses_decimal_string_conversion():
    row = pd.Series({
        "employee_id": "E001",
        "full_name": " Nguyễn Văn A ",
        "department": " IT ",
        "position": "Intern",
        "base_salary": 12_000_000.1,
        "attendance_days": 22.0,
        "standard_days": 22.0,
        "bonus": 0.0,
        "allowance": 0.0,
        "penalty": 0.0,
        "dependents": Decimal("0"),
    })
    employee = employee_from_row(row)
    assert employee.full_name == "Nguyễn Văn A"
    assert employee.base_salary == Decimal("12000000.1")
    assert employee.attendance_days == Decimal("22.0")


@pytest.mark.parametrize("value", ["2026-1", "2026-13", "26-10", "", "2026/10"])
def test_invalid_pay_month_rejected(value):
    with pytest.raises(ValueError, match="YYYY-MM"):
        validate_pay_month(value)


def test_valid_pay_month_preserved():
    assert validate_pay_month("2026-10") == "2026-10"


def test_process_payroll_validates_all_rows_before_generating(tmp_path, monkeypatch):
    from pdf_automation import report_service
    data = pd.DataFrame([{
        "employee_id": "E001",
        "full_name": "A",
        "department": "IT",
        "position": "Intern",
        "base_salary": 1000,
        "attendance_days": 22,
        "standard_days": 22,
        "bonus": 0,
        "allowance": 0,
        "penalty": 0,
    }, {
        "employee_id": "E002",
        "full_name": "",
        "department": "IT",
        "position": "Intern",
        "base_salary": 1000,
        "attendance_days": 22,
        "standard_days": 22,
        "bonus": 0,
        "allowance": 0,
        "penalty": 0,
    }])
    generated = []
    monkeypatch.setattr(report_service, "generate_pdf",
                        lambda *args, **kwargs: generated.append(args))
    with pytest.raises(ValueError, match="full_name"):
        report_service.process_payroll(data, "2026-10", tmp_path)
    assert generated == []
    assert list(tmp_path.iterdir()) == []


def test_pdf_failure_does_not_publish_partial_batch(tmp_path, monkeypatch):
    from pathlib import Path
    from pdf_automation import report_service

    data = pd.DataFrame([
        {
            "employee_id": employee_id,
            "full_name": f"Employee {employee_id}",
            "department": "IT",
            "position": "Intern",
            "base_salary": 1000,
            "attendance_days": 22,
            "standard_days": 22,
            "bonus": 0,
            "allowance": 0,
            "penalty": 0,
        }
        for employee_id in ("E001", "E002")
    ])
    calls = {"count": 0}

    def fake_generate_pdf(result, pay_month, output_dir):
        calls["count"] += 1
        path = Path(output_dir) / f"{result.employee.employee_id}.pdf"
        if calls["count"] == 2:
            raise RuntimeError("simulated PDF failure")
        path.write_bytes(b"%PDF-fake")
        return path

    monkeypatch.setattr(report_service, "generate_pdf", fake_generate_pdf)
    with pytest.raises(RuntimeError, match="simulated PDF failure"):
        report_service.process_payroll(data, "2026-10", tmp_path)
    assert not (tmp_path / "E001.pdf").exists()
    assert not (tmp_path / "E002.pdf").exists()
    assert list(tmp_path.iterdir()) == []


def _payroll_frame(*employee_ids):
    return pd.DataFrame([
        {
            "employee_id": employee_id,
            "full_name": f"Employee {employee_id}",
            "department": "IT",
            "position": "Intern",
            "base_salary": 1000,
            "attendance_days": 22,
            "standard_days": 22,
            "bonus": 0,
            "allowance": 0,
            "penalty": 0,
        }
        for employee_id in employee_ids
    ])


def _fake_pdf_generator(result, pay_month, output_dir):
    from pathlib import Path

    path = Path(output_dir) / f"{result.employee.employee_id}.pdf"
    path.write_bytes(f"{pay_month}:{result.employee.employee_id}".encode())
    return path


def test_payroll_outputs_are_separated_by_month(tmp_path, monkeypatch):
    from pdf_automation import report_service

    monkeypatch.setattr(report_service, "generate_pdf", _fake_pdf_generator)
    october = report_service.process_payroll(_payroll_frame("E001"), "2026-10", tmp_path)
    november = report_service.process_payroll(_payroll_frame("E001"), "2026-11", tmp_path)

    assert october == [tmp_path / "2026-10" / "E001.pdf"]
    assert november == [tmp_path / "2026-11" / "E001.pdf"]
    assert october[0].read_bytes() == b"2026-10:E001"
    assert november[0].read_bytes() == b"2026-11:E001"


def test_failed_batch_keeps_previous_month_folder_unchanged(tmp_path, monkeypatch):
    from pdf_automation import report_service

    monkeypatch.setattr(report_service, "generate_pdf", _fake_pdf_generator)
    old_paths = report_service.process_payroll(_payroll_frame("E001", "E002"), "2026-10", tmp_path)
    old_contents = {path.name: path.read_bytes() for path in old_paths}
    calls = {"count": 0}

    def fail_on_second_pdf(result, pay_month, output_dir):
        calls["count"] += 1
        if calls["count"] == 2:
            raise RuntimeError("simulated PDF failure")
        return _fake_pdf_generator(result, pay_month, output_dir)

    monkeypatch.setattr(report_service, "generate_pdf", fail_on_second_pdf)
    with pytest.raises(RuntimeError, match="simulated PDF failure"):
        report_service.process_payroll(_payroll_frame("E001", "E002"), "2026-10", tmp_path, force=True)

    assert {path.name: path.read_bytes() for path in old_paths} == old_contents
    assert sorted(path.name for path in (tmp_path / "2026-10").iterdir()) == ["E001.pdf", "E002.pdf"]
    assert not list(tmp_path.glob(".payroll_staging_*"))


def test_publish_failure_restores_previous_month_folder(tmp_path, monkeypatch):
    from pdf_automation import report_service

    monkeypatch.setattr(report_service, "generate_pdf", _fake_pdf_generator)
    old_paths = report_service.process_payroll(_payroll_frame("E001"), "2026-10", tmp_path)
    old_contents = old_paths[0].read_bytes()
    original_replace = report_service.os.replace
    calls = {"count": 0}

    def fail_when_publishing_staging(source, target):
        calls["count"] += 1
        if calls["count"] == 2:
            raise OSError("simulated publish failure")
        return original_replace(source, target)

    monkeypatch.setattr(report_service.os, "replace", fail_when_publishing_staging)
    with pytest.raises(OSError, match="simulated publish failure"):
        report_service.process_payroll(_payroll_frame("E001"), "2026-10", tmp_path, force=True)

    assert old_paths[0].read_bytes() == old_contents
    assert not list(tmp_path.glob(".payroll_backup_*"))


def test_successful_rerun_replaces_only_that_month_batch(tmp_path, monkeypatch):
    from pdf_automation import report_service

    monkeypatch.setattr(report_service, "generate_pdf", _fake_pdf_generator)
    report_service.process_payroll(_payroll_frame("E001", "E002"), "2026-10", tmp_path)
    report_service.process_payroll(_payroll_frame("E001"), "2026-10", tmp_path, force=True)

    month_files = sorted(path.name for path in (tmp_path / "2026-10").iterdir())
    assert month_files == ["E001.pdf"]


def test_existing_month_is_not_overwritten_without_force(tmp_path, monkeypatch):
    from pdf_automation import report_service

    monkeypatch.setattr(report_service, "generate_pdf", _fake_pdf_generator)
    old = report_service.process_payroll(_payroll_frame("E001", "E002"), "2026-10", tmp_path)
    old_contents = {path.name: path.read_bytes() for path in old}
    with pytest.raises(FileExistsError, match="đã có dữ liệu"):
        report_service.process_payroll(_payroll_frame("E004"), "2026-10", tmp_path)
    assert {path.name: path.read_bytes() for path in old} == old_contents


def test_force_rerun_replaces_month_only_after_batch_succeeds(tmp_path, monkeypatch):
    from pdf_automation import report_service

    monkeypatch.setattr(report_service, "generate_pdf", _fake_pdf_generator)
    old = report_service.process_payroll(_payroll_frame("E001", "E002"), "2026-10", tmp_path)
    old_contents = {path.name: path.read_bytes() for path in old}
    calls = {"n": 0}
    def fail_second(result, pay_month, output_dir):
        calls["n"] += 1
        if calls["n"] == 2:
            raise RuntimeError("batch failed")
        return _fake_pdf_generator(result, pay_month, output_dir)
    monkeypatch.setattr(report_service, "generate_pdf", fail_second)
    with pytest.raises(RuntimeError, match="batch failed"):
        report_service.process_payroll(_payroll_frame("E004", "E005"), "2026-10", tmp_path, force=True)
    assert {path.name: path.read_bytes() for path in old} == old_contents


def test_cli_batch_can_coexist_with_web_pdfs(tmp_path, monkeypatch):
    from pdf_automation import report_service

    monkeypatch.setattr(report_service, "generate_pdf", _fake_pdf_generator)
    month_dir = tmp_path / "2026-10"
    month_dir.mkdir()
    web_pdf = month_dir / "E001 (Web).pdf"
    web_pdf.write_bytes(b"web-version")

    paths = report_service.process_payroll(_payroll_frame("E001"), "2026-10", tmp_path)

    assert paths[0].read_bytes() == b"2026-10:E001"
    assert web_pdf.read_bytes() == b"web-version"


def test_force_rerun_preserves_web_pdfs_and_replaces_cli_batch(tmp_path, monkeypatch):
    from pdf_automation import report_service

    monkeypatch.setattr(report_service, "generate_pdf", _fake_pdf_generator)
    report_service.process_payroll(_payroll_frame("E001", "E002"), "2026-10", tmp_path)
    month_dir = tmp_path / "2026-10"
    web_pdf = month_dir / "E001 (Web).pdf"
    web_pdf.write_bytes(b"web-version")

    report_service.process_payroll(_payroll_frame("E003"), "2026-10", tmp_path, force=True)

    assert sorted(path.name for path in month_dir.iterdir()) == ["E001 (Web).pdf", "E003.pdf"]
    assert web_pdf.read_bytes() == b"web-version"
