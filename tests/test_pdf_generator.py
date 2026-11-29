from decimal import Decimal

from pdf_automation.models import Employee, SalaryResult
from pdf_automation.pdf_generator import generate_pdf


def sample_result():
    employee = Employee(
        employee_id="E001",
        full_name="Nguyễn Văn Á",
        department="IT",
        position="Intern",
        base_salary=Decimal("10000000"),
        attendance_days=Decimal("20"),
        standard_days=Decimal("20"),
        bonus=Decimal("0"),
        allowance=Decimal("0"),
        penalty=Decimal("0"),
        dependents=0,
    )

    return SalaryResult(
        employee=employee,
        earned_base=Decimal("10000000"),
        gross_income=Decimal("10000000"),
        social_insurance=Decimal("800000"),
        health_insurance=Decimal("150000"),
        unemployment_insurance=Decimal("100000"),
        taxable_income=Decimal("0"),
        personal_income_tax=Decimal("0"),
        total_deductions=Decimal("1050000"),
        net_salary=Decimal("8950000"),
    )


def test_generate_valid_pdf(tmp_path):
    result = sample_result()

    pdf_path = generate_pdf(
        result=result,
        pay_month="2026-10",
        output_dir=tmp_path,
    )

    assert pdf_path.exists()
    assert pdf_path.name == "E001.pdf"

    from pypdf import PdfReader
    reader = PdfReader(str(pdf_path))
    assert len(reader.pages) == 1
    page_text = reader.pages[0].extract_text()
    assert "20 / 20" in page_text
    assert "2E+1" not in page_text

    with pdf_path.open("rb") as pdf_file:
        assert pdf_file.read(5) == b"%PDF-"


def test_generate_pdf_creates_output_directory(tmp_path):
    output_dir = tmp_path / "nested" / "output"

    pdf_path = generate_pdf(
        result=sample_result(),
        pay_month="2026-10",
        output_dir=output_dir,
    )

    assert pdf_path.exists()

def test_invalid_month_and_employee_id_rejected(tmp_path):
    import pytest
    from dataclasses import replace

    result = sample_result()
    with pytest.raises(ValueError, match="YYYY-MM"):
        generate_pdf(result, "2026-13", tmp_path)

    unsafe_result = replace(result, employee=replace(result.employee, employee_id="../unsafe"))
    with pytest.raises(ValueError, match="Mã nhân viên"):
        generate_pdf(unsafe_result, "2026-10", tmp_path)
