from decimal import Decimal
from pdf_automation.config import PayrollConfig
from pdf_automation.models import Employee
from pdf_automation.salary_calculator import calculate_salary, progressive_tax

def employee(**changes):
    data = dict(employee_id="E001", full_name="Nguyen Van A", department="IT", position="Intern", base_salary=Decimal("12000000"), attendance_days=Decimal("22"), standard_days=Decimal("22"), bonus=Decimal("1000000"), allowance=Decimal("500000"), penalty=Decimal("100000"), dependents=0)
    data.update(changes)
    return Employee(**data)

def test_salary_calculation():
    result = calculate_salary(employee())
    assert result.gross_income == Decimal("13500000.00")
    assert result.social_insurance == Decimal("960000.00")
    assert result.health_insurance == Decimal("180000.00")
    assert result.unemployment_insurance == Decimal("120000.00")
    assert result.personal_income_tax == Decimal("0.00")
    assert result.total_deductions == Decimal("1360000.00")
    assert result.net_salary == Decimal("12140000.00")

def test_half_month_attendance():
    assert calculate_salary(employee(attendance_days=Decimal("11"))).gross_income == Decimal("7500000.00")

def test_progressive_tax():
    brackets = ((Decimal("1000"), Decimal("0.10")), (Decimal("Infinity"), Decimal("0.20")))
    assert progressive_tax(Decimal("1500"), brackets) == Decimal("200.00")
    assert progressive_tax(Decimal("0"), brackets) == Decimal("0.00")


def test_rounding_uses_half_up():
    from pdf_automation.salary_calculator import money
    assert money(Decimal("1.5")) == Decimal("2")
    assert money(Decimal("1.4")) == Decimal("1")


def test_salary_formula_regression_with_no_deductions():
    config = PayrollConfig(
        social_insurance_rate=Decimal("0"),
        health_insurance_rate=Decimal("0"),
        unemployment_insurance_rate=Decimal("0"),
        personal_deduction=Decimal("0"),
        dependent_deduction=Decimal("0"),
        tax_brackets=((Decimal("Infinity"), Decimal("0")),),
    )
    result = calculate_salary(
        employee(
            base_salary=Decimal("10000000"),
            attendance_days=Decimal("11"),
            standard_days=Decimal("22"),
            bonus=Decimal("100000"),
            allowance=Decimal("200000"),
            penalty=Decimal("50000"),
        ),
        config,
    )
    assert result.gross_income == Decimal("5300000.00")
    assert result.total_deductions == Decimal("50000.00")
    assert result.net_salary == Decimal("5250000.00")


def test_invalid_insurance_rate_rejected():
    import pytest
    with pytest.raises(ValueError, match="between 0 and 1"):
        PayrollConfig(social_insurance_rate=Decimal("1.5"))


def test_invalid_tax_bracket_order_rejected():
    import pytest
    with pytest.raises(ValueError, match="strictly increasing"):
        PayrollConfig(tax_brackets=((Decimal("30000"), Decimal("0.1")), (Decimal("10000"), Decimal("0.2")), (Decimal("Infinity"), Decimal("0.3"))))


def test_direct_calculator_rejects_attendance_over_standard_days():
    import pytest
    with pytest.raises(ValueError, match="attendance_days"):
        calculate_salary(employee(attendance_days=Decimal("40"), standard_days=Decimal("22")))


def test_negative_net_salary_is_rejected():
    import pytest
    with pytest.raises(ValueError, match="thực lĩnh âm"):
        calculate_salary(employee(base_salary=Decimal("15000000"), attendance_days=Decimal("22"), standard_days=Decimal("22"), penalty=Decimal("50000000")))
