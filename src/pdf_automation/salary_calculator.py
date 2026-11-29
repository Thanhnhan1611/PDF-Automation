"""Pure salary calculation functions, separated from Excel and PDF concerns."""
from decimal import Decimal, ROUND_HALF_UP

from .config import PayrollConfig
from .models import Employee, SalaryResult

VND = Decimal("1")
ZERO = Decimal("0")
MAX_AMOUNT = Decimal("1000000000000")

def money(value: Decimal) -> Decimal:
    if not value.is_finite() or abs(value) > MAX_AMOUNT:
        raise ValueError("Số tiền nằm ngoài giới hạn cho phép.")
    return value.quantize(VND, rounding=ROUND_HALF_UP)

def progressive_tax(taxable_income: Decimal, brackets: tuple) -> Decimal:
    if not taxable_income.is_finite() or taxable_income < 0:
        raise ValueError("Taxable income must be finite and non-negative.")
    remaining = taxable_income
    lower = ZERO
    tax = ZERO
    previous_upper = ZERO
    if not brackets or brackets[-1][0] != Decimal("Infinity"):
        raise ValueError("Tax brackets must end with an infinite upper bound.")
    for index, (upper, rate) in enumerate(brackets):
        if not rate.is_finite() or rate < 0 or rate > 1:
            raise ValueError("Tax bracket rates must be between 0 and 1.")
        if index < len(brackets) - 1 and (not upper.is_finite() or upper <= previous_upper):
            raise ValueError("Tax bracket upper bounds must be strictly increasing.")
        if remaining <= ZERO:
            break
        width = upper - lower
        chunk = remaining if width.is_infinite() else min(remaining, width)
        tax += chunk * rate
        remaining -= chunk
        lower = upper
        previous_upper = upper
    return money(tax)

def calculate_salary(employee: Employee, config: PayrollConfig | None = None) -> SalaryResult:
    config = config or PayrollConfig()
    numeric_values = {
        "base_salary": employee.base_salary, "attendance_days": employee.attendance_days,
        "standard_days": employee.standard_days, "bonus": employee.bonus,
        "allowance": employee.allowance, "penalty": employee.penalty,
    }
    for name, value in numeric_values.items():
        if not value.is_finite() or abs(value) > MAX_AMOUNT:
            raise ValueError(f"{name} must be finite and within the supported range.")
    if employee.base_salary <= 0 or employee.standard_days <= 0:
        raise ValueError("base_salary and standard_days must be greater than zero.")
    if employee.attendance_days < 0 or employee.attendance_days > employee.standard_days:
        raise ValueError("attendance_days must be between 0 and standard_days.")
    if employee.bonus < 0 or employee.allowance < 0 or employee.penalty < 0:
        raise ValueError("bonus, allowance, and penalty cannot be negative.")
    if employee.dependents < 0 or not isinstance(employee.dependents, int):
        raise ValueError("dependents must be a non-negative integer.")

    earned_base = money(employee.base_salary * employee.attendance_days / employee.standard_days)
    gross = money(earned_base + employee.bonus + employee.allowance)
    si = money(earned_base * config.social_insurance_rate)
    hi = money(earned_base * config.health_insurance_rate)
    ui = money(earned_base * config.unemployment_insurance_rate)
    taxable = max(ZERO, gross - si - hi - ui - config.personal_deduction - config.dependent_deduction * Decimal(employee.dependents))
    taxable = money(taxable)
    tax = progressive_tax(taxable, config.tax_brackets)
    deductions = money(si + hi + ui + tax + employee.penalty)
    net = money(gross - deductions)
    if net < ZERO:
        raise ValueError("Khấu trừ vượt quá tổng thu nhập; không thể tạo phiếu lương có thực lĩnh âm.")
    return SalaryResult(employee, earned_base, gross, si, hi, ui, taxable, tax, deductions, net)
