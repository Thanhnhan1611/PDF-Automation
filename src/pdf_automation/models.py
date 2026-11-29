"""Typed data models for employee and salary calculation results."""
from dataclasses import dataclass
from decimal import Decimal

@dataclass(frozen=True)
class Employee:
    employee_id: str
    full_name: str
    department: str
    position: str
    base_salary: Decimal
    attendance_days: Decimal
    standard_days: Decimal
    bonus: Decimal
    allowance: Decimal
    penalty: Decimal
    dependents: int

@dataclass(frozen=True)
class SalaryResult:
    employee: Employee
    earned_base: Decimal
    gross_income: Decimal
    social_insurance: Decimal
    health_insurance: Decimal
    unemployment_insurance: Decimal
    taxable_income: Decimal
    personal_income_tax: Decimal
    total_deductions: Decimal
    net_salary: Decimal
