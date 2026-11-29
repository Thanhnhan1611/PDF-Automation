"""Central configuration. Payroll assumptions are illustrative; verify before production."""
from dataclasses import dataclass
from decimal import Decimal
from datetime import date
import os
from pathlib import Path

PROJECT_ROOT = Path(__file__).resolve().parents[2]
DEFAULT_INPUT_FILE = PROJECT_ROOT / "samples" / "employees_sample.xlsx"
DEFAULT_OUTPUT_DIR = PROJECT_ROOT / "output"
DEFAULT_LOG_DIR = PROJECT_ROOT / "logs"

@dataclass(frozen=True)
class PayrollConfig:
    social_insurance_rate: Decimal = Decimal("0.08")
    health_insurance_rate: Decimal = Decimal("0.015")
    unemployment_insurance_rate: Decimal = Decimal("0.01")
    personal_deduction: Decimal = Decimal("15500000")
    dependent_deduction: Decimal = Decimal("6200000")
    # Illustrative marginal tax brackets; verify current law before real payroll use.
    tax_brackets: tuple = (
        (Decimal("10000000"), Decimal("0.05")),
        (Decimal("30000000"), Decimal("0.10")),
        (Decimal("60000000"), Decimal("0.20")),
        (Decimal("100000000"), Decimal("0.30")),
        (Decimal("Infinity"), Decimal("0.35")),
    )

    def __post_init__(self) -> None:
        rates = (
            ("social_insurance_rate", self.social_insurance_rate),
            ("health_insurance_rate", self.health_insurance_rate),
            ("unemployment_insurance_rate", self.unemployment_insurance_rate),
        )
        for name, value in rates:
            if not value.is_finite() or value < 0 or value > 1:
                raise ValueError(f"{name} must be between 0 and 1.")
        for name, value in (("personal_deduction", self.personal_deduction),
                            ("dependent_deduction", self.dependent_deduction)):
            if not value.is_finite() or value < 0:
                raise ValueError(f"{name} must be a finite non-negative amount.")
        if not self.tax_brackets:
            raise ValueError("tax_brackets cannot be empty.")
        previous_upper = Decimal("0")
        for index, (upper, rate) in enumerate(self.tax_brackets):
            if rate < 0 or rate > 1 or not rate.is_finite():
                raise ValueError("Tax bracket rates must be between 0 and 1.")
            is_last = index == len(self.tax_brackets) - 1
            if is_last:
                if upper != Decimal("Infinity"):
                    raise ValueError("The final tax bracket must have an infinite upper bound.")
            elif not upper.is_finite() or upper <= previous_upper:
                raise ValueError("Tax bracket upper bounds must be finite and strictly increasing.")
            previous_upper = upper


def get_input_path() -> Path:
    return Path(os.getenv("PAYROLL_INPUT_FILE", str(DEFAULT_INPUT_FILE))).expanduser()

def get_output_dir() -> Path:
    return Path(os.getenv("PAYROLL_OUTPUT_DIR", str(DEFAULT_OUTPUT_DIR))).expanduser().resolve()

def get_pay_month() -> str:
    value = os.getenv("PAY_MONTH", date.today().strftime("%Y-%m"))
    if len(value) != 7 or value[4] != "-" or not value[:4].isdigit() or not value[5:].isdigit() or not 1 <= int(value[5:]) <= 12:
        raise ValueError("PAY_MONTH must use YYYY-MM format, e.g. 2026-10.")
    return value
