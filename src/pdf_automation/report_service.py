"""Application service that orchestrates each employee's report."""
from __future__ import annotations

import logging
import os
import re
import shutil
import tempfile
from decimal import Decimal
from pathlib import Path

import pandas as pd

from .config import PayrollConfig
from .models import Employee
from .pdf_generator import generate_pdf
from .salary_calculator import calculate_salary
from .validators import validate_workbook_frame

logger = logging.getLogger(__name__)
PAY_MONTH_PATTERN = re.compile(r"^\d{4}-(0[1-9]|1[0-2])$")


def _decimal_from_cell(value: object) -> Decimal:
    return value if isinstance(value, Decimal) else Decimal(str(value))


def validate_pay_month(pay_month: str) -> str:
    if not PAY_MONTH_PATTERN.fullmatch(str(pay_month)):
        raise ValueError("Kỳ lương phải có định dạng YYYY-MM, ví dụ 2026-10.")
    return pay_month


def employee_from_row(row: pd.Series) -> Employee:
    return Employee(
        employee_id=str(row["employee_id"]).strip(),
        full_name=str(row["full_name"]).strip(),
        department=str(row["department"]).strip(),
        position=str(row["position"]).strip(),
        base_salary=_decimal_from_cell(row["base_salary"]),
        attendance_days=_decimal_from_cell(row["attendance_days"]),
        standard_days=_decimal_from_cell(row["standard_days"]),
        bonus=_decimal_from_cell(row["bonus"]),
        allowance=_decimal_from_cell(row["allowance"]),
        penalty=_decimal_from_cell(row["penalty"]),
        dependents=int(row["dependents"]),
    )


def process_payroll(
    frame: pd.DataFrame,
    pay_month: str,
    output_dir: Path,
    config: PayrollConfig | None = None,
    *,
    force: bool = False,
) -> list[Path]:
    """Validate all rows first, then generate PDFs in a staging directory."""
    validate_pay_month(pay_month)
    frame = validate_workbook_frame(frame)
    employees = [employee_from_row(row) for _, row in frame.iterrows()]

    output_dir = Path(output_dir)
    output_dir.mkdir(parents=True, exist_ok=True)
    final_dir = output_dir / pay_month
    final_paths = [final_dir / f"{employee.employee_id}.pdf" for employee in employees]

    # Web-generated PDFs use a distinct suffix in the same month folder. They
    # must never block or be deleted by a CLI run or by --force.
    existing_cli_pdfs = [
        path for path in final_dir.glob("*.pdf")
        if not path.name.endswith(" (Web).pdf")
    ] if final_dir.is_dir() else []
    if existing_cli_pdfs and not force:
        raise FileExistsError(
            f"Kỳ lương {pay_month} đã có dữ liệu phiếu lương CMD. Không ghi đè để tránh mất dữ liệu. "
            "Hãy sao lưu và chạy lại với --force nếu thực sự muốn thay thế phiếu lương CMD của kỳ này."
        )

    # Build the complete batch separately. Publish only CLI PDFs, preserving
    # Web PDFs and other files in the month folder. Back up existing CLI PDFs
    # so a failed publish can restore the previous batch.
    backup_dir: Path | None = None
    published_paths: list[Path] = []
    backed_up_paths: list[tuple[Path, Path]] = []
    with tempfile.TemporaryDirectory(prefix=f".payroll_staging_{pay_month}_", dir=output_dir) as staging_name:
        staging_dir = Path(staging_name)
        for employee in employees:
            result = calculate_salary(employee, config)
            generate_pdf(result, pay_month, staging_dir)

        try:
            final_dir.mkdir(parents=True, exist_ok=True)
            if existing_cli_pdfs:
                backup_dir = Path(tempfile.mkdtemp(
                    prefix=f".payroll_backup_{pay_month}_", dir=output_dir
                ))
                for old_path in existing_cli_pdfs:
                    backup_path = backup_dir / old_path.name
                    os.replace(old_path, backup_path)
                    backed_up_paths.append((old_path, backup_path))

            for staged_path in staging_dir.glob("*.pdf"):
                target_path = final_dir / staged_path.name
                os.replace(staged_path, target_path)
                published_paths.append(target_path)
        except Exception:
            for path in published_paths:
                path.unlink(missing_ok=True)
            for original_path, backup_path in reversed(backed_up_paths):
                if backup_path.exists():
                    os.replace(backup_path, original_path)
            if backup_dir is not None:
                shutil.rmtree(backup_dir, ignore_errors=True)
            raise
        else:
            if backup_dir is not None:
                shutil.rmtree(backup_dir, ignore_errors=True)

    logger.info("Completed payroll: %d PDF(s) generated for %s.", len(final_paths), pay_month)
    return final_paths

