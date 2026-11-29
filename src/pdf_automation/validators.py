"""Excel schema and row-level validation."""
from __future__ import annotations

import re
from collections import Counter
from decimal import Decimal, InvalidOperation
from typing import Any

import pandas as pd

REQUIRED_COLUMNS = {
    "employee_id", "full_name", "department", "position", "base_salary",
    "attendance_days", "standard_days", "bonus", "allowance", "penalty",
}
ID_PATTERN = re.compile(r"^[A-Za-z0-9_-]{1,64}$")
WINDOWS_RESERVED_NAMES = {
    "CON", "PRN", "AUX", "NUL",
    *(f"COM{number}" for number in range(1, 10)),
    *(f"LPT{number}" for number in range(1, 10)),
}
MAX_NUMERIC_VALUE = Decimal("1000000000000")

def validate_employee_id(value: Any, row_num: int | None = None) -> str:
    location = f" at Excel row {row_num}" if row_num is not None else ""
    if value is None or pd.isna(value):
        raise ValueError(f"Invalid employee_id{location}: value is empty.")
    employee_id = str(value).strip()
    if employee_id.endswith(".0") and employee_id[:-2].isdigit():
        employee_id = employee_id[:-2]
    if not ID_PATTERN.fullmatch(employee_id):
        raise ValueError(f"Invalid employee_id{location}: use letters, digits, '_' or '-'.")
    if employee_id.upper().split(".")[0] in WINDOWS_RESERVED_NAMES:
        raise ValueError(f"Invalid employee_id{location}: '{employee_id}' is reserved on Windows.")
    return employee_id

def parse_decimal(value: Any, field_name: str) -> Decimal:
    if value is None or pd.isna(value) or isinstance(value, bool):
        raise ValueError(f"'{field_name}' is required and must be numeric.")
    if isinstance(value, str) and ("," in value or " " in value.strip()):
        raise ValueError(f"'{field_name}' must use plain numeric notation without separators; received {value!r}.")
    try:
        number = Decimal(str(value).strip())
    except (InvalidOperation, ValueError, AttributeError):
        raise ValueError(f"'{field_name}' must be numeric; received {value!r}.") from None
    if not number.is_finite():
        raise ValueError(f"'{field_name}' must be a finite number.")
    if abs(number) > MAX_NUMERIC_VALUE:
        raise ValueError(f"'{field_name}' exceeds the supported maximum of {MAX_NUMERIC_VALUE}.")
    return number

def validate_workbook_frame(frame: pd.DataFrame) -> pd.DataFrame:
    if frame.empty:
        raise ValueError("The Excel workbook contains no employee records.")
    normalized_names = [str(column).strip().lower() for column in frame.columns]
    duplicate_columns = sorted(name for name, count in Counter(normalized_names).items() if count > 1)
    if duplicate_columns:
        raise ValueError("Duplicate Excel column names after normalization: " + ", ".join(duplicate_columns))
    normalized = dict(zip(normalized_names, frame.columns))
    missing = REQUIRED_COLUMNS - set(normalized)
    if missing:
        raise ValueError("Missing required Excel columns: " + ", ".join(sorted(missing)))
    frame = frame.rename(columns={original: name for name, original in normalized.items()}).copy().reset_index(drop=True)
    if "dependents" not in frame.columns:
        frame["dependents"] = 0

    errors: list[str] = []
    ids: list[str | None] = []
    for row_number, value in enumerate(frame["employee_id"], start=2):
        try:
            ids.append(validate_employee_id(value, row_number))
        except ValueError as exc:
            errors.append(str(exc))
            ids.append(None)
    valid_ids = [value.casefold() for value in ids if value is not None]
    duplicates = {key for key, count in Counter(valid_ids).items() if count > 1}
    for row_number, employee_id in enumerate(ids, start=2):
        if employee_id is not None and employee_id.casefold() in duplicates:
            errors.append(f"Duplicate employee_id '{employee_id}' at Excel row {row_number} (case-insensitive).")
    frame["employee_id"] = ids

    for field in ("full_name", "department", "position"):
        for row_number, value in enumerate(frame[field], start=2):
            if pd.isna(value) or str(value).strip() == "":
                errors.append(f"Column '{field}' contains an empty value at Excel row {row_number}.")

    numeric_fields = ("base_salary", "attendance_days", "standard_days", "bonus", "allowance", "penalty", "dependents")
    for field in numeric_fields:
        parsed = []
        for row_number, value in enumerate(frame[field], start=2):
            try:
                parsed.append(parse_decimal(value, field))
            except ValueError as exc:
                errors.append(f"Excel row {row_number}: {exc}")
                parsed.append(Decimal("0"))
        frame[field] = parsed

    for index, row in frame.iterrows():
        row_number = index + 2
        if row["base_salary"] <= 0:
            errors.append(f"base_salary must be > 0 at Excel row {row_number}.")
        if row["standard_days"] <= 0:
            errors.append(f"standard_days must be > 0 at Excel row {row_number}.")
        if row["attendance_days"] < 0 or row["attendance_days"] > row["standard_days"]:
            errors.append(f"attendance_days must be between 0 and standard_days at Excel row {row_number}.")
        for field in ("bonus", "allowance", "penalty"):
            if row[field] < 0:
                errors.append(f"'{field}' cannot be negative at Excel row {row_number}.")
        if row["dependents"] < 0 or row["dependents"] != row["dependents"].to_integral_value():
            errors.append(f"dependents must be a non-negative integer at Excel row {row_number}.")
    if errors:
        raise ValueError("Dữ liệu Excel không hợp lệ:\n- " + "\n- ".join(errors))
    frame["employee_id"] = [str(value) for value in frame["employee_id"]]
    return frame
