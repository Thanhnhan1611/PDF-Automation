import pandas as pd
import pytest
from pdf_automation.validators import parse_decimal, validate_workbook_frame

def frame():
    return pd.DataFrame([dict(employee_id="E001", full_name="Nguyen Van A", department="IT", position="Intern", base_salary=12000000, attendance_days=22, standard_days=22, bonus=1000000, allowance=500000, penalty=0)])

def test_optional_dependents_defaults_to_zero():
    assert int(validate_workbook_frame(frame()).iloc[0]["dependents"]) == 0

def test_duplicate_ids_rejected():
    with pytest.raises(ValueError, match="Duplicate"):
        validate_workbook_frame(pd.concat([frame(), frame()], ignore_index=True))

def test_unsafe_id_rejected():
    data = frame(); data.loc[0, "employee_id"] = "../bad"
    with pytest.raises(ValueError, match="Invalid employee_id"):
        validate_workbook_frame(data)

def test_attendance_range_checked():
    data = frame(); data.loc[0, "attendance_days"] = 23
    with pytest.raises(ValueError, match="attendance_days"):
        validate_workbook_frame(data)

def test_fractional_dependents_rejected():
    data = frame(); data["dependents"] = 1.5
    with pytest.raises(ValueError, match="integer"):
        validate_workbook_frame(data)

def test_bad_number_rejected():
    with pytest.raises(ValueError, match="numeric"):
        parse_decimal("not-a-number", "amount")

def test_empty_frame_rejected():
    with pytest.raises(ValueError, match="no employee"):
        validate_workbook_frame(pd.DataFrame())


def test_duplicate_columns_after_normalization_rejected():
    data = frame()
    data[" EMPLOYEE_ID "] = data["employee_id"]
    with pytest.raises(ValueError, match="Duplicate Excel column"):
        validate_workbook_frame(data)


def test_non_finite_numbers_rejected():
    data = frame().astype({"base_salary": "float64"})
    data.loc[0, "base_salary"] = float("inf")
    with pytest.raises(ValueError, match="finite"):
        validate_workbook_frame(data)


def test_validation_row_number_is_independent_of_dataframe_index():
    data = frame()
    data.index = [99]
    data.loc[99, "attendance_days"] = 30
    with pytest.raises(ValueError, match="Excel row 2"):
        validate_workbook_frame(data)


def test_case_insensitive_duplicate_ids_rejected():
    data = pd.concat([frame(), frame()], ignore_index=True)
    data.loc[1, "employee_id"] = "e001"
    with pytest.raises(ValueError, match="case-insensitive"):
        validate_workbook_frame(data)


@pytest.mark.parametrize("employee_id", ["CON", "nul", "COM1", "lpt9", "AUX", "PRN"])
def test_windows_reserved_employee_ids_rejected(employee_id):
    data = frame()
    data.loc[0, "employee_id"] = employee_id
    with pytest.raises(ValueError, match="reserved on Windows"):
        validate_workbook_frame(data)


def test_locale_ambiguous_number_string_rejected():
    with pytest.raises(ValueError, match="without separators"):
        parse_decimal("1.234,5", "amount")
    with pytest.raises(ValueError, match="without separators"):
        parse_decimal("21,5", "attendance_days")

def test_too_large_number_rejected():
    with pytest.raises(ValueError, match="supported maximum"):
        parse_decimal("1e40", "base_salary")

def test_multiple_row_errors_are_reported_together():
    data = pd.concat([frame(), frame(), frame()], ignore_index=True)
    data.loc[0, "attendance_days"] = 50
    data["base_salary"] = data["base_salary"].astype(object)
    data.loc[1, "base_salary"] = "bad"
    data.loc[2, "full_name"] = ""
    with pytest.raises(ValueError) as error:
        validate_workbook_frame(data)
    message = str(error.value)
    assert "Excel row 2" in message
    assert "Excel row 3" in message
    assert "Excel row 4" in message
