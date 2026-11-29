import pytest

from pdf_automation.security import hash_password, verify_password
from history_store import HistoryStore


def test_password_hash_uses_salt_and_verifies_password():
    salt, digest = hash_password("A-long-Password-123!")
    assert verify_password("A-long-Password-123!", salt, digest)
    assert not verify_password("wrong-password", salt, digest)


def test_short_password_is_rejected():
    with pytest.raises(ValueError, match="12"):
        hash_password("short")


def test_user_roles_and_employee_mapping_are_validated(tmp_path):
    store = HistoryStore(tmp_path / "users.sqlite3")
    with pytest.raises(ValueError, match="mã nhân viên"):
        store.create_user("employee1", "EmployeePassword123!", "employee")
    with pytest.raises(ValueError, match="Mã nhân viên"):
        store.create_user("employee2", "EmployeePassword123!", "employee", "../E001")
    with pytest.raises(ValueError, match="Vai trò"):
        store.create_user("badrole", "EmployeePassword123!", "root")
    user_id = store.create_user("employee1", "EmployeePassword123!", "employee", "EMP001")
    assert store.authenticate_user("employee1", "EmployeePassword123!")["employee_id"] == "EMP001"
    assert store.authenticate_user("employee1", "wrong-password") is None
    store.update_user(user_id, role="employee", employee_id="EMP001", is_active=False)
    assert store.authenticate_user("employee1", "EmployeePassword123!") is None


def test_password_length_is_bounded():
    with pytest.raises(ValueError, match="128"):
        hash_password("A" * 129)
    assert not verify_password("A" * 129, "00" * 16, "00" * 32)
