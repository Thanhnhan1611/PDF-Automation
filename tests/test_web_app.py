from io import BytesIO
from pathlib import Path

import pandas as pd
import re
from fastapi.testclient import TestClient

import web_app
from history_store import HistoryStore
from pdf_automation.policy_store import PayrollPolicyStore


def authenticated_client(tmp_path: Path, monkeypatch):
    output_root = tmp_path / "output"
    db_path = tmp_path / "history.sqlite3"
    store = HistoryStore(db_path)
    store.create_user("admin", "TestPassword123!", "admin")
    monkeypatch.setattr(web_app, "OUTPUT_ROOT", output_root)
    monkeypatch.setattr(web_app, "JOB_ROOT", output_root / "web_jobs")
    monkeypatch.setattr(web_app, "history", store)
    monkeypatch.setattr(web_app, "policy_store", PayrollPolicyStore(db_path))
    client = TestClient(web_app.app)
    page = client.get("/login")
    token = re.search(r'name="csrf_token" value="([^"]+)"', page.text).group(1)
    response = client.post("/login", data={"username": "admin", "password": "TestPassword123!", "csrf_token": token}, follow_redirects=False)
    assert response.status_code == 303
    page = client.get("/")
    token = re.search(r'name="csrf_token" value="([^"]+)"', page.text).group(1)
    return client, store, token


def workbook_bytes() -> bytes:
    frame = pd.DataFrame([{
        "employee_id": "EWEB01",
        "full_name": "Nguyễn Văn A",
        "department": "IT",
        "position": "Intern",
        "base_salary": 12_000_000,
        "attendance_days": 22,
        "standard_days": 22,
        "bonus": 0,
        "allowance": 0,
        "penalty": 0,
        "dependents": 0,
    }])
    buffer = BytesIO()
    frame.to_excel(buffer, index=False, engine="openpyxl")
    return buffer.getvalue()

def workbook_bytes_multiple() -> bytes:
    frame = pd.DataFrame([
        {
            "employee_id": employee_id,
            "full_name": name,
            "department": "IT",
            "position": "Intern",
            "base_salary": 12_000_000,
            "attendance_days": 22,
            "standard_days": 22,
            "bonus": 0,
            "allowance": 0,
            "penalty": 0,
            "dependents": 0,
        }
        for employee_id, name in (("EWEB01", "Nguyễn Văn A"), ("EWEB02", "Trần Thị B"))
    ])
    buffer = BytesIO()
    frame.to_excel(buffer, index=False, engine="openpyxl")
    return buffer.getvalue()


def test_home_and_health_routes():
    client = TestClient(web_app.app)
    assert client.get("/").status_code == 200
    response = client.get("/health")
    assert response.status_code == 200
    assert response.json()["status"] == "ok"


def test_generate_download_and_history_flow(tmp_path: Path, monkeypatch):
    output_root = tmp_path / "output"
    job_root = output_root / "web_jobs"
    client, store, csrf = authenticated_client(tmp_path, monkeypatch)

    response = client.post(
        "/generate",
        data={"pay_month": "2026-10", "csrf_token": csrf},
        files={"workbook": ("employees.xlsx", workbook_bytes(),
                            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")},
    )
    assert response.status_code == 200
    assert "Đã tạo PDF thành công" in response.text
    assert "EWEB01 (Web).pdf" in response.text

    history_response = client.get("/history")
    assert history_response.status_code == 200
    assert "employees.xlsx" in history_response.text

    job = web_app.history.list_jobs(1)[0]
    assert job["created_by"] == "admin"
    assert job["policy_snapshot"]["status"] == "illustrative"
    assert job["policy_version"] == 1
    job_id = job["job_id"]
    detail_response = client.get(f"/history/{job_id}")
    assert detail_response.status_code == 200
    assert "EWEB01 (Web).pdf" in detail_response.text

    pdf_response = client.get(f"/download/{job_id}/EWEB01%20(Web).pdf")
    assert pdf_response.status_code == 200
    assert pdf_response.content.startswith(b"%PDF-")

    zip_response = client.get(f"/download/{job_id}")
    assert zip_response.status_code == 200
    assert zip_response.content[:2] == b"PK"

    canonical_pdf = Path(job["output_dir"]) / "EWEB01 (Web).pdf"
    original_bytes = canonical_pdf.read_bytes()
    second_response = client.post(
        "/generate",
        data={"pay_month": "2026-10", "csrf_token": csrf},
        files={"workbook": ("employees.xlsx", workbook_bytes(), "application/octet-stream")},
    )
    assert second_response.status_code == 200
    assert canonical_pdf.read_bytes() == original_bytes
    assert client.get(f"/download/{job_id}/EWEB01%20(Web).pdf").content == original_bytes


def test_invalid_extension_and_invalid_month_rejected(tmp_path: Path, monkeypatch):
    client, store, csrf = authenticated_client(tmp_path, monkeypatch)

    bad_extension = client.post(
        "/generate",
        data={"pay_month": "2026-10", "csrf_token": csrf},
        files={"workbook": ("employees.csv", b"bad", "text/csv")},
    )
    assert bad_extension.status_code == 400
    assert "xlsx" in bad_extension.text

    bad_month = client.post(
        "/generate",
        data={"pay_month": "2026-13", "csrf_token": csrf},
        files={"workbook": ("employees.xlsx", workbook_bytes(),
                            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")},
    )
    assert bad_month.status_code == 400
    assert "YYYY-MM" in bad_month.text


def test_invalid_workbook_is_recorded_as_failed(tmp_path: Path, monkeypatch):
    client, store, csrf = authenticated_client(tmp_path, monkeypatch)

    response = client.post(
        "/generate",
        data={"pay_month": "2026-10", "csrf_token": csrf},
        files={"workbook": ("employees.xlsx", b"not an excel file",
                            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")},
    )
    assert response.status_code == 400
    jobs = store.list_jobs(10)
    assert len(jobs) == 1
    assert jobs[0]["status"] == "failed"
    assert not list((tmp_path / "output" / "web_jobs").iterdir())


def test_security_headers_present():
    client = TestClient(web_app.app)
    response = client.get("/")
    assert response.headers["cache-control"] == "no-store, max-age=0"
    assert response.headers["x-frame-options"] == "DENY"
    assert response.headers["x-content-type-options"] == "nosniff"
    assert response.headers["referrer-policy"] == "no-referrer"

def test_untrusted_host_rejected():
    client = TestClient(web_app.app)
    response = client.get("/", headers={"host": "evil.example"})
    assert response.status_code == 400


def test_unexpected_generation_error_returns_500(tmp_path, monkeypatch):
    client, store, csrf = authenticated_client(tmp_path, monkeypatch)
    def explode(*args, **kwargs):
        raise RuntimeError("internal detail")
    monkeypatch.setattr(web_app, "process_payroll", explode)
    response = client.post(
        "/generate", data={"pay_month": "2026-10", "csrf_token": csrf},
        files={"workbook": ("employees.xlsx", workbook_bytes(), "application/octet-stream")},
    )
    assert response.status_code == 500
    assert "internal detail" not in response.text


def test_web_publish_failure_preserves_existing_pdf(tmp_path, monkeypatch):
    output_root = tmp_path / "output"
    month_dir = output_root / "2026-10"
    month_dir.mkdir(parents=True)
    existing_pdf = month_dir / "EWEB01 (Web).pdf"
    second_pdf = month_dir / "EWEB02 (Web).pdf"
    existing_pdf.write_bytes(b"previous-pdf-1")
    second_pdf.write_bytes(b"previous-pdf-2")
    client, store, csrf = authenticated_client(tmp_path, monkeypatch)
    original_replace = web_app.os.replace

    def fail_web_publish(source, target):
        if str(target).endswith("EWEB02 (Web).pdf"):
            raise OSError("simulated publish failure")
        return original_replace(source, target)

    monkeypatch.setattr(web_app.os, "replace", fail_web_publish)
    response = client.post(
        "/generate",
        data={"pay_month": "2026-10", "csrf_token": csrf},
        files={"workbook": ("employees.xlsx", workbook_bytes_multiple(), "application/octet-stream")},
    )

    assert response.status_code == 500
    assert existing_pdf.read_bytes() == b"previous-pdf-1"
    assert second_pdf.read_bytes() == b"previous-pdf-2"


def test_unauthenticated_generate_is_redirected_to_login(tmp_path, monkeypatch):
    output_root = tmp_path / "output"
    store = HistoryStore(tmp_path / "history.sqlite3")
    monkeypatch.setattr(web_app, "history", store)
    client = TestClient(web_app.app, follow_redirects=False)
    response = client.get("/history")
    assert response.status_code == 303
    assert response.headers["location"] == "/login"


def test_employee_can_only_download_own_pdf(tmp_path, monkeypatch):
    client, store, _ = authenticated_client(tmp_path, monkeypatch)
    store.create_user("employee01", "EmployeePassword123!", "employee", "E001")
    job_id = "a" * 32
    output_dir = tmp_path / "payslips"
    output_dir.mkdir()
    (output_dir / "E001.pdf").write_bytes(b"%PDF-own")
    (output_dir / "E002.pdf").write_bytes(b"%PDF-other")
    store.create_job(job_id=job_id, source_filename="staff.xlsx", pay_month="2026-10", output_dir=output_dir)
    store.update_success(job_id=job_id, employee_count=2, pdf_filenames=["E001.pdf", "E002.pdf"])
    client.post("/logout", data={"csrf_token": re.search(r'name="csrf_token" value="([^"]+)"', client.get("/").text).group(1)})
    page = client.get("/login")
    token = re.search(r'name="csrf_token" value="([^"]+)"', page.text).group(1)
    login = client.post("/login", data={"username": "employee01", "password": "EmployeePassword123!", "csrf_token": token}, follow_redirects=False)
    assert login.status_code == 303
    assert client.get("/my-payslips").status_code == 200
    assert client.get(f"/download/{job_id}/E001.pdf").status_code == 200
    denied = client.get(f"/download/{job_id}/E002.pdf")
    assert denied.status_code == 403
    assert client.get("/history").status_code == 403


def test_csrf_token_required_for_generate(tmp_path, monkeypatch):
    client, store, _ = authenticated_client(tmp_path, monkeypatch)
    response = client.post("/generate", data={"pay_month": "2026-10"}, files={"workbook": ("employees.xlsx", workbook_bytes())})
    assert response.status_code == 422


def test_admin_can_create_employee_and_verified_policy_version(tmp_path, monkeypatch):
    import json
    from pdf_automation.config import PayrollConfig
    from pdf_automation.policy_store import config_to_dict

    client, store, csrf = authenticated_client(tmp_path, monkeypatch)
    user_response = client.post("/admin/users", data={
        "username": "employee02", "password": "EmployeePassword123!", "role": "employee",
        "employee_id": "E002", "csrf_token": csrf,
    })
    assert user_response.status_code == 200
    assert store.authenticate_user("employee02", "EmployeePassword123!")["employee_id"] == "E002"

    policy_response = client.post("/admin/policies", data={
        "name": "Policy Demo 2026", "effective_from": "2026-11", "effective_to": "2026-12",
        "config_json": json.dumps(config_to_dict(PayrollConfig())),
        "source_notes": "Đã đối chiếu và được người phụ trách xác nhận trong môi trường kiểm thử.",
        "activate": "on", "csrf_token": csrf,
    })
    assert policy_response.status_code == 200
    selected = web_app.policy_store.policy_for_month("2026-11")
    assert selected["name"] == "Policy Demo 2026"
    assert selected["status"] == "active"
    assert "login_success" in client.get("/admin/audit").text


def test_login_lockout_after_five_failed_attempts(tmp_path, monkeypatch):
    store = HistoryStore(tmp_path / "login.sqlite3")
    store.create_user("adminlock", "AdminPassword123!", "admin")
    monkeypatch.setattr(web_app, "history", store)
    client = TestClient(web_app.app, follow_redirects=False)
    page = client.get("/login")
    token = re.search(r'name="csrf_token" value="([^"]+)"', page.text).group(1)
    for _ in range(5):
        response = client.post("/login", data={
            "username": "adminlock", "password": "wrong-password", "csrf_token": token,
        }, follow_redirects=False)
        assert response.status_code == 401
    locked = client.post("/login", data={
        "username": "adminlock", "password": "AdminPassword123!", "csrf_token": token,
    }, follow_redirects=False)
    assert locked.status_code == 429


def test_employee_is_denied_admin_routes(tmp_path, monkeypatch):
    client, store, _ = authenticated_client(tmp_path, monkeypatch)
    store.create_user("employee03", "EmployeePassword123!", "employee", "E003")
    token = re.search(r'name="csrf_token" value="([^"]+)"', client.get("/").text).group(1)
    client.post("/logout", data={"csrf_token": token}, follow_redirects=False)
    page = client.get("/login")
    token = re.search(r'name="csrf_token" value="([^"]+)"', page.text).group(1)
    client.post("/login", data={"username": "employee03", "password": "EmployeePassword123!", "csrf_token": token}, follow_redirects=False)
    assert client.get("/admin/users").status_code == 403
    assert client.get("/admin/policies").status_code == 403
    assert client.get("/admin/audit").status_code == 403


def test_security_change_invalidates_existing_session(tmp_path, monkeypatch):
    admin_client, store, csrf = authenticated_client(tmp_path, monkeypatch)
    employee_id = store.create_user("employee04", "EmployeePassword123!", "employee", "E004")
    employee_client = TestClient(web_app.app, follow_redirects=False)
    page = employee_client.get("/login")
    token = re.search(r'name="csrf_token" value="([^"]+)"', page.text).group(1)
    employee_client.post("/login", data={"username": "employee04", "password": "EmployeePassword123!", "csrf_token": token}, follow_redirects=False)
    assert employee_client.get("/my-payslips", follow_redirects=False).status_code == 200

    response = admin_client.post(f"/admin/users/{employee_id}/update", data={
        "role": "employee", "employee_id": "E004", "is_active": "on",
        "new_password": "A-New-Employee-Password-2026!", "csrf_token": csrf,
    })
    assert response.status_code == 200
    stale_session = employee_client.get("/my-payslips", follow_redirects=False)
    assert stale_session.status_code == 303
    assert stale_session.headers["location"] == "/login"
