from pathlib import Path
import re

import run
import web_app
from fastapi.testclient import TestClient
from history_store import HistoryStore


def test_cli_run_records_success_in_shared_history(tmp_path: Path, monkeypatch, capsys):
    import sys
    monkeypatch.setattr(sys, "argv", ["run.py"])
    input_file = tmp_path / "employees.xlsx"
    input_file.write_bytes(b"placeholder")
    output_dir = tmp_path / "output"
    database_dir = tmp_path / "shared-output"
    monkeypatch.setattr(run, "DEFAULT_LOG_DIR", tmp_path / "logs")
    monkeypatch.setattr(run, "get_input_path", lambda: input_file)
    monkeypatch.setattr(run, "get_output_dir", lambda: database_dir)
    monkeypatch.setattr(run, "get_pay_month", lambda: "2026-10")
    monkeypatch.setattr(run, "configure_logging", lambda *_: None)

    class FakeFrame:
        def __len__(self):
            return 2

    monkeypatch.setattr(run, "read_employees", lambda _: FakeFrame())
    def fake_process(frame, month, out, config=None, force=False):
        folder = out / month
        folder.mkdir(parents=True, exist_ok=True)
        return [folder / "E001.pdf", folder / "E002.pdf"]
    monkeypatch.setattr(run, "process_payroll", fake_process)

    assert run.main() == 0
    jobs = HistoryStore(database_dir / "payroll_history.sqlite3").list_jobs(10)
    assert len(jobs) == 1
    assert jobs[0]["status"] == "success"
    assert jobs[0]["source_filename"] == "employees.xlsx"
    assert jobs[0]["employee_count"] == 2
    assert jobs[0]["pdf_filenames"] == ["E001.pdf", "E002.pdf"]
    assert "History saved to:" in capsys.readouterr().out

    shared_store = HistoryStore(database_dir / "payroll_history.sqlite3")
    shared_store.create_user("admincli", "AdminPassword123!", "admin")
    monkeypatch.setattr(web_app, "history", shared_store)
    login_client = TestClient(web_app.app)
    login_page = login_client.get("/login")
    token = re.search(r'name="csrf_token" value="([^"]+)"', login_page.text).group(1)
    login_client.post("/login", data={"username": "admincli", "password": "AdminPassword123!", "csrf_token": token}, follow_redirects=False)
    web_history = login_client.get("/history")
    assert web_history.status_code == 200
    assert "employees.xlsx" in web_history.text


def test_cli_skips_existing_period_without_overwriting_or_error(tmp_path: Path, monkeypatch, capsys):
    import sys
    monkeypatch.setattr(sys, "argv", ["run.py"])
    database_dir = tmp_path / "shared-output"
    month_dir = database_dir / "2026-10"
    month_dir.mkdir(parents=True)
    existing = month_dir / "E001.pdf"
    existing.write_bytes(b"keep-this-file")
    monkeypatch.setattr(run, "get_input_path", lambda: tmp_path / "employees.xlsx")
    monkeypatch.setattr(run, "get_output_dir", lambda: database_dir)
    monkeypatch.setattr(run, "get_pay_month", lambda: "2026-10")
    monkeypatch.setattr(run, "configure_logging", lambda *_: None)
    assert run.main() == 0
    assert existing.read_bytes() == b"keep-this-file"
    assert "SKIPPED" in capsys.readouterr().out
    assert HistoryStore(database_dir / "payroll_history.sqlite3").list_jobs(10) == []
