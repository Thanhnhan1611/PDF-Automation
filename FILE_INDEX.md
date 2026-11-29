# File index — PDF-Automation 1.4.0

Tất cả đường dẫn tính từ thư mục gốc `PDF-Automation/`.

- CLI entry point and safe existing-period skip: `run.py`
- FastAPI routes, login/session, RBAC, CSRF and downloads: `web_app.py`
- SQLite jobs, accounts, login lockout and security audit: `history_store.py`
- Payroll policy versions and immutable per-batch snapshots: `src/pdf_automation/policy_store.py`
- Password hashing and role helpers: `src/pdf_automation/security.py`
- Calculation parameters (illustrative): `src/pdf_automation/config.py`
- Salary calculator: `src/pdf_automation/salary_calculator.py`
- Data models: `src/pdf_automation/models.py`
- Excel reader and validation: `src/pdf_automation/excel_reader.py`, `src/pdf_automation/validators.py`
- PDF generator and workflow: `src/pdf_automation/pdf_generator.py`, `src/pdf_automation/report_service.py`
- Web templates: `templates/web/`
- Web CSS: `static/style.css`
- Sample workbook: `samples/employees_sample.xlsx`
- Fonts/license: `assets/fonts/`
- Maintenance: `maintenance.py`
- Tests: `tests/`
- Setup and user guide: `README.md`
- Web dependencies: `requirements-web.txt`
- Package/test/lint configuration: `pyproject.toml`
- GitHub CI: `.github/workflows/tests.yml`
- Changes and audit limitations: `CHANGELOG_1.4.0.md`, `FINAL_REVIEW.md`
