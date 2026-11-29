# Cleanup and release notes — 1.4.0

## Giữ lại

- Core package đọc Excel, validation, tính lương, tạo PDF và logging.
- FastAPI Web app, template, CSS, SQLite history, authentication/RBAC/CSRF.
- Policy version store, password/role helpers và test mới.
- File Excel mẫu giả lập, fonts/license, tests, CI và tài liệu.

## Không đóng gói

- `.venv/`, `__pycache__/`, `.pytest_cache/`, `.ruff_cache/`, `*.egg-info/`.
- `output/`, `logs/` và PDF/database/log phát sinh khi chạy.
- File secret/session thực tế, `.env.local`, bảng lương thật hoặc tệp chứa dữ liệu cá nhân.

## Thay đổi trong 1.4.0

- Bổ sung đăng nhập/đăng xuất, PBKDF2 password hashing, session 8 giờ, lockout sau 5 lần sai.
- Phân quyền Admin, HR, Accountant và Employee; Employee chỉ tải PDF/ZIP thuộc mã nhân viên của mình.
- Bổ sung CSRF token ở thao tác ghi, security headers, account administration và audit log.
- Bổ sung versioned payroll policy với effective month, validate config, Active/Draft/Archived/Illustrative và snapshot gắn với từng batch Web/CLI.
- Giữ nguyên các thông số tính lương gốc như một policy minh họa, không tuyên bố đã xác minh luật.
- CLI bỏ qua kỳ đã có PDF CMD với thông báo `SKIPPED`, không ghi đè, không tạo job thất bại giả; `--force` vẫn có chủ đích.
- Cập nhật README, FASTAPI_SETUP, file index, final review, changelog và dependency SessionMiddleware.

## Lịch sử trước 1.4.0

Các sửa đổi validation, Decimal, PDF staging/rollback, SQLite history, TrustedHost, no-cache headers và maintenance trong 1.3.1–1.3.3 được giữ lại từ bản nguồn. Chi tiết lịch sử nằm trong Git/commit của project gốc nếu có.

## Cần xác nhận ngoài phạm vi tự động

- Pháp lý của tỷ lệ bảo hiểm, giảm trừ, biểu thuế, căn cứ đóng và đối tượng áp dụng.
- Bảo vệ ổ đĩa/backup, MFA/SSO, HTTPS/reverse proxy, kiểm thử tải, pentest và vận hành production.
- Chạy lại toàn bộ test trên máy Windows và phiên bản Python người dùng sử dụng.

## Kiểm thử trong môi trường đóng gói

- `python -m compileall -q .`: passed.
- `python -m pytest -q`: 88 passed.
- Smoke CLI với file Excel mẫu: tạo được 3 PDF; lần chạy thứ hai SKIPPED và không ghi đè.
- Bootstrap Admin và migration database lịch sử cũ đã được kiểm tra.
- Ruff không chạy trong môi trường này vì package Ruff chưa được cài sẵn và không thể tải từ PyPI.
