# Chạy giao diện Web FastAPI — PDF-Automation 1.4.0

Web app đã được tích hợp xác thực, phân quyền và CSRF. Hãy đọc README để biết chi tiết vai trò và chính sách tính lương.

## Cài đặt

```powershell
python -m pip install -e ".[dev,web]"
```

Hoặc:

```powershell
python -m pip install -r requirements-web.txt
```

## Tạo Admin lần đầu

Khai báo trước khi khởi động, khi database chưa có tài khoản Admin:

```powershell
$env:PAYROLL_ADMIN_USERNAME = "admin"
$env:PAYROLL_ADMIN_PASSWORD = "ThayBangMatKhauManh!2026"
```

Mật khẩu ít nhất 12 ký tự. Tài khoản bootstrap được tạo một lần, không tự ghi đè tài khoản đã có.

## Khởi động

```powershell
python -m uvicorn web_app:app --host 127.0.0.1 --port 8000
```

Mở <http://127.0.0.1:8000/login>. Sau khi đăng nhập, Admin tạo HR, Accountant và Employee trong trang **Tài khoản**. Employee cần được gắn `employee_id` trùng chính xác mã trong Excel.

## Đường dẫn dữ liệu

- PDF Web và ZIP theo batch: `output/web_jobs/<job_id>/`
- Lịch sử SQLite, tài khoản, policy snapshot và audit: `output/payroll_history.sqlite3`
- Secret session local: `output/.session_secret`
- Health check: `http://127.0.0.1:8000/health`

Mặc định app chỉ bind `127.0.0.1`. Không public trực tiếp ra Internet; nếu triển khai trong mạng nội bộ cần HTTPS, cookie Secure, host allowlist, backup và đánh giá bảo mật. Các mức thuế/bảo hiểm vẫn là cấu hình minh họa cho tới khi được chuyên viên xác minh và Admin kích hoạt policy phù hợp.
