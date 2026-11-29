# PDF-Automation — Salary Slip Generator

**Công nghệ:** Python, pandas, openpyxl, ReportLab, FastAPI, SQLite, pytest.

Ứng dụng đọc bảng lương Excel, kiểm tra dữ liệu, tính lương theo một phiên bản chính sách đã chọn và tạo PDF riêng cho mỗi nhân viên. Có thể chạy bằng CLI hoặc giao diện Web. Web hiện có đăng nhập, phân quyền, CSRF protection, quản lý tài khoản, lịch sử và nhật ký bảo mật.

> **Cảnh báo nghiệp vụ quan trọng:** Bộ tham số gốc trong `src/pdf_automation/config.py` chỉ là mô hình minh họa của đồ án, chưa được xác minh là phù hợp với pháp luật Việt Nam đang có hiệu lực. Phần mềm không tự kiểm tra được loại hợp đồng, căn cứ đóng, mức trần, khoản miễn/không tính thuế hay chính sách riêng của doanh nghiệp. Chỉ dùng dữ liệu giả lập cho tới khi chuyên viên có thẩm quyền xác minh nguồn và phê duyệt chính sách áp dụng.

## 1. Cài đặt trên Windows

Khuyến nghị Python 3.12 (tối thiểu 3.10). Mở terminal tại thư mục gốc `PDF-Automation/` — thư mục chứa `pyproject.toml`, `run.py` và `web_app.py`.

### Cách A — PowerShell

```powershell
py -3.12 -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install --upgrade pip
python -m pip install -e ".[dev,web]"
```

Nếu PowerShell chặn kích hoạt môi trường, có thể dùng trực tiếp `\.venv\Scripts\python.exe` thay cho `python`.

### Cách B — Command Prompt (CMD)

```cmd
py -3.12 -m venv .venv
.venv\Scripts\activate.bat
python -m pip install --upgrade pip
python -m pip install -e ".[dev,web]"
```

Sau khi kích hoạt thành công, đầu dòng lệnh thường có tiền tố `(.venv)`. Lệnh cài `.[dev,web]` sẽ cài cả nhóm thư viện Web, trong đó có `uvicorn`. Nếu gặp lỗi `No module named uvicorn`, hãy kiểm tra đang dùng đúng Python của `.venv`, rồi chạy:

```cmd
python -m pip install -r requirements-web.txt
```

## 2. Tạo tài khoản Admin lần đầu

Trước lần chạy Web đầu tiên, cấu hình tài khoản quản trị bằng biến môi trường. Mật khẩu phải có ít nhất 12 ký tự:

Trong PowerShell, đặt hai biến môi trường trước lần khởi động Web đầu tiên:

```powershell
$env:PAYROLL_ADMIN_USERNAME = "admin"
$env:PAYROLL_ADMIN_PASSWORD = "ThayBangMatKhauManh!2026"
```

Nếu dùng **Command Prompt (CMD)**, dùng cú pháp:

```cmd
set "PAYROLL_ADMIN_USERNAME=admin"
set "PAYROLL_ADMIN_PASSWORD=ThayBangMatKhauManh!2026"
```

Thay mật khẩu ví dụ bằng mật khẩu riêng có ít nhất 12 ký tự. Các biến môi trường chỉ có hiệu lực trong cửa sổ terminal hiện tại; hãy chạy lệnh khởi động Web ở mục 3 trong **chính cửa sổ đó**. Không đưa mật khẩu thật vào README, mã nguồn hoặc commit Git.

Khi database chưa có Admin, ứng dụng sẽ tạo tài khoản này một lần. Khi đã có Admin, thay đổi hai biến môi trường không tự ghi đè mật khẩu hiện có. Quản trị viên có thể tạo tài khoản HR, Accountant, Employee và đặt lại mật khẩu trong mục **Tài khoản**.

Nếu không cấu hình `PAYROLL_SESSION_SECRET`, ứng dụng tự sinh và lưu secret cục bộ tại `output/.session_secret`. Khi triển khai trên máy chủ, nên đặt secret riêng dài tối thiểu 32 ký tự và chỉ bật cookie Secure khi dùng HTTPS:

```powershell
$env:PAYROLL_SESSION_SECRET = "chuoi-bi-mat-ngau-nhien-dai-hon-32-ky-tu"
$env:PAYROLL_COOKIE_SECURE = "true"
$env:PAYROLL_ALLOWED_HOSTS = "payroll.example.local,localhost,127.0.0.1"
```

Không chia sẻ file `.session_secret`, database hoặc thư mục `output` chứa dữ liệu bảng lương. `.env.example` chỉ là file tham khảo; project không tự nạp `.env`, hãy khai báo biến môi trường trong PowerShell hoặc qua môi trường triển khai.

## 3. Chạy Web

Sau khi cài đặt và tạo Admin:

```powershell
python -m uvicorn web_app:app --host 127.0.0.1 --port 8000
```

Mở <http://127.0.0.1:8000/login>. Đăng nhập bằng tài khoản Admin đã cấu hình. Dùng `Ctrl+C` trong terminal để dừng ứng dụng.

### Vai trò và quyền

| Vai trò | Quyền trong Web |
|---|---|
| Admin | Tạo phiếu lương, xem toàn bộ lịch sử/tệp, quản lý tài khoản, quản lý phiên bản chính sách và xem nhật ký bảo mật |
| HR | Tạo phiếu lương, xem lịch sử và tải PDF/ZIP của các batch |
| Accountant | Xem lịch sử và tải PDF/ZIP; không tạo batch |
| Employee | Chỉ xem phiếu lương gắn với mã nhân viên của chính tài khoản; không xem lịch sử chung |

Tài khoản Employee bắt buộc gắn với `employee_id` khớp chính xác mã nhân viên trong Excel và tên PDF. Một mã nhân viên chỉ được gắn với một tài khoản Employee. Ví dụ mã `E001` sẽ được phép truy cập `E001.pdf` hoặc `E001
 (Web).pdf`.

### Bảo vệ Web đã triển khai

- Session cookie có chữ ký, HttpOnly, SameSite=Lax, thời hạn 8 giờ; Secure có thể bật qua `PAYROLL_COOKIE_SECURE`.
- Mật khẩu được băm bằng PBKDF2-HMAC-SHA256 với salt ngẫu nhiên.
- Khóa đăng nhập tạm thời 15 phút sau 5 lần sai liên tiếp cho cùng tên tài khoản. Bộ đếm được lưu trong SQLite và xóa khi đăng nhập thành công; hiện chưa có giới hạn thử đăng nhập theo địa chỉ IP.
- Token CSRF được kiểm tra ở các thao tác POST: đăng nhập, đăng xuất, tạo batch, quản lý tài khoản và chính sách.
- Kiểm tra quyền ở route; Employee bị giới hạn theo mã nhân viên ở cả PDF và ZIP.
- Session cũ bị vô hiệu khi tài khoản đổi vai trò, mã nhân viên, trạng thái hoặc mật khẩu.
- Header chống cache, clickjacking, MIME sniffing, referrer leakage và Content Security Policy.
- Trusted Host giới hạn host mặc định là `localhost,127.0.0.1,testserver`; cấu hình `PAYROLL_ALLOWED_HOSTS` nếu dùng hostname khác.
- Admin xem được nhật ký sự kiện bảo mật như đăng nhập thành công, đăng xuất, tạo/cập nhật tài khoản, tạo chính sách và tải tệp. Các lần đăng nhập thất bại được lưu riêng trong bảng `login_attempts` để phục vụ khóa tài khoản, hiện chưa hiển thị như từng sự kiện trong trang nhật ký bảo mật.

> Web không nên public trực tiếp ra Internet. Cần HTTPS, reverse proxy, backup, phân quyền hệ điều hành, giám sát, kiểm thử tải và đánh giá bảo mật độc lập trước khi dùng cho dữ liệu nhân sự thật. Phân quyền Web không bảo vệ máy tính khỏi người có quyền truy cập trực tiếp vào file SQLite/PDF hoặc chạy CLI trên cùng máy.

## 4. Phiên bản chính sách tính lương

Mục **Chính sách** chỉ dành cho Admin. Mỗi chính sách lưu:

- Tên, mã chính sách và số phiên bản;
- Tháng bắt đầu/kết thúc hiệu lực;
- Tỷ lệ bảo hiểm, mức giảm trừ và các bậc thuế lũy tiến;
- Trạng thái `draft`, `active`, `archived` hoặc `illustrative`;
- Nguồn pháp lý/ghi chú xác minh và người tạo.

Chính sách mới mặc định ở trạng thái `draft`. Chỉ khi Admin chủ động tick xác nhận đã kiểm tra và kích hoạt thì chính sách mới được áp dụng trong khoảng hiệu lực. Không cho phép hai chính sách Active khác nhau có khoảng hiệu lực chồng lấn. Khi tạo phiên bản tiếp theo cùng tên, phiên bản trước được lưu lại; batch đã tạo vẫn giữ snapshot riêng trong SQLite.

Khi chọn chính sách cho một kỳ lương, ứng dụng ưu tiên phiên bản `active` có khoảng hiệu lực phù hợp. Nếu không có phiên bản `active`, ứng dụng vẫn có thể chọn phiên bản `archived` có khoảng hiệu lực bao phủ tháng đó để giữ khả năng tra cứu/chạy lại theo chính sách lịch sử. Chỉ khi không có phiên bản `active` hoặc `archived` phù hợp, ứng dụng mới dùng **Chính sách minh họa hiện tại**. Batch và trang chi tiết lưu/hiển thị snapshot cùng trạng thái chính sách; trạng thái `illustrative` không phải xác nhận đúng luật. Cần đối chiếu văn bản pháp luật và phê duyệt nội bộ bên ngoài phần mềm trước khi kích hoạt chính sách dùng thật.

Cấu hình nhập tại giao diện là JSON. Ví dụ cấu trúc:

```json
{
  "social_insurance_rate": "0.08",
  "health_insurance_rate": "0.015",
  "unemployment_insurance_rate": "0.01",
  "personal_deduction": "15500000",
  "dependent_deduction": "6200000",
  "tax_brackets": [
    ["10000000", "0.05"],
    ["30000000", "0.10"],
    ["60000000", "0.20"],
    ["100000000", "0.30"],
    ["Infinity", "0.35"]
  ]
}
```

Đây chỉ là ví dụ cấu trúc theo config của đồ án, không phải bảng mức thuế/bảo hiểm được khuyến nghị.

## 5. Chạy CLI

```powershell
python run.py
```

Mặc định dùng `samples/employees_sample.xlsx`, kỳ lương hiện tại và lưu PDF vào `output/YYYY-MM/`. Cấu hình bằng biến môi trường:

```powershell
$env:PAYROLL_INPUT_FILE = "D:\Payroll\employees.xlsx"
$env:PAYROLL_OUTPUT_DIR = "D:\Payroll\output"
$env:PAY_MONTH = "2026-11"
python run.py
```

Nếu kỳ lương đã có PDF CMD, chương trình **bỏ qua nhẹ nhàng**, không tạo batch mới, không ghi đè và trả mã thoát 0. Muốn chủ động thay thế batch CMD sau khi sao lưu:

```powershell
python run.py --force
```

`--force` chỉ thay batch PDF CMD của kỳ đã chọn và giữ nguyên PDF Web có hậu tố `(Web)`. CLI chạy trên máy cục bộ, không đi qua đăng nhập Web; chỉ người có quyền truy cập máy và source project mới được chạy CLI.

Theo cấu hình mặc định, CLI và Web dùng chung `output/payroll_history.sqlite3`, lưu người chạy, kỳ lương, policy ID/phiên bản và snapshot chính sách. Nếu đặt `PAYROLL_OUTPUT_DIR`, cần bảo đảm CLI và Web dùng cùng giá trị đường dẫn thì mới làm việc trên cùng một database. Đối với CLI, trường người chạy được ghi là `cli`.

## 6. Schema Excel

Dòng đầu tiên là tiêu đề. Cột bắt buộc:

`employee_id`, `full_name`, `department`, `position`, `base_salary`, `attendance_days`, `standard_days`, `bonus`, `allowance`, `penalty`.

`dependents` là cột tùy chọn, mặc định bằng 0. Tiền nhập dạng số, không thêm ký hiệu tiền tệ. Mã nhân viên phải duy nhất và chỉ gồm chữ, số, `_` hoặc `-`. File mẫu là dữ liệu giả lập.

## 7. Cấu trúc mã nguồn chính

| Đường dẫn | Trách nhiệm |
|---|---|
| `run.py` | CLI, policy snapshot và bỏ qua batch CMD đã tồn tại |
| `web_app.py` | FastAPI, đăng nhập, phân quyền, CSRF, upload/download |
| `history_store.py` | SQLite: batch, users, login lockout, audit events, history |
| `src/pdf_automation/config.py` | Cấu hình và tham số tính lương minh họa |
| `src/pdf_automation/policy_store.py` | Lưu/đọc phiên bản chính sách và snapshot |
| `src/pdf_automation/security.py` | PBKDF2 password hashing và helper vai trò |
| `src/pdf_automation/salary_calculator.py` | Tính lương và thuế theo cấu hình |
| `src/pdf_automation/report_service.py` | Kiểm tra và điều phối sinh PDF |
| `src/pdf_automation/pdf_generator.py` | Tạo phiếu lương PDF bằng ReportLab |
| `src/pdf_automation/excel_reader.py`, `validators.py` | Đọc và xác thực Excel |
| `templates/web/` | Giao diện đăng nhập, tạo lương, quản lý, lịch sử |
| `static/style.css` | CSS giao diện |
| `maintenance.py` | Xem trước/dọn file job quá hạn |
| `tests/` | Unit/integration tests |

## 8. Kiểm thử và lint

```powershell
python -m pytest -q
python -m ruff check src tests run.py web_app.py history_store.py maintenance.py
```

GitHub Actions chạy các lệnh cài đặt, pytest và Ruff tương ứng trên Ubuntu với Python 3.12. Nếu môi trường chưa có Ruff, cài bằng `python -m pip install -e ".[dev]"`.

## 9. Dọn file job cũ

Mặc định chỉ xem trước các job quá 30 ngày:

```powershell
python maintenance.py --retention-days 30
```

Sau khi xem danh sách, mới xác nhận xóa:

```powershell
python maintenance.py --retention-days 30 --apply
```

Metadata lịch sử SQLite vẫn được giữ. Nên sao lưu trước khi chạy lệnh xóa.

<<<<<<< HEAD
=======
## 10. Những giới hạn còn lại

- Chưa xác minh pháp lý các mức thuế, giảm trừ và bảo hiểm; chính sách minh họa không dùng cho payroll thật.
- Chưa mã hóa file Excel/PDF/database tại ổ đĩa; cần bảo vệ bằng quyền hệ điều hành và encryption-at-rest nếu có yêu cầu.
- Chưa có MFA, email reset password, đăng nhập SSO hoặc khôi phục tài khoản tự phục vụ.
- Cơ chế khóa đăng nhập được lưu trong SQLite và áp dụng theo tên tài khoản sau 5 lần sai liên tiếp; chưa có rate limit theo IP hoặc cấu hình giới hạn tại reverse proxy.
- Chưa thực hiện kiểm thử tải, pentest, triển khai HTTPS/reverse proxy thực tế, backup/restore diễn tập hoặc xác nhận vận hành production.
- Chưa kiểm thử trực tiếp trên Windows trong lần đóng gói này; cần chạy các lệnh cài đặt/test trên máy đích trước khi trình diễn.
