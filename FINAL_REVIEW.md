# PDF-Automation — Final Review 1.4.0

## Kết quả phiên cải thiện

Bản 1.4.0 được phát triển trên source `PDF-Automation-10-Review-v1_3_3.zip`. Các luồng nghiệp vụ Excel → tính lương → PDF và cơ chế lưu lịch sử/rollback được giữ lại; các phần mới tập trung vào tài khoản, phân quyền Web, quản lý chính sách phiên bản và an toàn khi chạy lại CLI.

## 1. Xác thực và quản lý tài khoản

**Đã triển khai**
- Đăng nhập/đăng xuất Web, tài khoản lưu trong SQLite.
- Mật khẩu băm PBKDF2-HMAC-SHA256, salt ngẫu nhiên riêng, tối thiểu 12 ký tự.
- Admin khởi tạo bằng `PAYROLL_ADMIN_USERNAME` và `PAYROLL_ADMIN_PASSWORD` khi database chưa có Admin.
- Admin tạo tài khoản, đặt vai trò, ánh xạ `employee_id` duy nhất (không cho hai tài khoản Employee dùng chung mã), khóa tài khoản và đặt lại mật khẩu.
- Session ký số, cookie HttpOnly/SameSite=Lax, hết hạn sau 8 giờ; hỗ trợ Secure cookie qua môi trường HTTPS.
- Session cũ bị vô hiệu khi đổi vai trò/mã nhân viên/trạng thái/mật khẩu.
- Sau 5 lần đăng nhập thất bại liên tiếp, tài khoản bị khóa tạm 15 phút.

## 2. Phân quyền

| Role | Quyền |
|---|---|
| Admin | Toàn quyền Web, user administration, policy administration, audit |
| HR | Tạo batch, xem lịch sử và tải PDF/ZIP |
| Accountant | Xem lịch sử và tải PDF/ZIP; không tạo batch |
| Employee | Chỉ xem và tải đúng PDF có mã nhân viên gắn với tài khoản |

Các route cần đăng nhập được bảo vệ bằng dependency kiểm tra role. Employee không truy cập lịch sử chung hoặc file của nhân viên khác.

## 3. Bảo vệ Web

**Đã triển khai**
- CSRF token cho các thao tác POST gồm login/logout, upload, user administration và policy administration.
- Security headers gồm no-cache, X-Frame-Options, X-Content-Type-Options, Referrer-Policy và Content-Security-Policy.
- TrustedHostMiddleware vẫn được giữ; host ngoài allowlist bị từ chối.
- Download PDF/ZIP có kiểm tra quyền; Employee được đóng gói ZIP riêng chỉ chứa phiếu lương của mình.
- Security audit lưu login/logout, tạo/sửa user và tạo policy version.

## 4. Payroll policy versioning

**Đã triển khai**
- Lưu policy id, version, tháng hiệu lực, tham số tính lương, trạng thái, ghi chú nguồn và người tạo trong SQLite.
- Policy mới mặc định `draft`; Admin có thể kích hoạt sau khi xác nhận đã xác minh.
- Chặn khoảng hiệu lực chồng lấn giữa các policy Active khác nhau.
- Phiên bản cùng tên tăng version; phiên bản trước được lưu lại và chuyển `archived` khi kích hoạt version mới.
- Mỗi batch Web/CLI lưu policy id, version và JSON snapshot cùng metadata của job.
- Nếu tháng lương không có policy Active phù hợp, hệ thống dùng config minh họa gốc và lưu trạng thái `illustrative`.

**Không tuyên bố đã xác minh pháp lý:** giá trị bảo hiểm, giảm trừ và bậc thuế cũ được giữ nguyên như mô hình minh họa. Admin phải đối chiếu văn bản có hiệu lực, đối tượng lao động và quy định doanh nghiệp trước khi kích hoạt policy dùng thật.

## 5. CLI: tránh báo lỗi khi kỳ đã có dữ liệu

Nếu kỳ lương đã có PDF CMD và người dùng không chọn `--force`, `run.py` in thông báo `SKIPPED`, trả mã 0 và giữ nguyên dữ liệu. Không tạo một history job thất bại giả. Tham số `--force` vẫn là hành động rõ ràng để thay batch CMD sau khi sao lưu, đồng thời giữ PDF Web.

## 6. Database và tương thích

- SQLite tự tạo bảng `users`, `login_attempts`, `security_events`, `payroll_policies`.
- Bảng `payroll_jobs` cũ được migration bổ sung `created_by`, `policy_id`, `policy_version`, `policy_snapshot`.
- Lịch sử batch hiện có vẫn đọc được; các batch cũ không có policy snapshot sẽ hiển thị `Không ghi nhận`.

## 7. Kiểm thử đã chạy trong môi trường xây dựng

- `python -m compileall -q .`: thành công.
- `python -m pytest -q`: 89 tests passed trong môi trường kiểm thử với thư mục dữ liệu tạm sạch, độc lập với database người dùng.
- Smoke CLI với workbook mẫu: 3 PDF được tạo; lần chạy thứ hai trả `SKIPPED` và không ghi đè.
- Bootstrap Admin bằng environment và migration của database lịch sử v1.3.x đã được kiểm tra.
- Ruff chưa chạy được do môi trường hiện tại chưa cài package `ruff` và không thể tải package trong môi trường build.
- Chưa chạy trực tiếp trên Windows; cần test lại trên máy người dùng.

## 8. Giới hạn chưa hoàn tất / không được đánh đồng với production-ready

- Chưa xác minh công thức thuế, bảo hiểm và giảm trừ theo văn bản pháp luật mới nhất.
- Chưa mã hóa PDF/Excel/SQLite tại ổ đĩa.
- Chưa MFA, SSO, email password recovery hoặc tự phục hồi tài khoản.
- Rate limit khóa theo username, chưa theo IP; chưa thử nghiệm reverse proxy.
- CLI chạy cục bộ không đi qua xác thực Web; quyền truy cập máy chủ và thư mục vẫn rất quan trọng.
- Chưa pentest, kiểm thử tải đồng thời, diễn tập backup/restore hoặc đánh giá production deployment.
- Không dùng dữ liệu lương thật cho đến khi hoàn tất legal review, bảo mật hạ tầng và phê duyệt nội bộ.
