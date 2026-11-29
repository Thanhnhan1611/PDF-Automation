"""Local FastAPI web interface for PDF-Automation with persistent history."""
from __future__ import annotations

import logging
import os
import hmac
import secrets
import json
from io import BytesIO
import re
import shutil
import sys
import zipfile
from datetime import date
from pathlib import Path
from uuid import uuid4

from fastapi import FastAPI, File, Form, HTTPException, Request, UploadFile, Depends
from fastapi.responses import FileResponse, HTMLResponse, StreamingResponse, RedirectResponse
from fastapi.staticfiles import StaticFiles
from fastapi.templating import Jinja2Templates
from starlette.concurrency import run_in_threadpool
from starlette.middleware.trustedhost import TrustedHostMiddleware
from starlette.middleware.sessions import SessionMiddleware

APP_DIR = Path(__file__).resolve().parent
SRC_DIR = APP_DIR / "src"
if str(SRC_DIR) not in sys.path:
    sys.path.insert(0, str(SRC_DIR))

from pdf_automation.config import DEFAULT_OUTPUT_DIR  # noqa: E402
from pdf_automation.excel_reader import read_employees  # noqa: E402
from pdf_automation.report_service import process_payroll, validate_pay_month  # noqa: E402
from history_store import HistoryStore  # noqa: E402
from pdf_automation.policy_store import PayrollPolicyStore  # noqa: E402
from pdf_automation.security import ROLE_LABELS  # noqa: E402

logger = logging.getLogger(__name__)

TEMPLATE_DIR = APP_DIR / "templates" / "web"
STATIC_DIR = APP_DIR / "static"
OUTPUT_ROOT = Path(os.getenv("PAYROLL_OUTPUT_DIR", str(DEFAULT_OUTPUT_DIR))).expanduser().resolve()
JOB_ROOT = OUTPUT_ROOT / "web_jobs"
HISTORY_DB = OUTPUT_ROOT / "payroll_history.sqlite3"
MAX_UPLOAD_BYTES = 10 * 1024 * 1024
JOB_ID_PATTERN = re.compile(r"^[a-f0-9]{32}$")
PDF_NAME_PATTERN = re.compile(r"^[A-Za-z0-9_() -]{1,120}\.pdf$")
history = HistoryStore(HISTORY_DB)
policy_store = PayrollPolicyStore(HISTORY_DB)
history.ensure_bootstrap_admin(os.getenv("PAYROLL_ADMIN_USERNAME"), os.getenv("PAYROLL_ADMIN_PASSWORD"))


def _session_secret() -> str:
    configured = os.getenv("PAYROLL_SESSION_SECRET")
    if configured:
        if len(configured) < 32:
            raise RuntimeError("PAYROLL_SESSION_SECRET phải có ít nhất 32 ký tự.")
        return configured
    OUTPUT_ROOT.mkdir(parents=True, exist_ok=True)
    secret_path = OUTPUT_ROOT / ".session_secret"
    if not secret_path.exists():
        secret_path.write_text(secrets.token_urlsafe(48), encoding="utf-8")
        try:
            secret_path.chmod(0o600)
        except OSError:
            pass
    return secret_path.read_text(encoding="utf-8").strip()

app = FastAPI(
    title="PDF-Automation",
    description="Tạo phiếu lương PDF từ Excel và lưu lịch sử xử lý cục bộ.",
    version="1.4.0",
)
app.add_middleware(
    SessionMiddleware,
    secret_key=_session_secret(),
    session_cookie="payroll_session",
    same_site="lax",
    https_only=os.getenv("PAYROLL_COOKIE_SECURE", "false").lower() == "true",
    max_age=8 * 60 * 60,
)
allowed_hosts = [host.strip() for host in os.getenv("PAYROLL_ALLOWED_HOSTS", "localhost,127.0.0.1,testserver").split(",") if host.strip()]
app.add_middleware(TrustedHostMiddleware, allowed_hosts=allowed_hosts)

@app.middleware("http")
async def add_security_headers(request: Request, call_next):
    response = await call_next(request)
    response.headers["Cache-Control"] = "no-store, max-age=0"
    response.headers["Pragma"] = "no-cache"
    response.headers["X-Frame-Options"] = "DENY"
    response.headers["X-Content-Type-Options"] = "nosniff"
    response.headers["Referrer-Policy"] = "no-referrer"
    response.headers["Content-Security-Policy"] = "default-src 'self'; img-src 'self' data:; style-src 'self' 'unsafe-inline'; script-src 'self' 'unsafe-inline'; base-uri 'self'; form-action 'self'; frame-ancestors 'none'"
    return response

app.mount("/static", StaticFiles(directory=str(STATIC_DIR)), name="static")
templates = Jinja2Templates(directory=str(TEMPLATE_DIR))


def _csrf_token(request: Request) -> str:
    token = request.session.get("csrf_token")
    if not token:
        token = secrets.token_urlsafe(32)
        request.session["csrf_token"] = token
    return token


def _check_csrf(request: Request, supplied: str) -> None:
    expected = request.session.get("csrf_token", "")
    if not expected or not supplied or not hmac.compare_digest(expected, supplied):
        raise HTTPException(status_code=403, detail="CSRF token không hợp lệ hoặc đã hết hạn.")


def current_user(request: Request) -> dict:
    user_id = request.session.get("user_id")
    user = history.get_user(int(user_id)) if user_id else None
    if user is None or not user["is_active"] or request.session.get("session_version") != user["session_version"]:
        request.session.clear()
        raise HTTPException(status_code=303, headers={"Location": "/login"})
    return user


def require_roles(*roles: str):
    async def dependency(user: dict = Depends(current_user)) -> dict:
        if user["role"] not in roles:
            raise HTTPException(status_code=403, detail="Bạn không có quyền thực hiện thao tác này.")
        return user
    return dependency


ALL_PAYROLL_ROLES = ("admin", "hr", "accountant")
GENERATION_ROLES = ("admin", "hr")


def _render(request: Request, template: str, context: dict, status_code: int = 200) -> HTMLResponse:
    return templates.TemplateResponse(
        request=request,
        name=template,
        context={"request": request, "csrf_token": _csrf_token(request),
                 "current_user": (history.get_user(int(request.session["user_id"]))
                                  if request.session.get("user_id") else None), **context},
        status_code=status_code,
    )


def _render_home(request: Request, *, error: str | None = None, result: dict | None = None,
                 pay_month: str | None = None, status_code: int = 200) -> HTMLResponse:
    return _render(request, "index.html", {
        "error": error,
        "result": result,
        "pay_month": pay_month or date.today().strftime("%Y-%m"),
    }, status_code)


@app.get("/login", response_class=HTMLResponse, name="login_page")
async def login_page(request: Request) -> HTMLResponse:
    return _render(request, "login.html", {"error": None})


@app.post("/login", response_class=HTMLResponse, name="login")
async def login(request: Request, username: str = Form(...), password: str = Form(...),
                csrf_token: str = Form(...)) -> HTMLResponse:
    _check_csrf(request, csrf_token)
    username = username.strip()
    if len(username) > 40 or len(password) > 128:
        return _render(request, "login.html", {"error": "Thông tin đăng nhập không hợp lệ."}, 401)
    if await run_in_threadpool(history.login_is_locked, username):
        return _render(request, "login.html", {"error": "Tài khoản tạm khóa 15 phút sau 5 lần đăng nhập thất bại."}, 429)
    user = await run_in_threadpool(history.authenticate_user, username, password)
    if user is None:
        await run_in_threadpool(history.record_login_failure, username)
        return _render(request, "login.html", {"error": "Tên đăng nhập hoặc mật khẩu không đúng, hoặc tài khoản đã bị khóa."}, 401)
    await run_in_threadpool(history.clear_login_failures, username)
    await run_in_threadpool(history.add_security_event, user["username"], "login_success", user["username"], "Đăng nhập thành công")
    request.session.clear()
    request.session["user_id"] = user["user_id"]
    request.session["session_version"] = user["session_version"]
    request.session["csrf_token"] = secrets.token_urlsafe(32)
    if user["role"] == "employee":
        return RedirectResponse("/my-payslips", status_code=303)
    if user["role"] == "accountant":
        return RedirectResponse("/history", status_code=303)
    return RedirectResponse("/", status_code=303)


@app.post("/logout", name="logout")
async def logout(request: Request, csrf_token: str = Form(...),
                 user: dict = Depends(current_user)) -> RedirectResponse:
    _check_csrf(request, csrf_token)
    await run_in_threadpool(history.add_security_event, user["username"], "logout", user["username"], "Đăng xuất")
    request.session.clear()
    return RedirectResponse("/login", status_code=303)


@app.get("/", response_class=HTMLResponse, name="home")
async def home(request: Request, user: dict = Depends(require_roles(*GENERATION_ROLES))) -> HTMLResponse:
    return _render_home(request)


@app.get("/health", name="health")
async def health() -> dict[str, str]:
    return {"status": "ok", "service": "PDF-Automation", "history": "sqlite", "version": "1.4.0"}


@app.get("/history", response_class=HTMLResponse, name="history_page")
async def history_page(request: Request, user: dict = Depends(require_roles(*ALL_PAYROLL_ROLES))) -> HTMLResponse:
    jobs = await run_in_threadpool(history.list_jobs, 100)
    return _render(request, "history.html", {"jobs": jobs})


@app.get("/history/{job_id}", response_class=HTMLResponse, name="history_detail")
async def history_detail(request: Request, job_id: str,
                         user: dict = Depends(require_roles(*ALL_PAYROLL_ROLES))) -> HTMLResponse:
    if not JOB_ID_PATTERN.fullmatch(job_id):
        raise HTTPException(status_code=404, detail="Không tìm thấy lịch sử xử lý.")
    job = await run_in_threadpool(history.get_job, job_id)
    if job is None:
        raise HTTPException(status_code=404, detail="Không tìm thấy lịch sử xử lý.")
    web_job_dir = JOB_ROOT / job_id
    shared_output_dir = Path(job["output_dir"]).resolve()
    job["files_available"] = bool(job["pdf_filenames"]) and all(
        (shared_output_dir / name).is_file() for name in job["pdf_filenames"]
    )
    if not job["files_available"] and web_job_dir.is_dir():
        job["files_available"] = any(
            (web_job_dir / "pdfs" / job["pay_month"] / name).is_file()
            for name in job["pdf_filenames"]
        )
    return _render(request, "history_detail.html", {"job": job})


@app.get("/my-payslips", response_class=HTMLResponse, name="my_payslips")
async def my_payslips(request: Request,
                      user: dict = Depends(require_roles("employee"))) -> HTMLResponse:
    employee_id = user.get("employee_id")
    jobs = await run_in_threadpool(history.list_jobs, 500)
    own_jobs = []
    for job in jobs:
        own_files = [name for name in job["pdf_filenames"]
                     if name == f"{employee_id}.pdf" or name == f"{employee_id} (Web).pdf"]
        if own_files:
            job["own_files"] = own_files
            own_jobs.append(job)
    return _render(request, "my_payslips.html", {"jobs": own_jobs, "employee_id": employee_id})


@app.get("/admin/users", response_class=HTMLResponse, name="admin_users")
async def admin_users(request: Request,
                      user: dict = Depends(require_roles("admin"))) -> HTMLResponse:
    return _render(request, "users.html", {"users": await run_in_threadpool(history.list_users),
                                               "roles": ROLE_LABELS, "error": None, "message": None})


@app.post("/admin/users", response_class=HTMLResponse, name="create_user")
async def create_user(request: Request, username: str = Form(...), password: str = Form(...),
                      role: str = Form(...), employee_id: str = Form(""), csrf_token: str = Form(...),
                      user: dict = Depends(require_roles("admin"))) -> HTMLResponse:
    _check_csrf(request, csrf_token)
    error = None
    try:
        await run_in_threadpool(history.create_user, username, password, role,
                                employee_id or None)
        await run_in_threadpool(history.add_security_event, user["username"], "user_created", username, f"Vai trò: {role}")
        message = "Đã tạo tài khoản mới."
    except ValueError as exc:
        message, error = None, str(exc)
    except Exception:
        message, error = None, "Không thể tạo tài khoản (có thể tên đăng nhập đã tồn tại)."
    return _render(request, "users.html", {"users": await run_in_threadpool(history.list_users),
        "roles": ROLE_LABELS, "error": error, "message": message if not error else None})


@app.post("/admin/users/{user_id}/update", response_class=HTMLResponse, name="update_user")
async def update_user(request: Request, user_id: int, role: str = Form(...),
                      employee_id: str = Form(""), is_active: str | None = Form(None),
                      new_password: str = Form(""), csrf_token: str = Form(...),
                      user: dict = Depends(require_roles("admin"))) -> HTMLResponse:
    _check_csrf(request, csrf_token)
    error = None
    try:
        if user_id == user["user_id"] and (is_active is None or role != "admin"):
            raise ValueError("Không thể khóa hoặc hạ quyền tài khoản Admin đang đăng nhập.")
        await run_in_threadpool(history.update_user, user_id, role=role,
                                employee_id=employee_id or None, is_active=is_active == "on",
                                new_password=new_password or None)
        await run_in_threadpool(history.add_security_event, user["username"], "user_updated", str(user_id), f"Vai trò: {role}; active: {is_active == 'on'}")
        message = "Đã cập nhật tài khoản."
    except ValueError as exc:
        message, error = None, str(exc)
    return _render(request, "users.html", {"users": await run_in_threadpool(history.list_users),
        "roles": ROLE_LABELS, "error": error, "message": message if not error else None})


@app.get("/admin/policies", response_class=HTMLResponse, name="admin_policies")
async def admin_policies(request: Request,
                         user: dict = Depends(require_roles("admin"))) -> HTMLResponse:
    return _render(request, "policies.html", {"policies": await run_in_threadpool(policy_store.list_policies),
                                                  "error": None, "message": None})


@app.post("/admin/policies", response_class=HTMLResponse, name="create_policy")
async def create_policy(request: Request, name: str = Form(...), effective_from: str = Form(...),
                        effective_to: str = Form(""), config_json: str = Form(...),
                        source_notes: str = Form(...), activate: str | None = Form(None),
                        csrf_token: str = Form(...), user: dict = Depends(require_roles("admin"))) -> HTMLResponse:
    _check_csrf(request, csrf_token)
    error = None
    try:
        config_data = json.loads(config_json)
        await run_in_threadpool(policy_store.create_policy, name=name,
            effective_from=effective_from, effective_to=effective_to or None,
            config_data=config_data, source_notes=source_notes,
            created_by=user["username"], activate=activate == "on")
        await run_in_threadpool(history.add_security_event, user["username"], "policy_created", name, f"Hiệu lực: {effective_from} – {effective_to or 'vô thời hạn'}; activate: {activate == 'on'}")
        message = "Đã lưu phiên bản chính sách mới."
    except (ValueError, KeyError, TypeError, json.JSONDecodeError) as exc:
        error, message = str(exc), None
    return _render(request, "policies.html", {"policies": await run_in_threadpool(policy_store.list_policies),
                                                  "error": error, "message": message})


@app.get("/admin/audit", response_class=HTMLResponse, name="admin_audit")
async def admin_audit(request: Request,
                      user: dict = Depends(require_roles("admin"))) -> HTMLResponse:
    events = await run_in_threadpool(history.list_security_events, 200)
    return _render(request, "audit.html", {"events": events})


@app.post("/generate", response_class=HTMLResponse, name="generate")
async def generate(request: Request,
                   workbook: UploadFile = File(..., description="Excel workbook (.xlsx)"),
                   pay_month: str = Form(..., description="Payroll month in YYYY-MM format"),
                   csrf_token: str = Form(...),
                   user: dict = Depends(require_roles(*GENERATION_ROLES))) -> HTMLResponse:
    _check_csrf(request, csrf_token)
    original_name = Path(workbook.filename or "employees.xlsx").name
    if Path(original_name).suffix.lower() != ".xlsx":
        await workbook.close()
        return _render_home(request, error="Vui lòng tải lên file Excel định dạng .xlsx.",
                            pay_month=pay_month, status_code=400)
    try:
        validate_pay_month(pay_month)
    except ValueError:
        await workbook.close()
        return _render_home(request, error="Kỳ lương không hợp lệ. Hãy chọn tháng theo định dạng YYYY-MM.",
                            pay_month=pay_month, status_code=400)

    content = await workbook.read(MAX_UPLOAD_BYTES + 1)
    await workbook.close()
    if not content:
        return _render_home(request, error="File Excel đang rỗng.", pay_month=pay_month, status_code=400)
    if len(content) > MAX_UPLOAD_BYTES:
        return _render_home(request, error="File Excel vượt quá giới hạn 10 MB.", pay_month=pay_month, status_code=413)

    job_id = uuid4().hex
    job_dir = JOB_ROOT / job_id
    staging_output_dir = job_dir / "generated"
    shared_output_dir = OUTPUT_ROOT / pay_month
    canonical_output_dir = job_dir / "published"
    upload_path = job_dir / "uploaded_workbook.xlsx"
    zip_path = job_dir / "salary_slips.zip"
    job_created = False
    published_targets: list[Path] = []
    publication_backups: dict[Path, Path] = {}
    publication_committed = False
    try:
        policy = await run_in_threadpool(policy_store.policy_for_month, pay_month)
        job_dir.mkdir(parents=True, exist_ok=False)
        upload_path.write_bytes(content)
        await run_in_threadpool(
            history.create_job,
            job_id=job_id,
            source_filename=original_name,
            pay_month=pay_month,
            output_dir=canonical_output_dir,
            created_by=user["username"],
            policy_id=policy["policy_id"],
            policy_version=policy["version"],
            policy_snapshot=policy["snapshot"],
        )
        job_created = True
        frame = await run_in_threadpool(read_employees, upload_path)
        employee_count = len(frame)
        generated_paths = await run_in_threadpool(
            process_payroll, frame, pay_month, staging_output_dir, policy["payroll_config"]
        )
        if not generated_paths:
            raise ValueError("Không có nhân viên hợp lệ để tạo phiếu lương.")

        shared_output_dir.mkdir(parents=True, exist_ok=True)
        canonical_output_dir.mkdir(parents=True, exist_ok=True)
        publish_dir = job_dir / "publish"
        publish_dir.mkdir(parents=True, exist_ok=True)
        staged_web_paths = []
        for generated_path in generated_paths:
            staged_web_path = publish_dir / f"{generated_path.stem} (Web).pdf"
            shutil.copy2(generated_path, staged_web_path)
            staged_web_paths.append(staged_web_path)

        with zipfile.ZipFile(zip_path, mode="w", compression=zipfile.ZIP_DEFLATED) as archive:
            for staged_path in staged_web_paths:
                archive.write(staged_path, arcname=staged_path.name)

        backup_dir = job_dir / "backups"
        backup_dir.mkdir(parents=True, exist_ok=True)
        for staged_path in staged_web_paths:
            canonical_path = canonical_output_dir / staged_path.name
            shutil.copy2(staged_path, canonical_path)
            target_path = shared_output_dir / staged_path.name
            if target_path.exists():
                backup_path = backup_dir / target_path.name
                shutil.copy2(target_path, backup_path)
                publication_backups[target_path] = backup_path
            os.replace(staged_path, target_path)
            published_targets.append(target_path)

        filenames = [path.name for path in published_targets]
        await run_in_threadpool(history.update_success, job_id=job_id,
                                employee_count=employee_count, pdf_filenames=filenames)
        publication_committed = True
        logger.info("Web job %s generated %d PDF files", job_id, len(published_targets))
        result = {"job_id": job_id, "count": len(published_targets), "files": filenames,
                  "zip_url": f"/download/{job_id}", "policy_status": policy["status"],
                  "policy_name": policy["name"], "policy_version": policy["version"]}
        return _render_home(request, result=result, pay_month=pay_month)
    except Exception as exc:
        logger.exception("Web payroll job %s failed", job_id)
        if not publication_committed:
            for target_path in reversed(published_targets):
                backup_path = publication_backups.get(target_path)
                if backup_path is not None and backup_path.is_file():
                    shutil.copy2(backup_path, target_path)
                else:
                    target_path.unlink(missing_ok=True)
        public_message = (
            str(exc)
            if isinstance(exc, (ValueError, FileNotFoundError))
            else "Đã xảy ra lỗi nội bộ khi xử lý. Hãy kiểm tra log của ứng dụng."
        )
        if job_created:
            try:
                await run_in_threadpool(
                    history.update_failure,
                    job_id=job_id,
                    error_message=public_message,
                )
            except Exception:
                logger.exception("Could not update failure history for job %s", job_id)
        shutil.rmtree(job_dir, ignore_errors=True)
        response_status = 400 if isinstance(exc, ValueError) else 500
        return _render_home(
            request,
            error=f"Không thể tạo phiếu lương: {public_message}",
            pay_month=pay_month,
            status_code=response_status,
        )
    finally:
        upload_path.unlink(missing_ok=True)


@app.get("/download/{job_id}", name="download_zip")
async def download_zip(job_id: str, user: dict = Depends(require_roles(*ALL_PAYROLL_ROLES, "employee"))) -> FileResponse:
    if not JOB_ID_PATTERN.fullmatch(job_id):
        raise HTTPException(status_code=404, detail="Không tìm thấy tệp.")
    job = await run_in_threadpool(history.get_job, job_id)
    if job is None or job["status"] != "success":
        raise HTTPException(status_code=404, detail="Không tìm thấy tệp hoặc phiên đã hết hạn.")
    is_employee = user["role"] == "employee"
    own_names = [name for name in job["pdf_filenames"]
                 if name in {f"{user.get('employee_id')}.pdf", f"{user.get('employee_id')} (Web).pdf"}]
    if is_employee and not own_names:
        raise HTTPException(status_code=403, detail="Bạn chỉ được tải phiếu lương của chính mình.")
    await run_in_threadpool(history.add_event, job_id, "download_zip", "Tải file ZIP chứa phiếu lương" if not is_employee else "Nhân viên tải phiếu lương cá nhân")
    zip_path = JOB_ROOT / job_id / "salary_slips.zip"
    if zip_path.is_file() and not is_employee:
        os.utime(JOB_ROOT / job_id, None)
        return FileResponse(path=zip_path, media_type="application/zip", filename=f"salary-slips-{job_id[:8]}.zip")

    # CLI jobs store PDFs directly in the payroll-period folder, so package them on demand.
    output_dir = Path(job["output_dir"]).resolve()
    archive_buffer = BytesIO()
    included = 0
    with zipfile.ZipFile(archive_buffer, mode="w", compression=zipfile.ZIP_DEFLATED) as archive:
        for filename in (own_names if is_employee else job["pdf_filenames"]):
            if not PDF_NAME_PATTERN.fullmatch(filename):
                continue
            pdf_path = (output_dir / filename).resolve()
            if pdf_path.parent == output_dir and pdf_path.is_file():
                archive.write(pdf_path, arcname=filename)
                included += 1
    if included == 0:
        raise HTTPException(status_code=404, detail="Không tìm thấy PDF hoặc thư mục kết quả đã bị xóa.")
    archive_buffer.seek(0)
    return StreamingResponse(archive_buffer, media_type="application/zip", headers={
        "Content-Disposition": f'attachment; filename="salary-slips-{job_id[:8]}.zip"'
    })


@app.get("/download/{job_id}/{filename}", name="download_pdf")
async def download_pdf(job_id: str, filename: str,
                       user: dict = Depends(require_roles(*ALL_PAYROLL_ROLES, "employee"))) -> FileResponse:
    if not JOB_ID_PATTERN.fullmatch(job_id) or not PDF_NAME_PATTERN.fullmatch(filename):
        raise HTTPException(status_code=404, detail="Không tìm thấy tệp.")
    job = await run_in_threadpool(history.get_job, job_id)
    if job is None or job["status"] != "success" or filename not in job["pdf_filenames"]:
        raise HTTPException(status_code=404, detail="Không tìm thấy phiên xử lý hoặc tệp.")
    if user["role"] == "employee" and filename not in {
        f"{user.get('employee_id')}.pdf", f"{user.get('employee_id')} (Web).pdf"
    }:
        raise HTTPException(status_code=403, detail="Bạn chỉ được tải phiếu lương của chính mình.")
    try:
        pay_month = validate_pay_month(str(job["pay_month"]))
    except (KeyError, ValueError):
        raise HTTPException(status_code=404, detail="Không tìm thấy tệp.") from None
    output_dir = Path(job["output_dir"]).resolve()
    pdf_path = (output_dir / filename).resolve()
    if pdf_path.parent != output_dir or not pdf_path.is_file():
        web_job_dir = JOB_ROOT / job_id
        legacy_path = web_job_dir / "pdfs" / pay_month / filename
        pdf_path = legacy_path if legacy_path.is_file() else pdf_path
    if not pdf_path.is_file():
        raise HTTPException(status_code=404, detail="Không tìm thấy tệp hoặc phiên đã hết hạn.")
    await run_in_threadpool(history.add_event, job_id, "download_pdf", f"Tải PDF: {filename}")
    job_dir = JOB_ROOT / job_id
    if job_dir.is_dir():
        os.utime(job_dir, None)
    return FileResponse(path=pdf_path, media_type="application/pdf", filename=filename)
