"""Application entry point. Run from the project root with: python run.py"""
import argparse
import logging
import sys
from pathlib import Path
from uuid import uuid4

PROJECT_ROOT = Path(__file__).resolve().parent
SRC_DIR = PROJECT_ROOT / "src"
if str(SRC_DIR) not in sys.path:
    sys.path.insert(0, str(SRC_DIR))

from pdf_automation.config import DEFAULT_LOG_DIR, get_input_path, get_output_dir, get_pay_month  # noqa: E402
from pdf_automation.excel_reader import read_employees  # noqa: E402
from pdf_automation.logger_config import configure_logging  # noqa: E402
from pdf_automation.report_service import process_payroll  # noqa: E402
from pdf_automation.policy_store import PayrollPolicyStore  # noqa: E402
from history_store import HistoryStore  # noqa: E402


def main() -> int:
    parser = argparse.ArgumentParser(description="Tạo phiếu lương PDF từ Excel.")
    parser.add_argument("--force", action="store_true", help="Thay thế batch PDF CMD của kỳ đã tồn tại; giữ lại PDF Web.")
    args = parser.parse_args()
    configure_logging(DEFAULT_LOG_DIR)
    logger = logging.getLogger(__name__)
    output_dir = get_output_dir()
    history = HistoryStore(output_dir / "payroll_history.sqlite3")
    job_id = uuid4().hex
    job_created = False
    employee_count = 0
    try:
        input_path, pay_month = get_input_path(), get_pay_month()
        logger.info("Input workbook: %s", input_path)
        logger.info("Pay month: %s", pay_month)
        existing_cli_pdfs = [path for path in (output_dir / pay_month).glob("*.pdf")
                             if not path.name.endswith(" (Web).pdf")]
        if existing_cli_pdfs and not args.force:
            message = (f"SKIPPED: Kỳ lương {pay_month} đã có {len(existing_cli_pdfs)} PDF CMD. "
                       "Dữ liệu hiện có được giữ nguyên; không tạo batch mới. "
                       "Dùng --force sau khi sao lưu nếu thực sự muốn thay thế.")
            logger.warning(message)
            print(message)
            return 0
        policy_store = PayrollPolicyStore(output_dir / "payroll_history.sqlite3")
        policy = policy_store.policy_for_month(pay_month)
        history.create_job(
            job_id=job_id,
            source_filename=input_path.name,
            pay_month=pay_month,
            output_dir=output_dir / pay_month,
            created_by="cli",
            policy_id=policy["policy_id"],
            policy_version=policy["version"],
            policy_snapshot=policy["snapshot"],
        )
        job_created = True
        frame = read_employees(input_path)
        employee_count = len(frame)
        paths = process_payroll(frame, pay_month, output_dir, policy["payroll_config"], force=args.force)
        history.update_success(
            job_id=job_id,
            employee_count=employee_count,
            pdf_filenames=[path.name for path in paths],
        )
        history.add_event(job_id, "cli_run", "Xử lý bằng CMD/CLI")
        print(f"Success: generated {len(paths)} PDF(s) in: {paths[0].parent}")
        print(f"History saved to: {output_dir / 'payroll_history.sqlite3'}")
        return 0
    except Exception as exc:
        logger.exception("Payroll run failed: %s", exc)
        if job_created:
            try:
                history.update_failure(job_id=job_id, error_message=str(exc))
                history.add_event(job_id, "cli_run", "Xử lý bằng CMD/CLI thất bại")
            except Exception:
                logger.exception("Could not update CLI history for job %s", job_id)
        print(f"ERROR: {exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
