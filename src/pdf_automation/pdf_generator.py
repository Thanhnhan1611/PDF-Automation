"""Generate salary-slip PDFs with ReportLab."""

import logging
import os
import re
import tempfile
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path
from xml.sax.saxutils import escape

from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER, TA_RIGHT
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import mm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import (
    Paragraph,
    SimpleDocTemplate,
    Spacer,
    Table,
    TableStyle,
)

from .config import PROJECT_ROOT
from .models import SalaryResult
from .validators import validate_employee_id

logger = logging.getLogger(__name__)

NAVY = colors.HexColor("#203864")
LIGHT_BLUE = colors.HexColor("#EDF2F9")
BORDER = colors.HexColor("#D9DFEB")
GRAY = colors.HexColor("#536079")


def _register_fonts() -> tuple[str, str]:
    """Register bundled Unicode fonts, with Windows Arial as a fallback."""
    bundled_dir = Path(os.environ.get("PAYROLL_FONT_DIR", str(PROJECT_ROOT / "assets" / "fonts")))
    windows_font_dir = Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts"
    candidates = [
        (bundled_dir / "NotoSans-Regular.ttf", bundled_dir / "NotoSans-Bold.ttf", "NotoSans", "NotoSans-Bold"),
        (windows_font_dir / "arial.ttf", windows_font_dir / "arialbd.ttf", "ArialUnicode", "ArialUnicode-Bold"),
    ]

    registered = set(pdfmetrics.getRegisteredFontNames())
    for regular_path, bold_path, regular_name, bold_name in candidates:
        if regular_path.is_file() and bold_path.is_file():
            if regular_name not in registered:
                pdfmetrics.registerFont(TTFont(regular_name, str(regular_path)))
            if bold_name not in registered:
                pdfmetrics.registerFont(TTFont(bold_name, str(bold_path)))
            return regular_name, bold_name

    raise RuntimeError(
        "Không tìm thấy font Unicode. Hãy kiểm tra assets/fonts/NotoSans-Regular.ttf "
        "và assets/fonts/NotoSans-Bold.ttf, hoặc đặt PAYROLL_FONT_DIR tới thư mục chứa font."
    )

def _money(value: Decimal) -> str:
    rounded = value.quantize(Decimal("1"), rounding=ROUND_HALF_UP)
    return f"{rounded:,.0f}".replace(",", ".") + " ₫"


def _paragraph(text: str, style: ParagraphStyle) -> Paragraph:
    return Paragraph(escape(str(text)), style)


def generate_pdf(
    result: SalaryResult,
    pay_month: str,
    output_dir: Path,
) -> Path:
    """Generate one salary PDF and atomically replace the target file."""
    if not re.fullmatch(r"\d{4}-(0[1-9]|1[0-2])", str(pay_month)):
        raise ValueError("Kỳ lương phải có định dạng YYYY-MM, ví dụ 2026-10.")

    employee = result.employee
    try:
        validate_employee_id(employee.employee_id)
    except ValueError as exc:
        raise ValueError("Mã nhân viên không hợp lệ để tạo tên file PDF.") from exc

    output_dir = Path(output_dir)
    output_dir.mkdir(parents=True, exist_ok=True)
    target = output_dir / f"{employee.employee_id}.pdf"
    temp_path = None

    try:
        regular_font, bold_font = _register_fonts()

        styles = getSampleStyleSheet()
        title_style = ParagraphStyle(
            "SalaryTitle",
            parent=styles["Title"],
            fontName=bold_font,
            fontSize=20,
            leading=25,
            textColor=NAVY,
            alignment=TA_CENTER,
            spaceAfter=4,
        )
        subtitle_style = ParagraphStyle(
            "SalarySubtitle",
            parent=styles["Normal"],
            fontName=regular_font,
            fontSize=10,
            leading=14,
            textColor=GRAY,
            alignment=TA_CENTER,
            spaceAfter=14,
        )
        section_style = ParagraphStyle(
            "SectionHeading",
            parent=styles["Heading2"],
            fontName=bold_font,
            fontSize=11,
            leading=15,
            textColor=NAVY,
            spaceBefore=10,
            spaceAfter=5,
        )
        body_style = ParagraphStyle(
            "BodyVietnamese",
            parent=styles["Normal"],
            fontName=regular_font,
            fontSize=9,
            leading=13,
            textColor=colors.HexColor("#172033"),
        )
        bold_style = ParagraphStyle(
            "BoldVietnamese",
            parent=body_style,
            fontName=bold_font,
        )
        right_style = ParagraphStyle(
            "MoneyRight",
            parent=body_style,
            alignment=TA_RIGHT,
        )
        table_header_style = ParagraphStyle(
            "TableHeader",
            parent=body_style,
            fontName=bold_font,
            textColor=NAVY,
        )
        net_style = ParagraphStyle(
            "NetSalary",
            parent=body_style,
            fontName=bold_font,
            fontSize=15,
            leading=20,
            textColor=NAVY,
            alignment=TA_RIGHT,
        )

        story = [
            Spacer(1, 3 * mm),
            _paragraph("PHIẾU LƯƠNG", title_style),
            _paragraph(f"Kỳ lương: {pay_month}", subtitle_style),
            _paragraph("1. Thông tin nhân viên", section_style),
        ]

        info_rows = [
            ("Mã nhân viên", employee.employee_id),
            ("Họ và tên", employee.full_name),
            ("Phòng ban", employee.department),
            ("Chức vụ", employee.position),
            (
                "Ngày công / ngày chuẩn",
                f"{format(employee.attendance_days.normalize(), 'f')} / {format(employee.standard_days.normalize(), 'f')}",
            ),
            ("Người phụ thuộc", str(employee.dependents)),
        ]

        info_data = [
            [
                _paragraph(label, body_style),
                _paragraph(value, body_style),
            ]
            for label, value in info_rows
        ]

        info_table = Table(
            info_data,
            colWidths=[55 * mm, 115 * mm],
            hAlign="LEFT",
        )
        info_table.setStyle(
            TableStyle(
                [
                    ("BACKGROUND", (0, 0), (0, -1), LIGHT_BLUE),
                    ("GRID", (0, 0), (-1, -1), 0.5, BORDER),
                    ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                    ("LEFTPADDING", (0, 0), (-1, -1), 8),
                    ("RIGHTPADDING", (0, 0), (-1, -1), 8),
                    ("TOPPADDING", (0, 0), (-1, -1), 4),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
                ]
            )
        )
        story.append(info_table)

        earned_base = result.earned_base

        story.append(_paragraph("2. Thu nhập", section_style))

        income_rows = [
            ("Lương cơ bản theo ngày công", _money(earned_base)),
            ("Thưởng", _money(employee.bonus)),
            ("Phụ cấp", _money(employee.allowance)),
            ("TỔNG THU NHẬP", _money(result.gross_income)),
        ]

        story.append(
            _build_financial_table(
                income_rows,
                body_style,
                right_style,
                table_header_style,
                bold_font,
            )
        )

        story.append(_paragraph("3. Các khoản khấu trừ", section_style))

        deduction_rows = [
            ("Bảo hiểm xã hội", _money(result.social_insurance)),
            ("Bảo hiểm y tế", _money(result.health_insurance)),
            ("Bảo hiểm thất nghiệp", _money(result.unemployment_insurance)),
            ("Thu nhập tính thuế", _money(result.taxable_income)),
            ("Thuế thu nhập cá nhân", _money(result.personal_income_tax)),
            ("Khấu trừ khác / phạt", _money(employee.penalty)),
            ("TỔNG KHẤU TRỪ", _money(result.total_deductions)),
        ]

        story.append(
            _build_financial_table(
                deduction_rows,
                body_style,
                right_style,
                table_header_style,
                bold_font,
            )
        )

        story.append(Spacer(1, 8 * mm))

        net_table = Table(
            [
                [
                    _paragraph("THỰC LĨNH", table_header_style),
                    _paragraph(_money(result.net_salary), net_style),
                ]
            ],
            colWidths=[75 * mm, 95 * mm],
            hAlign="LEFT",
        )
        net_table.setStyle(
            TableStyle(
                [
                    ("BOX", (0, 0), (-1, -1), 1.5, NAVY),
                    ("BACKGROUND", (0, 0), (-1, -1), LIGHT_BLUE),
                    ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                    ("LEFTPADDING", (0, 0), (-1, -1), 10),
                    ("RIGHTPADDING", (0, 0), (-1, -1), 10),
                    ("TOPPADDING", (0, 0), (-1, -1), 12),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 12),
                ]
            )
        )
        story.append(net_table)
        story.append(Spacer(1, 4 * mm))

        signature_data = [
            [
                _paragraph("Người lập phiếu", bold_style),
                _paragraph("Người nhận lương", bold_style),
            ],
            [
                _paragraph("(Ký, ghi rõ họ tên)", body_style),
                _paragraph("(Ký, ghi rõ họ tên)", body_style),
            ],
        ]
        signature_table = Table(
            signature_data,
            colWidths=[85 * mm, 85 * mm],
            hAlign="LEFT",
            rowHeights=[6 * mm, 14 * mm],
        )
        signature_table.setStyle(
            TableStyle(
                [
                    ("ALIGN", (0, 0), (-1, -1), "CENTER"),
                    ("VALIGN", (0, 0), (-1, -1), "TOP"),
                ]
            )
        )
        story.append(signature_table)
        story.append(Spacer(1, 4 * mm))

        note_style = ParagraphStyle(
            "PayrollNote",
            parent=body_style,
            fontSize=7,
            leading=8.5,
            textColor=GRAY,
        )
        story.append(
            _paragraph(
                "Lưu ý: Các mức bảo hiểm, giảm trừ và biểu thuế phụ thuộc cấu hình "
                "của chương trình. Cần xác minh theo quy định áp dụng trước khi "
                "sử dụng cho bảng lương thực tế.",
                note_style,
            )
        )

        with tempfile.NamedTemporaryFile(
            prefix=f".{employee.employee_id}_",
            suffix=".pdf",
            dir=output_dir,
            delete=False,
        ) as temporary:
            temp_path = Path(temporary.name)

        document = SimpleDocTemplate(
            str(temp_path),
            pagesize=A4,
            rightMargin=20 * mm,
            leftMargin=20 * mm,
            topMargin=10 * mm,
            bottomMargin=10 * mm,
            title=f"Phieu luong {employee.employee_id} - {pay_month}",
            author="PDF-Automation",
        )
        document.build(story)

        with temp_path.open("rb") as pdf_file:
            if pdf_file.read(5) != b"%PDF-":
                raise RuntimeError(
                    f"Không tạo được PDF hợp lệ cho nhân viên {employee.employee_id}."
                )

        os.replace(temp_path, target)
        logger.info("Generated salary PDF: %s", target)
        return target

    except Exception:
        logger.exception(
            "Failed to generate PDF for employee %s",
            employee.employee_id,
        )
        raise

    finally:
        if temp_path and temp_path.exists():
            temp_path.unlink(missing_ok=True)


def _build_financial_table(
    rows,
    body_style,
    right_style,
    header_style,
    bold_font,
):
    data = [
        [
            _paragraph(label, header_style if index == len(rows) - 1 else body_style),
            _paragraph(amount, right_style),
        ]
        for index, (label, amount) in enumerate(rows)
    ]

    table = Table(
        data,
        colWidths=[105 * mm, 65 * mm],
        hAlign="LEFT",
    )
    table.setStyle(
        TableStyle(
            [
                ("GRID", (0, 0), (-1, -1), 0.5, BORDER),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("LEFTPADDING", (0, 0), (-1, -1), 8),
                ("RIGHTPADDING", (0, 0), (-1, -1), 8),
                ("TOPPADDING", (0, 0), (-1, -1), 6),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
                (
                    "BACKGROUND",
                    (0, len(rows) - 1),
                    (-1, len(rows) - 1),
                    LIGHT_BLUE,
                ),
                (
                    "LINEABOVE",
                    (0, len(rows) - 1),
                    (-1, len(rows) - 1),
                    1,
                    NAVY,
                ),
            ]
        )
    )
    return table