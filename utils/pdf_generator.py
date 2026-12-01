"""PDF generation for Tran Le payslips using ReportLab (A4 Landscape)."""

import os
import re
import secrets
import unicodedata
from functools import lru_cache
from pathlib import Path
from textwrap import wrap

from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.pdfencrypt import StandardEncryption
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfgen import canvas


_FONT_CANDIDATES = [
    (r"C:\Windows\Fonts\arial.ttf", r"C:\Windows\Fonts\arialbd.ttf"),
    ("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf", "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"),
    ("/System/Library/Fonts/Supplemental/Arial.ttf", "/System/Library/Fonts/Supplemental/Arial Bold.ttf"),
]


_PWD_ALPHABET = "ABCDEFGHJKLMNPQRSTUVWXYZ23456789"


def generate_pdf_password(length: int = 6) -> str:
    """Generate a cryptographically random 6-char password avoiding ambiguous 0/O/1/I."""
    return "".join(secrets.choice(_PWD_ALPHABET) for _ in range(length))


def _safe_filename_part(value) -> str:
    """Transliterate Vietnamese accents and strip unsafe path characters for portable filenames."""
    raw = str(value).replace("đ", "d").replace("Đ", "D")
    ascii_str = "".join(c for c in unicodedata.normalize("NFKD", raw) if not unicodedata.combining(c))
    cleaned = re.sub(r'[\\/:*?"<>|,\s]+', "_", ascii_str).strip("._")
    return cleaned or "unknown"


@lru_cache(maxsize=1)
def _get_fonts() -> tuple[str, str]:
    """Register a Unicode TTF font pair once, falling back to Helvetica."""
    # shortcut: uses OS Arial/DejaVuSans TTF, bundle a TTF in assets/ for minimal Linux containers
    for reg_path, bold_path in _FONT_CANDIDATES:
        if os.path.exists(reg_path) and os.path.exists(bold_path):
            pdfmetrics.registerFont(TTFont("VNFont", reg_path))
            pdfmetrics.registerFont(TTFont("VNFont-Bold", bold_path))
            return "VNFont", "VNFont-Bold"
    return "Helvetica", "Helvetica-Bold"


def get_safe(row, col, default=0):
    """Safely get value from DataFrame row or dict."""
    try:
        val = row[col]
        return default if val is None or val == "" else val
    except KeyError:
        return default


def create_payslip_pdf(row, output_dir, logo_path=None, company_config=None, pdf_password=None):
    """
    Generate a Tran Le payslip PDF (A4 landscape) for a single employee.
    """
    Path(output_dir).mkdir(parents=True, exist_ok=True)

    stt = str(get_safe(row, "STT", "")).strip()
    emp_no = str(row["EmployeeNumber"]).strip()
    name = str(row["Name"]).strip()
    period = str(row["PayrollPeriod"]).strip()
    department = str(get_safe(row, "Department", "")).strip()
    position = str(get_safe(row, "Position", "")).strip()

    stt_prefix = f"{int(stt):02d}_" if stt.isdigit() else ""
    filename = (
        f"PhieuLuong_{stt_prefix}{_safe_filename_part(emp_no)}_"
        f"{_safe_filename_part(name)}_{_safe_filename_part(period)}.pdf"
    )
    file_path = os.path.join(output_dir, filename)

    cfg = company_config or {}
    company_name = cfg.get("company_name") or "CÔNG TY CỔ PHẦN THIẾT BỊ ĐIỆN TRẦN LÊ"
    company_address = cfg.get("company_address") or ""
    footer_text = cfg.get("footer_text") or (
        "Chi tiết thu nhập, bảo hiểm và thuế TNCN trong kỳ lương được thể hiện ở trên "
        "(Thực lĩnh chuyển khoản được làm tròn đến hàng nghìn đồng). "
        "Vui lòng kiểm tra kỹ; nếu có thắc mắc hoặc sai sót, hãy liên hệ Phòng HCNS / Kế toán ngay."
    )
    document_id = cfg.get("document_id", "")
    effectivity_date = cfg.get("effectivity_date", "")

    font_reg, font_bold = _get_fonts()

    encrypt = None
    pwd = str(pdf_password).strip() if pdf_password is not None else ""
    if pwd:
        # shortcut: 128-bit encryption via built-in ReportLab, install pyaes for 256-bit AES
        encrypt = StandardEncryption(pwd, canPrint=1, canModify=0, canCopy=0, canAnnotate=0, strength=128)

    page = landscape(A4)
    c = canvas.Canvas(file_path, pagesize=page, encrypt=encrypt)
    width, height = page

    left = 25
    right = width - 25
    y = height - 32

    # ---------- HEADER ----------
    if logo_path and os.path.exists(logo_path):
        logo_w, logo_h = 115, 44
        c.drawImage(
            logo_path,
            (width - logo_w) / 2,
            y - logo_h,
            logo_w,
            logo_h,
            preserveAspectRatio=True,
            mask="auto",
        )
        y -= logo_h + 12

    c.setFont(font_bold, 12)
    c.drawCentredString(width / 2, y, company_name.upper())
    y -= 14

    if company_address:
        c.setFont(font_reg, 8.5)
        c.drawCentredString(width / 2, y, company_address)
        y -= 16
    else:
        y -= 4

    c.setFont(font_bold, 11)
    c.drawCentredString(width / 2, y, f"PHIẾU THANH TOÁN LƯƠNG — {period.upper()}")
    y -= 16

    # ---------- TOP EMPLOYEE & ATTENDANCE TABLE (4 rows x 2 cols) ----------
    row_h = 17
    table_top = y
    table_bottom = table_top - (row_h * 4)
    mid_x = (left + right) / 2

    c.rect(left, table_bottom, right - left, table_top - table_bottom)
    c.line(mid_x, table_bottom, mid_x, table_top)
    for r_i in range(1, 4):
        c.line(left, table_top - r_i * row_h, right, table_top - r_i * row_h)

    dept_pos = f"{department} — {position}" if (department and position) else (department or position)
    agreed_sal = float(get_safe(row, "AgreedSalary", 0))
    ins_sal = float(get_safe(row, "InsuranceSalary", 0))
    work_days = float(get_safe(row, "WorkDays", 0))
    std_days = float(get_safe(row, "StandardDays", 0))
    ot_days = float(get_safe(row, "OTDays", 0))
    dep_count = int(float(get_safe(row, "DependentsCount", 0)))
    dep_ded = float(get_safe(row, "DependentDeduction", 0))

    days_str = f"{work_days:g} / {std_days:g} công" if std_days > 0 else f"{work_days:g} công"
    dep_str = f"{dep_count} người ({dep_ded:,.0f} VNĐ)" if dep_count > 0 else "0 người"

    info_rows = [
        ("Mã nhân viên", emp_no, "Kỳ lương", period),
        ("Họ và tên", name, "Ngày công (Chính / Chuẩn)", days_str),
        ("Bộ phận / Chức vụ", dept_pos, "Số công làm thêm giờ", f"{ot_days:g} công"),
        ("Lương thỏa thuận / Đóng BHXH", f"{agreed_sal:,.0f} / {ins_sal:,.0f} VNĐ", "Người phụ thuộc", dep_str),
    ]

    for idx_r, (l_label, l_val, r_label, r_val) in enumerate(info_rows, start=1):
        row_y = table_top - idx_r * row_h + 4
        c.setFont(font_bold, 9)
        c.drawString(left + 8, row_y, l_label)
        c.drawString(mid_x + 8, row_y, r_label)
        c.setFont(font_reg, 9)
        c.drawString(left + 158, row_y, l_val)
        c.drawString(mid_x + 145, row_y, r_val)

    y = table_bottom - 18

    # ---------- EARNINGS & DEDUCTIONS TABLES ----------
    line_h = 18
    earnings_left = left
    earnings_right = mid_x - 10
    ded_left = mid_x + 10
    ded_right = right

    rows_earn = [
        ("1. Lương chính (theo ngày công)", float(get_safe(row, "MainSalary", 0)), False),
        ("   • Hỗ trợ Trang phục (đã gồm trong mục 1)", float(get_safe(row, "UniformAllowance", 0)), True),
        ("   • Hỗ trợ Ăn ca (đã gồm trong mục 1)", float(get_safe(row, "MealAllowance", 0)), True),
        ("2. Lương làm thêm giờ, tăng ca", float(get_safe(row, "OvertimePay", 0)), False),
        ("3. Thưởng KPI Dự án", float(get_safe(row, "ProjectKPI", 0)), False),
        ("4. Thưởng KPI Thương mại", float(get_safe(row, "CommercialKPI", 0)), False),
        ("5. Hỗ trợ Xăng xe", float(get_safe(row, "FuelAllowance", 0)), False),
        ("TỔNG THU NHẬP (1+2+3+4+5)", float(get_safe(row, "GrossIncome", 0)), False),
    ]

    family_deduction = float(get_safe(row, "PersonalDeduction", 0)) + dep_ded
    rows_ded = [
        ("BHXH người lao động (8%)", float(get_safe(row, "BHXH", 0))),
        ("BHYT người lao động (1.5%)", float(get_safe(row, "BHYT", 0))),
        ("BHTN người lao động (1%)", float(get_safe(row, "BHTN", 0))),
        ("Cộng bảo hiểm bắt buộc (10.5%)", float(get_safe(row, "TotalInsurance", 0))),
        ("Tổng thu nhập chịu thuế TNCN", float(get_safe(row, "AssessableIncome", 0))),
        ("Giảm trừ gia cảnh (Bản thân + NPT)", family_deduction),
        ("Thu nhập tính thuế TNCN", float(get_safe(row, "TaxableIncome", 0))),
        ("Thuế TNCN khấu trừ trong kỳ", float(get_safe(row, "PersonalIncomeTax", 0))),
        ("THỰC LĨNH CHUYỂN KHOẢN", float(get_safe(row, "NetPay", 0))),
    ]

    # ----- LEFT: EARNINGS BOX -----
    earn_height = line_h * (len(rows_earn) + 1)
    earn_bottom = y - earn_height
    c.rect(earnings_left, earn_bottom, earnings_right - earnings_left, earn_height)

    c.setFont(font_bold, 9.5)
    c.drawString(earnings_left + 6, y - line_h + 4, "I. CÁC KHOẢN THU NHẬP")
    c.drawRightString(earnings_right - 8, y - line_h + 4, "SỐ TIỀN (VNĐ)")
    c.line(earnings_left, y - line_h, earnings_right, y - line_h)

    y_e = y - line_h
    for label, amt, is_subitem in rows_earn:
        y_e -= line_h
        c.line(earnings_left, y_e, earnings_right, y_e)
        is_total = label.startswith("TỔNG THU NHẬP")
        c.setFont(font_bold if is_total else font_reg, 8.5 if is_subitem else 9.5)
        c.drawString(earnings_left + 6, y_e + 4, label)
        amt_str = f"({amt:,.0f})" if (is_subitem and amt > 0) else f"{amt:,.0f}"
        c.drawRightString(earnings_right - 8, y_e + 4, amt_str)

    c.line(earnings_right - 115, earn_bottom, earnings_right - 115, y)

    # ----- RIGHT: DEDUCTIONS & TAX BOX -----
    ded_height = line_h * (len(rows_ded) + 1)
    ded_bottom = y - ded_height
    c.rect(ded_left, ded_bottom, ded_right - ded_left, ded_height)

    c.setFont(font_bold, 9.5)
    c.drawString(ded_left + 6, y - line_h + 4, "II. BẢO HIỂM, THUẾ TNCN & THỰC LĨNH")
    c.drawRightString(ded_right - 8, y - line_h + 4, "SỐ TIỀN (VNĐ)")
    c.line(ded_left, y - line_h, ded_right, y - line_h)

    y_d = y - line_h
    bold_ded_labels = {
        "Cộng bảo hiểm bắt buộc (10.5%)",
        "Thuế TNCN khấu trừ trong kỳ",
        "THỰC LĨNH CHUYỂN KHOẢN",
    }
    for label, amt in rows_ded:
        y_d -= line_h
        c.line(ded_left, y_d, ded_right, y_d)
        is_bold = label in bold_ded_labels
        c.setFont(font_bold if is_bold else font_reg, 9.5)
        c.drawString(ded_left + 6, y_d + 4, label)
        c.drawRightString(ded_right - 8, y_d + 4, f"{amt:,.0f}")

    c.line(ded_right - 115, ded_bottom, ded_right - 115, y)

    # ---------- FOOTER & SIGNATURE ----------
    bottom_anchor = min(earn_bottom, ded_bottom) - 18

    c.setFont(font_reg, 8)
    text_y = bottom_anchor
    for line in wrap(footer_text, 68):
        c.drawString(earnings_left, text_y, line)
        text_y -= 11

    sig_y = bottom_anchor
    c.setFont(font_reg, 9)
    c.drawString(ded_left + 10, sig_y, "Người nhận lương:")

    sig_name_y = sig_y - 24
    c.setFont(font_bold, 9.5)
    c.drawCentredString(ded_left + 180, sig_name_y, name)
    underline_y = sig_name_y - 4
    c.line(ded_left + 80, underline_y, ded_left + 280, underline_y)

    c.setFont(font_reg, 7.5)
    c.drawCentredString(ded_left + 180, underline_y - 11, "(Ký, ghi rõ họ tên / Ngày)")

    c.setFont(font_reg, 7)
    if effectivity_date:
        c.drawString(left, 22, f"Ngày hiệu lực: {effectivity_date}")
    if document_id:
        c.drawRightString(right, 22, document_id)

    c.showPage()
    c.save()

    return file_path
