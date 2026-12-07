"""PDF and Excel summary generation for Tran Le payslips (A4 Landscape)."""

import io
import os
import re
import secrets
import unicodedata
from functools import lru_cache
from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from reportlab.lib.colors import HexColor
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.pdfencrypt import StandardEncryption
from reportlab.lib.utils import ImageReader, simpleSplit
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfgen import canvas

from config.constants import BUNDLE_DIR

_FONT_CANDIDATES = [
    (str(BUNDLE_DIR / "assets" / "DejaVuSans.ttf"), str(BUNDLE_DIR / "assets" / "DejaVuSans-Bold.ttf")),
    (r"C:\Windows\Fonts\arial.ttf", r"C:\Windows\Fonts\arialbd.ttf"),
    (r"C:\Windows\Fonts\tahoma.ttf", r"C:\Windows\Fonts\tahomabd.ttf"),
    ("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf", "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"),
    ("/System/Library/Fonts/Supplemental/Arial.ttf", "/System/Library/Fonts/Supplemental/Arial Bold.ttf"),
]

_PWD_ALPHABET = "ABCDEFGHJKLMNPQRSTUVWXYZ23456789"

_C_TEXT = HexColor("#0f172a")
_C_MUTED = HexColor("#475569")
_C_BORDER_OUTER = HexColor("#64748b")
_C_BORDER_INNER = HexColor("#cbd5e1")
_C_HEADER_BG = HexColor("#f1f5f9")
_C_SUBTLE_BG = HexColor("#f8fafc")
_C_ACCENT_BG = HexColor("#fff7ed")
_C_ACCENT = HexColor("#ea580c")
_C_ACCENT_TEXT = HexColor("#9a3412")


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
    # shortcut: uses OS Arial/Tahoma/DejaVuSans TTF, place DejaVuSans.ttf in assets/ for minimal Linux containers
    for reg_path, bold_path in _FONT_CANDIDATES:
        if os.path.exists(reg_path) and os.path.exists(bold_path):
            pdfmetrics.registerFont(TTFont("VNFont", reg_path))
            pdfmetrics.registerFont(TTFont("VNFont-Bold", bold_path))
            return "VNFont", "VNFont-Bold"
    return "Helvetica", "Helvetica-Bold"


def has_unicode_pdf_font() -> bool:
    """Return True if a full Vietnamese Unicode TTF font was found on this machine."""
    return _get_fonts()[0] == "VNFont"


def get_safe(row, col, default=0):
    """Safely get value from DataFrame row or dict, treating None/blank/NaN as default."""
    try:
        val = row[col]
    except KeyError:
        return default
    if val is None:
        return default
    try:
        if val != val or val == "":
            return default
    except TypeError:
        return default
    return val


@lru_cache(maxsize=8)
def _load_logo(logo_path: str, mtime_ns: int) -> tuple[ImageReader, int, int]:
    _ = mtime_ns
    reader = ImageReader(logo_path)
    iw, ih = reader.getSize()
    return reader, iw, ih


def _fit_text(text: str, font_name: str, font_size: float, max_w: float) -> str:
    """Truncate text with an ellipsis only when its rendered point width exceeds max_w."""
    text = str(text or "")
    if max_w <= 0 or pdfmetrics.stringWidth(text, font_name, font_size) <= max_w:
        return text
    while text and pdfmetrics.stringWidth(text + "…", font_name, font_size) > max_w:
        text = text[:-1]
    return text.rstrip() + "…"


def _fill_rect(c, x: float, y: float, w: float, h: float, color: HexColor) -> None:
    c.saveState()
    c.setFillColor(color)
    c.rect(x, y, w, h, stroke=0, fill=1)
    c.restoreState()


def _draw_company_letterhead(
    c,
    *,
    left: float,
    right: float,
    top_y: float,
    logo_path: str | None,
    company_name: str,
    company_address: str,
    doc_title: str,
    font_reg: str,
    font_bold: str,
) -> float:
    """Draw horizontal [Logo | Company Name + Address] letterhead and centered document title."""
    width = left + right
    comp_upper = company_name.upper()
    c.setFillColor(_C_TEXT)

    logo_src = None
    draw_w, draw_h = 0.0, 0.0
    if logo_path and os.path.exists(logo_path):
        try:
            logo_src, iw, ih = _load_logo(logo_path, os.stat(logo_path).st_mtime_ns)
            if iw > 0 and ih > 0:
                scale = min(115.0 / iw, 36.0 / ih)
                draw_w, draw_h = iw * scale, ih * scale
        except Exception:
            logo_src = None
            draw_w, draw_h = 0.0, 0.0

    name_w = pdfmetrics.stringWidth(comp_upper, font_bold, 11.5)
    addr_w = pdfmetrics.stringWidth(company_address, font_reg, 8.5) if company_address else 0.0
    text_block_w = max(name_w, addr_w)

    block_h = max(draw_h, 30.0 if company_address else 18.0)
    gap = 18.0 if draw_w > 0 else 0.0
    total_lockup_w = draw_w + gap + text_block_w
    start_x = max(left, (width - total_lockup_w) / 2)

    if draw_w > 0:
        logo_y = top_y - (block_h + draw_h) / 2
        c.drawImage(
            logo_src,
            start_x,
            logo_y,
            draw_w,
            draw_h,
            preserveAspectRatio=True,
            mask="auto",
        )
        div_x = start_x + draw_w + 9.0
        c.saveState()
        c.setStrokeColor(_C_BORDER_INNER)
        c.setLineWidth(0.75)
        c.line(div_x, top_y - block_h + 3, div_x, top_y - 3)
        c.restoreState()

        text_x = start_x + draw_w + gap
        max_text_w = right - text_x
        if company_address:
            name_y = top_y - block_h / 2 + 3.5
            addr_y = name_y - 13.5
            c.setFillColor(_C_TEXT)
            c.setFont(font_bold, 11.5)
            c.drawString(text_x, name_y, _fit_text(comp_upper, font_bold, 11.5, max_text_w))
            c.setFillColor(_C_MUTED)
            c.setFont(font_reg, 8.5)
            c.drawString(text_x, addr_y, _fit_text(company_address, font_reg, 8.5, max_text_w))
        else:
            name_y = top_y - block_h / 2 - 4
            c.setFillColor(_C_TEXT)
            c.setFont(font_bold, 11.5)
            c.drawString(text_x, name_y, _fit_text(comp_upper, font_bold, 11.5, max_text_w))
    else:
        c.setFillColor(_C_TEXT)
        c.setFont(font_bold, 12)
        c.drawCentredString(width / 2, top_y - 11, comp_upper)
        if company_address:
            c.setFillColor(_C_MUTED)
            c.setFont(font_reg, 8.5)
            c.drawCentredString(width / 2, top_y - 25, company_address)

    title_y = top_y - block_h - 17
    c.setFillColor(_C_TEXT)
    c.setFont(font_bold, 12)
    c.drawCentredString(width / 2, title_y, doc_title)

    title_w = pdfmetrics.stringWidth(doc_title, font_bold, 12)
    rule_half = min(130.0, max(85.0, title_w * 0.42))
    c.saveState()
    c.setStrokeColor(_C_ACCENT)
    c.setLineWidth(1.3)
    c.line(width / 2 - rule_half, title_y - 5, width / 2 + rule_half, title_y - 5)
    c.restoreState()

    return title_y - 16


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
        "Vui lòng kiểm tra kỹ; nếu có thắc mắc hoặc sai sót, hãy liên hệ Phòng Kế toán ngay."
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
    y = _draw_company_letterhead(
        c,
        left=left,
        right=right,
        top_y=height - 26,
        logo_path=logo_path,
        company_name=company_name,
        company_address=company_address,
        doc_title=f"PHIẾU THANH TOÁN LƯƠNG — {period.upper()}",
        font_reg=font_reg,
        font_bold=font_bold,
    )

    # ---------- TOP EMPLOYEE & ATTENDANCE TABLE (4 rows x 2 cols) ----------
    row_h = 17.5
    table_top = y
    table_bottom = table_top - (row_h * 4)
    mid_x = (left + right) / 2
    l_label_w = 152
    r_label_w = 139

    _fill_rect(c, left, table_bottom, l_label_w, table_top - table_bottom, _C_SUBTLE_BG)
    _fill_rect(c, mid_x, table_bottom, r_label_w, table_top - table_bottom, _C_SUBTLE_BG)

    c.setStrokeColor(_C_BORDER_INNER)
    c.setLineWidth(0.55)
    c.line(left + l_label_w, table_bottom, left + l_label_w, table_top)
    c.line(mid_x + r_label_w, table_bottom, mid_x + r_label_w, table_top)
    for r_i in range(1, 4):
        c.line(left, table_top - r_i * row_h, right, table_top - r_i * row_h)

    c.setStrokeColor(_C_BORDER_OUTER)
    c.setLineWidth(0.85)
    c.rect(left, table_bottom, right - left, table_top - table_bottom)
    c.line(mid_x, table_bottom, mid_x, table_top)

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

    max_l_val_w = (mid_x - 8) - (left + l_label_w + 6)
    max_r_val_w = (right - 8) - (mid_x + r_label_w + 6)

    for idx_r, (l_label, l_val, r_label, r_val) in enumerate(info_rows, start=1):
        row_y = table_top - idx_r * row_h + 4.5
        c.setFillColor(_C_TEXT)
        c.setFont(font_bold, 9)
        c.drawString(left + 8, row_y, l_label)
        c.drawString(mid_x + 8, row_y, r_label)
        c.setFont(font_reg, 9)
        c.drawString(left + l_label_w + 6, row_y, _fit_text(l_val, font_reg, 9, max_l_val_w))
        c.drawString(mid_x + r_label_w + 6, row_y, _fit_text(r_val, font_reg, 9, max_r_val_w))

    y = table_bottom - 16

    # ---------- EARNINGS & DEDUCTIONS TABLES ----------
    line_h = 18
    earnings_left = left
    earnings_right = mid_x - 8
    ded_left = mid_x + 8
    ded_right = right
    amt_col_w = 115

    rows_earn = [
        ("1. Lương chính (theo ngày công)", float(get_safe(row, "MainSalary", 0)), False),
        ("   • Hỗ trợ Trang phục (đã gồm trong mục 1)", 0.0, True),
        ("   • Hỗ trợ Ăn ca (đã gồm trong mục 1)", 0.0, True),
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
    earn_w = earnings_right - earnings_left
    earn_height = line_h * (len(rows_earn) + 1)
    earn_bottom = y - earn_height
    _fill_rect(c, earnings_left, y - line_h, earn_w, line_h, _C_HEADER_BG)
    _fill_rect(c, earnings_left, earn_bottom, earn_w, line_h, _C_SUBTLE_BG)

    c.setFillColor(_C_TEXT)
    c.setFont(font_bold, 9.5)
    c.drawString(earnings_left + 7, y - line_h + 4.5, "I. CÁC KHOẢN THU NHẬP")
    c.drawRightString(earnings_right - 8, y - line_h + 4.5, "SỐ TIỀN (VNĐ)")

    c.setStrokeColor(_C_BORDER_INNER)
    c.setLineWidth(0.55)
    c.line(earnings_left, y - line_h, earnings_right, y - line_h)

    y_e = y - line_h
    max_earn_lbl_w = (earnings_right - amt_col_w) - earnings_left - 12
    for label, amt, is_subitem in rows_earn:
        y_e -= line_h
        c.line(earnings_left, y_e, earnings_right, y_e)
        is_total = label.startswith("TỔNG THU NHẬP")
        f_name = font_bold if is_total else font_reg
        f_size = 8.5 if is_subitem else 9.5
        c.setFillColor(_C_MUTED if is_subitem else _C_TEXT)
        c.setFont(f_name, f_size)
        c.drawString(earnings_left + 7, y_e + 4.5, _fit_text(label, f_name, f_size, max_earn_lbl_w))
        c.drawRightString(earnings_right - 8, y_e + 4.5, f"{amt:,.0f}")

    c.line(earnings_right - amt_col_w, earn_bottom, earnings_right - amt_col_w, y)
    c.setStrokeColor(_C_BORDER_OUTER)
    c.setLineWidth(0.85)
    c.rect(earnings_left, earn_bottom, earn_w, earn_height)

    # ----- RIGHT: DEDUCTIONS & TAX BOX -----
    ded_w = ded_right - ded_left
    ded_height = line_h * (len(rows_ded) + 1)
    ded_bottom = y - ded_height
    _fill_rect(c, ded_left, y - line_h, ded_w, line_h, _C_HEADER_BG)
    _fill_rect(c, ded_left, ded_bottom, ded_w, line_h, _C_ACCENT_BG)

    c.setFillColor(_C_TEXT)
    c.setFont(font_bold, 9.5)
    c.drawString(ded_left + 7, y - line_h + 4.5, "II. BẢO HIỂM, THUẾ TNCN & THỰC LĨNH")
    c.drawRightString(ded_right - 8, y - line_h + 4.5, "SỐ TIỀN (VNĐ)")

    c.setStrokeColor(_C_BORDER_INNER)
    c.setLineWidth(0.55)
    c.line(ded_left, y - line_h, ded_right, y - line_h)

    y_d = y - line_h
    max_ded_lbl_w = (ded_right - amt_col_w) - ded_left - 12
    bold_ded_labels = {
        "Cộng bảo hiểm bắt buộc (10.5%)",
        "Thuế TNCN khấu trừ trong kỳ",
        "THỰC LĨNH CHUYỂN KHOẢN",
    }
    for label, amt in rows_ded:
        y_d -= line_h
        c.line(ded_left, y_d, ded_right, y_d)
        is_net = label == "THỰC LĨNH CHUYỂN KHOẢN"
        is_bold = label in bold_ded_labels
        f_name = font_bold if is_bold else font_reg
        c.setFillColor(_C_ACCENT_TEXT if is_net else _C_TEXT)
        c.setFont(f_name, 9.5)
        c.drawString(ded_left + 7, y_d + 4.5, _fit_text(label, f_name, 9.5, max_ded_lbl_w))
        c.drawRightString(ded_right - 8, y_d + 4.5, f"{amt:,.0f}")

    c.line(ded_right - amt_col_w, ded_bottom, ded_right - amt_col_w, y)
    c.setStrokeColor(_C_BORDER_OUTER)
    c.setLineWidth(0.85)
    c.rect(ded_left, ded_bottom, ded_w, ded_height)

    # ---------- FOOTER & SIGNATURE ----------
    bottom_anchor = min(earn_bottom, ded_bottom) - 15
    text_y = bottom_anchor
    footer_max_w = earn_w

    emp_note = str(get_safe(row, "Note", "")).strip()
    if bool(get_safe(row, "PrintNote", False)) and emp_note:
        c.setFillColor(_C_TEXT)
        c.setFont(font_bold, 8.5)
        for line in simpleSplit(f"Ghi chú: {emp_note}", font_bold, 8.5, footer_max_w)[:3]:
            c.drawString(earnings_left, text_y, line)
            text_y -= 11
        text_y -= 3

    c.setFillColor(_C_MUTED)
    c.setFont(font_reg, 8)
    for line in simpleSplit(footer_text, font_reg, 8, footer_max_w)[:5]:
        c.drawString(earnings_left, text_y, line)
        text_y -= 10.5

    sig_cx = ded_left + ded_w * 0.55
    sig_y = bottom_anchor
    c.setFillColor(_C_TEXT)
    c.setFont(font_bold, 9)
    c.drawCentredString(sig_cx, sig_y, "Xác nhận của Người nhận lương")

    sig_name_y = sig_y - 26
    c.setFont(font_bold, 9.5)
    c.drawCentredString(sig_cx, sig_name_y, _fit_text(name, font_bold, 9.5, 220))
    underline_y = sig_name_y - 5
    c.setStrokeColor(_C_BORDER_INNER)
    c.setLineWidth(0.7)
    c.line(sig_cx - 95, underline_y, sig_cx + 95, underline_y)

    c.setFillColor(_C_MUTED)
    c.setFont(font_reg, 7.5)
    c.drawCentredString(sig_cx, underline_y - 11, "(Ký, ghi rõ họ tên / Ngày)")

    c.setFont(font_reg, 7.5)
    if effectivity_date:
        c.drawString(left, 20, f"Ngày hiệu lực: {effectivity_date}")
    if document_id:
        c.drawRightString(right, 20, document_id)

    c.showPage()
    c.save()

    return file_path


def _summarize_departments(df):
    """Aggregate payroll totals by department in sheet order, returning (summary_rows, tot_gross, tot_emp_ins, period)."""
    period = str(df["PayrollPeriod"].iloc[0]).strip() if not df.empty and "PayrollPeriod" in df.columns else ""
    work = df.copy()
    work["_dept"] = work["Department"].replace("", "Khối chung") if "Department" in work.columns else "Khối chung"
    for col in (
        "MainSalary", "OvertimePay", "ProjectKPI", "CommercialKPI", "FuelAllowance",
        "GrossIncome", "EmployerInsurance", "TotalInsurance", "PersonalIncomeTax", "NetPay",
    ):
        if col not in work.columns:
            work[col] = 0.0
    work["_bonus_ot"] = work["OvertimePay"] + work["ProjectKPI"] + work["CommercialKPI"] + work["FuelAllowance"]

    dept_order = list(dict.fromkeys(work["_dept"].tolist()))
    summary_rows = []
    for idx, dept_name in enumerate(dept_order, start=1):
        grp = work[work["_dept"] == dept_name]
        summary_rows.append((
            str(idx),
            str(dept_name),
            int(len(grp)),
            float(grp["MainSalary"].sum()),
            float(grp["_bonus_ot"].sum()),
            float(grp["GrossIncome"].sum()),
            float(grp["EmployerInsurance"].sum()),
            float(grp["TotalInsurance"].sum()),
            float(grp["PersonalIncomeTax"].sum()),
            float(grp["NetPay"].sum()),
            False,
        ))

    tot_gross = float(work["GrossIncome"].sum())
    tot_emp_ins = float(work["EmployerInsurance"].sum())
    summary_rows.append((
        "",
        "TỔNG CỘNG TOÀN CÔNG TY",
        int(len(work)),
        float(work["MainSalary"].sum()),
        float(work["_bonus_ot"].sum()),
        tot_gross,
        tot_emp_ins,
        float(work["TotalInsurance"].sum()),
        float(work["PersonalIncomeTax"].sum()),
        float(work["NetPay"].sum()),
        True,
    ))
    return summary_rows, tot_gross, tot_emp_ins, period


def create_summary_pdf(df, output_path: str, logo_path=None, company_config=None) -> str:
    """
    Generate an A4 Landscape Executive Summary PDF grouped by Department for Ban Giám Đốc.
    """
    Path(output_path).parent.mkdir(parents=True, exist_ok=True)
    cfg = company_config or {}
    company_name = cfg.get("company_name") or "CÔNG TY CỔ PHẦN THIẾT BỊ ĐIỆN TRẦN LÊ"
    company_address = cfg.get("company_address") or ""
    summary_rows, tot_gross, tot_emp_ins, period = _summarize_departments(df)

    font_reg, font_bold = _get_fonts()
    page = landscape(A4)
    c = canvas.Canvas(str(output_path), pagesize=page)
    width, height = page
    left, right = 25, width - 25

    col_specs = [
        ("STT", 26, "center"),
        ("Bộ phận / Văn phòng", 146, "left"),
        ("NS", 28, "center"),
        ("Lương chính", 84, "right"),
        ("Tăng ca & KPI", 84, "right"),
        ("Tổng thu nhập", 90, "right"),
        ("BH DN (21.5%)", 82, "right"),
        ("BH NLĐ (10.5%)", 82, "right"),
        ("Thuế TNCN", 75, "right"),
        ("Thực lĩnh CK", 95, "right"),
    ]

    def _draw_page_header() -> float:
        title_suffix = f" — {period.upper()}" if period else ""
        y_pos = _draw_company_letterhead(
            c,
            left=left,
            right=right,
            top_y=height - 26,
            logo_path=logo_path,
            company_name=company_name,
            company_address=company_address,
            doc_title=f"BÁO CÁO TỔNG HỢP QUỸ LƯƠNG THEO PHÒNG BAN{title_suffix}",
            font_reg=font_reg,
            font_bold=font_bold,
        )

        hdr_h = 20
        _fill_rect(c, left, y_pos - hdr_h, right - left, hdr_h, _C_HEADER_BG)
        c.setStrokeColor(_C_BORDER_OUTER)
        c.setLineWidth(0.8)
        c.rect(left, y_pos - hdr_h, right - left, hdr_h)
        c.setFillColor(_C_TEXT)
        c.setFont(font_bold, 8.5)
        x_cur = left
        c.setStrokeColor(_C_BORDER_INNER)
        c.setLineWidth(0.55)
        for label, w_col, _ in col_specs:
            c.drawCentredString(x_cur + w_col / 2, y_pos - hdr_h + 6, label)
            x_cur += w_col
            if x_cur < right - 1:
                c.line(x_cur, y_pos - hdr_h, x_cur, y_pos)
        return y_pos - hdr_h

    y = _draw_page_header()
    row_h = 18

    for row_tuple in summary_rows:
        if y - row_h < 95:
            c.showPage()
            y = _draw_page_header()
        stt_s, dept_s, cnt_i, main_s, ot_s, gross_s, dn_ins, nld_ins, pit_s, net_s, is_tot = row_tuple
        y -= row_h
        if is_tot:
            _fill_rect(c, left, y, right - left, row_h, _C_ACCENT_BG)
        c.setStrokeColor(_C_BORDER_OUTER if is_tot else _C_BORDER_INNER)
        c.setLineWidth(0.8 if is_tot else 0.55)
        c.rect(left, y, right - left, row_h)

        row_font = font_bold if is_tot else font_reg
        c.setFillColor(_C_ACCENT_TEXT if is_tot else _C_TEXT)
        c.setFont(row_font, 8.5)
        vals = [
            stt_s,
            _fit_text(dept_s, row_font, 8.5, col_specs[1][1] - 10),
            str(cnt_i),
            f"{main_s:,.0f}",
            f"{ot_s:,.0f}",
            f"{gross_s:,.0f}",
            f"{dn_ins:,.0f}",
            f"{nld_ins:,.0f}",
            f"{pit_s:,.0f}",
            f"{net_s:,.0f}",
        ]
        x_cur = left
        c.setStrokeColor(_C_BORDER_INNER)
        c.setLineWidth(0.55)
        for val_str, (_, w_col, align) in zip(vals, col_specs):
            if align == "center":
                c.drawCentredString(x_cur + w_col / 2, y + 5, val_str)
            elif align == "left":
                c.drawString(x_cur + 5, y + 5, val_str)
            else:
                c.drawRightString(x_cur + w_col - 5, y + 5, val_str)
            x_cur += w_col
            if x_cur < right - 1:
                c.line(x_cur, y, x_cur, y + row_h)

    y -= 18
    c.setFillColor(_C_TEXT)
    c.setFont(font_bold, 9.5)
    c.drawString(
        left,
        y,
        f"Tổng chi phí lương & bảo hiểm doanh nghiệp (Tổng thu nhập + BH DN 21.5%): {(tot_gross + tot_emp_ins):,.0f} VNĐ",
    )

    sig_y = y - 26
    if sig_y < 55:
        c.showPage()
        sig_y = height - 80
    sig_titles = ["Người lập biểu", "Kế toán trưởng", "Hành chính Nhân sự", "Giám đốc Công ty"]
    seg_w = (right - left) / 4
    for idx_s, title in enumerate(sig_titles):
        cx = left + seg_w * idx_s + seg_w / 2
        c.setFillColor(_C_TEXT)
        c.setFont(font_bold, 9)
        c.drawCentredString(cx, sig_y, title)
        c.setFillColor(_C_MUTED)
        c.setFont(font_reg, 7.5)
        c.drawCentredString(cx, sig_y - 12, "(Ký, ghi rõ họ tên)")

    c.showPage()
    c.save()
    return str(output_path)


def create_summary_excel_bytes(df, company_config=None) -> bytes:
    """Generate a formatted Excel (.xlsx) Executive Summary workbook grouped by Department."""
    cfg = company_config or {}
    company_name = cfg.get("company_name") or "CÔNG TY CỔ PHẦN THIẾT BỊ ĐIỆN TRẦN LÊ"
    company_address = cfg.get("company_address") or ""
    summary_rows, tot_gross, tot_emp_ins, period = _summarize_departments(df)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "TongHopQuyLuong"

    thin = Side(style="thin", color="CBD5E1")
    med = Side(style="thin", color="64748B")
    cell_border = Border(left=thin, right=thin, top=thin, bottom=thin)
    tot_border = Border(left=thin, right=thin, top=med, bottom=med)

    ws.append([company_name.upper()])
    ws["A1"].font = Font(name="Arial", size=12, bold=True, color="0F172A")
    if company_address:
        ws.append([company_address])
        ws["A2"].font = Font(name="Arial", size=10, color="475569")
    title_suffix = f" — {period.upper()}" if period else ""
    ws.append([f"BÁO CÁO TỔNG HỢP QUỸ LƯƠNG THEO PHÒNG BAN{title_suffix}"])
    title_row = ws.max_row
    ws.cell(row=title_row, column=1).font = Font(name="Arial", size=12, bold=True, color="9A3412")
    ws.append([])

    headers = [
        "STT", "Bộ phận / Văn phòng", "Nhân sự", "Lương chính", "Tăng ca & KPI",
        "Tổng thu nhập", "BH DN (21.5%)", "BH NLĐ (10.5%)", "Thuế TNCN", "Thực lĩnh CK",
    ]
    ws.append(headers)
    hdr_row = ws.max_row
    hdr_fill = PatternFill("solid", fgColor="F1F5F9")
    for col_i in range(1, len(headers) + 1):
        cell = ws.cell(row=hdr_row, column=col_i)
        cell.font = Font(name="Arial", size=10, bold=True, color="0F172A")
        cell.fill = hdr_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = cell_border

    tot_fill = PatternFill("solid", fgColor="FFF7ED")
    for row_tuple in summary_rows:
        stt_s, dept_s, cnt_i, main_s, ot_s, gross_s, dn_ins, nld_ins, pit_s, net_s, is_tot = row_tuple
        ws.append([
            int(stt_s) if stt_s.isdigit() else "",
            dept_s, cnt_i, main_s, ot_s, gross_s, dn_ins, nld_ins, pit_s, net_s,
        ])
        r_idx = ws.max_row
        for col_i in range(1, 11):
            cell = ws.cell(row=r_idx, column=col_i)
            cell.font = Font(
                name="Arial",
                size=10,
                bold=is_tot,
                color="9A3412" if is_tot else "0F172A",
            )
            cell.border = tot_border if is_tot else cell_border
            if is_tot:
                cell.fill = tot_fill
            if col_i in (1, 3):
                cell.alignment = Alignment(horizontal="center")
            elif col_i >= 4:
                cell.number_format = "#,##0"
                cell.alignment = Alignment(horizontal="right")

    ws.append([])
    ws.append([
        "",
        "Tổng chi phí lương & bảo hiểm doanh nghiệp (Tổng thu nhập + BH DN 21.5%):",
        "",
        tot_gross + tot_emp_ins,
    ])
    foot_r = ws.max_row
    ws.cell(row=foot_r, column=2).font = Font(name="Arial", size=10, bold=True)
    cost_cell = ws.cell(row=foot_r, column=4)
    cost_cell.font = Font(name="Arial", size=10, bold=True, color="9A3412")
    cost_cell.number_format = "#,##0"

    col_widths = [7, 34, 10, 16, 16, 17, 16, 16, 15, 17]
    for idx_c, width_val in enumerate(col_widths, start=1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(idx_c)].width = width_val

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()
