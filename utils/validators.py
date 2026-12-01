"""Validation functions for Tran Le payroll data and SMTP configuration"""

import re
import smtplib
from typing import List, Optional, Tuple

import pandas as pd

from utils.email_sender import normalize_smtp_password, open_smtp


def validate_email(email: str) -> bool:
    """Validate email format using regex."""
    pattern = r'^[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}$'
    return re.match(pattern, str(email).strip()) is not None


def validate_excel_data(df: pd.DataFrame, required_columns: List[str]) -> Tuple[bool, List[str]]:
    """
    Validate mapped payroll DataFrame structure and critical fields.
    """
    errors = []

    if df.empty:
        errors.append("File bảng lương không có dòng nhân viên hợp lệ nào")
        return False, errors

    missing_cols = [col for col in required_columns if col not in df.columns]
    if missing_cols:
        errors.append(f"Thiếu cột bắt buộc: {', '.join(missing_cols)}")

    if 'Email' in df.columns:
        missing_emails = df[df['Email'].isna() | (df['Email'] == '')]
        if not missing_emails.empty:
            if 'Name' in missing_emails.columns:
                employee_names = missing_emails['Name'].astype(str).tolist()[:5]
            else:
                employee_names = [f'Dòng {idx + 1}' for idx in missing_emails.index[:5]]
            errors.append(
                f"Thiếu địa chỉ email của {len(missing_emails)} nhân viên: "
                f"{', '.join(employee_names)}" +
                (f" và {len(missing_emails) - 5} người khác" if len(missing_emails) > 5 else "")
            )

        invalid_emails = []
        for idx, row in df.iterrows():
            if pd.notna(row.get('Email')) and row['Email'] != '':
                if not validate_email(str(row['Email'])):
                    employee_name = row.get('Name', f'Dòng {idx + 1}') or f'Dòng {idx + 1}'
                    invalid_emails.append(f"{employee_name} ({row['Email']})")

        if invalid_emails:
            errors.append(
                f"Định dạng email không hợp lệ ở {len(invalid_emails)} nhân viên: "
                f"{', '.join(invalid_emails[:5])}" +
                (f" và {len(invalid_emails) - 5} người khác" if len(invalid_emails) > 5 else "")
            )

        dup_emails = df[(df['Email'] != '') & df.duplicated(subset=['Email'], keep=False)]
        if not dup_emails.empty:
            emails_list = dup_emails['Email'].unique().tolist()[:5]
            errors.append(f"Trùng địa chỉ email người nhận: {', '.join(emails_list)}")

    critical_str_fields = ['EmployeeNumber', 'Name', 'PayrollPeriod']
    for field in critical_str_fields:
        if field in df.columns:
            missing = df[df[field].isna() | (df[field] == '')]
            if not missing.empty:
                errors.append(f"Thiếu dữ liệu cột {field} ở {len(missing)} nhân viên")

    if 'NetPay' in df.columns:
        invalid_net = df[df['NetPay'].isna()]
        if not invalid_net.empty:
            errors.append(
                f"Thiếu hoặc lỗi công thức cột Thực lĩnh (NetPay) ở {len(invalid_net)} nhân viên"
            )
        neg_net = df[df['NetPay'].notna() & (df['NetPay'] < 0)]
        if not neg_net.empty:
            names = neg_net['Name'].astype(str).tolist()[:5] if 'Name' in neg_net.columns else []
            errors.append(
                f"Thực lĩnh (NetPay) bị âm ở {len(neg_net)} nhân viên: {', '.join(names)}"
            )

    return len(errors) == 0, errors


def find_payroll_warnings(df: pd.DataFrame, tolerance: float = 1000.0) -> List[str]:
    """
    Return non-blocking warnings for HR review:
    - Duplicate EmployeeNumber codes (e.g. typos in Mã NV)
    - NetPay differing from (GrossIncome - TotalDeductions) by more than 1,000 VNĐ rounding
    """
    if df.empty:
        return []

    warnings: List[str] = []

    if 'EmployeeNumber' in df.columns:
        duplicates = df[(df['EmployeeNumber'] != '') & df.duplicated(subset=['EmployeeNumber'], keep=False)]
        if not duplicates.empty:
            grouped = []
            for code, grp in duplicates.groupby('EmployeeNumber'):
                names = ", ".join(grp['Name'].astype(str).tolist()) if 'Name' in grp.columns else ""
                grouped.append(f"{code} ({names})")
            warnings.append("Trùng Mã NV trên bảng lương (vẫn xuất & gửi riêng theo từng dòng/email): " + "; ".join(grouped[:5]))

    required = {'GrossIncome', 'TotalDeductions', 'NetPay'}
    if required.issubset(df.columns):
        for idx, row in df.iterrows():
            if pd.isna(row['NetPay']):
                continue
            gross = float(row['GrossIncome'])
            ded = float(row['TotalDeductions'])
            net = float(row['NetPay'])
            if net == 0 and gross > 0:
                name = row.get('Name') or f'Dòng {idx + 1}'
                emp_no = row.get('EmployeeNumber') or 'N/A'
                warnings.append(f"Thực lĩnh bằng 0đ dù Tổng thu nhập {gross:,.0f}đ — {name} ({emp_no})")
            if abs((gross - ded) - net) > tolerance:
                name = row.get('Name') or f'Dòng {idx + 1}'
                emp_no = row.get('EmployeeNumber') or 'N/A'
                warnings.append(
                    f"Lệch thực lĩnh > {tolerance:,.0f}đ — {name} ({emp_no}): "
                    f"Tổng thu nhập {gross:,.0f} - Khấu trừ {ded:,.0f} ≠ Thực lĩnh {net:,.0f}"
                )
    return warnings


def test_smtp_connection(email: str, password: str,
                        smtp_server: str = "mail.tranlecorp.com.vn",
                        smtp_port: int = 465,
                        smtp_secure: Optional[bool] = None,
                        from_address: Optional[str] = None) -> Tuple[bool, str]:
    """Test SMTP/SMTPS connection with provided credentials."""
    try:
        password = normalize_smtp_password(password, smtp_server)
        sender_addr = (from_address or email).strip()

        if not sender_addr or not validate_email(sender_addr):
            return False, "Định dạng địa chỉ email gửi đi không hợp lệ"

        ehlo_dom = sender_addr.split("@", 1)[1] if "@" in sender_addr else smtp_server
        smtp = open_smtp(smtp_server, smtp_port, smtp_secure, timeout=10, ehlo_domain=ehlo_dom)
        smtp.login(email, password)
        smtp.quit()
        return True, "Kết nối SMTP thành công!"

    except smtplib.SMTPAuthenticationError:
        return False, "Xác thực thất bại. Vui lòng kiểm tra tài khoản và mật khẩu SMTP."
    except smtplib.SMTPException as e:
        return False, f"Lỗi SMTP: {str(e)}"
    except TimeoutError:
        return False, "Hết thời gian kết nối. Vui lòng kiểm tra kết nối mạng."
    except Exception as e:
        return False, f"Lỗi kết nối: {str(e)}"
