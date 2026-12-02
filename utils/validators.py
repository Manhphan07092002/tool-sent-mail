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


def parse_manual_emails(raw_text: str) -> tuple[list[dict], list[str]]:
    """Parse comma/semicolon/whitespace-separated emails into contact records and invalid tokens."""
    valid: list[dict] = []
    invalid: list[str] = []
    for token in re.split(r"[,;\s\n\r]+", str(raw_text or "").strip()):
        addr = token.strip()
        if not addr:
            continue
        if validate_email(addr):
            valid.append({"EmployeeNumber": "", "Name": addr.split("@")[0], "Department": "Nhập tay", "Email": addr})
        else:
            invalid.append(addr)
    return valid, invalid


def dedupe_contacts(rows: list[dict]) -> list[dict]:
    """Deduplicate contact records by lowercase valid email while preserving order."""
    seen: set[str] = set()
    out: list[dict] = []
    for idx, rec in enumerate(rows):
        mail = str(rec.get("Email", "") or "").strip()
        if not mail or not validate_email(mail):
            continue
        key = mail.lower()
        if key in seen:
            continue
        seen.add(key)
        item = dict(rec)
        item["_row_idx"] = idx
        item["Email"] = mail
        item["Name"] = str(rec.get("Name", "") or "").strip() or mail.split("@")[0]
        out.append(item)
    return out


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

        email_norm = df['Email'].fillna('').astype(str).str.strip().str.lower()
        dup_emails = df[(email_norm != '') & email_norm.duplicated(keep=False)]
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


AUDIT_COLUMNS = ["row_idx", "EmployeeNumber", "Name", "Department", "Category", "Detail"]


def audit_payroll_rows(df: pd.DataFrame, tolerance: float = 1000.0) -> pd.DataFrame:
    """
    Return a structured per-row audit table of non-blocking HR/accounting anomalies:
    - Duplicate EmployeeNumber codes
    - NetPay == 0 despite positive GrossIncome
    - NetPay differing from (GrossIncome - TotalDeductions) beyond rounding tolerance
    - WorkDays exceeding StandardDays (when StandardDays > 0)
    - WorkDays == 0 while MainSalary > 0 (when sheet tracks WorkDays)
    - Mandatory employee insurance differing from 10.5% of InsuranceSalary (when both > 0)
    """
    if df.empty:
        return pd.DataFrame(columns=AUDIT_COLUMNS)

    issues = []

    def _add(idx, row, category: str, detail: str) -> None:
        issues.append({
            "row_idx": idx,
            "EmployeeNumber": str(row.get("EmployeeNumber", "") or ""),
            "Name": str(row.get("Name", "") or f"Dòng {idx + 1}"),
            "Department": str(row.get("Department", "") or ""),
            "Category": category,
            "Detail": detail,
        })

    if "EmployeeNumber" in df.columns:
        duplicates = df[(df["EmployeeNumber"] != "") & df.duplicated(subset=["EmployeeNumber"], keep=False)]
        if not duplicates.empty:
            for code, grp in duplicates.groupby("EmployeeNumber"):
                peer_names = ", ".join(grp["Name"].astype(str).tolist()) if "Name" in grp.columns else ""
                for idx, row in grp.iterrows():
                    _add(idx, row, "Trùng Mã NV", f"Mã NV {code} xuất hiện nhiều lần ({peer_names})")

    tracks_workdays = "WorkDays" in df.columns and (pd.to_numeric(df["WorkDays"], errors="coerce").fillna(0) > 0).any()

    for idx, row in df.iterrows():
        if {"GrossIncome", "TotalDeductions", "NetPay"}.issubset(df.columns) and pd.notna(row["NetPay"]):
            gross = float(row["GrossIncome"] or 0)
            ded = float(row["TotalDeductions"] or 0)
            net = float(row["NetPay"] or 0)
            if net == 0 and gross > 0:
                _add(idx, row, "Thực lĩnh = 0", f"Thực lĩnh bằng 0đ dù Tổng thu nhập {gross:,.0f}đ")
            if abs((gross - ded) - net) > tolerance:
                _add(
                    idx,
                    row,
                    "Lệch thực lĩnh",
                    f"Tổng thu nhập {gross:,.0f} - Khấu trừ {ded:,.0f} ≠ Thực lĩnh {net:,.0f}",
                )

        std_days = float(row.get("StandardDays", 0) or 0) if "StandardDays" in df.columns else 0.0
        work_days = float(row.get("WorkDays", 0) or 0) if "WorkDays" in df.columns else 0.0
        main_sal = float(row.get("MainSalary", 0) or 0) if "MainSalary" in df.columns else 0.0

        if std_days > 0 and work_days > std_days:
            _add(
                idx,
                row,
                "Vượt công chuẩn",
                f"Số công chính ({work_days:g}) lớn hơn Ngày công chuẩn ({std_days:g})",
            )
        elif tracks_workdays and work_days <= 0 and main_sal > 0:
            _add(
                idx,
                row,
                "Công = 0 có lương",
                f"Số công chính = 0 nhưng Lương chính vẫn phát sinh {main_sal:,.0f}đ",
            )

        if {"InsuranceSalary", "TotalInsurance"}.issubset(df.columns):
            ins_base = float(row.get("InsuranceSalary", 0) or 0)
            tot_ins = float(row.get("TotalInsurance", 0) or 0)
            expected_ins = ins_base * 0.105
            if ins_base > 0 and tot_ins > 0 and abs(tot_ins - expected_ins) > tolerance:
                _add(
                    idx,
                    row,
                    "Lệch trích BHXH",
                    f"BH NLĐ ({tot_ins:,.0f}đ) lệch so với 10.5% Lương đóng BH ({expected_ins:,.0f}đ)",
                )

    return pd.DataFrame(issues, columns=AUDIT_COLUMNS)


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
