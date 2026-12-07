"""Excel/CSV payroll parser tailored to Tran Le multi-row payroll sheets."""

import csv
import io
import math
import re
import unicodedata
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import pandas as pd

from config.constants import NUMERIC_COLUMNS, REQUIRED_COLUMNS, STRING_COLUMNS


def _nfc(val: Any) -> str:
    if val is None or (isinstance(val, float) and pd.isna(val)) or pd.isna(val):
        return ""
    text = unicodedata.normalize("NFC", str(val)).strip()
    return "" if text.lower() == "nan" else text


def _norm(val: Any) -> str:
    return re.sub(r"\s+", " ", _nfc(val)).strip().lower()


_PERIOD_RE = re.compile(r"(?:tháng|kỳ\s*lương)\s*\d+|\bt\s*\d{1,2}\s*[./-]\s*\d{2,4}\b", re.IGNORECASE)


def _to_float(val: Any) -> Optional[float]:
    if val is None or isinstance(val, bool):
        return None
    if isinstance(val, (int, float)):
        return float(val) if math.isfinite(val) else None
    txt = _nfc(val).replace(" ", "")
    if not txt:
        return None
    if re.fullmatch(r"-?[1-9]\d{0,2}(?:,\d{3})+(?:\.\d+)?", txt):
        txt = txt.replace(",", "")
    elif re.fullmatch(r"-?[1-9]\d{0,2}(?:\.\d{3})+(?:,\d+)?", txt):
        txt = txt.replace(".", "").replace(",", ".")
    elif re.fullmatch(r"-?\d+,\d+", txt):
        txt = txt.replace(",", ".")
    else:
        txt = txt.replace(",", "")
    try:
        num = float(txt)
        return num if math.isfinite(num) else None
    except ValueError:
        return None


def _is_int_stt(val: Any) -> Optional[str]:
    num = _to_float(val)
    if num is not None and num > 0 and float(num).is_integer():
        return str(int(num))
    return None


def _decode_csv_bytes(raw_bytes: bytes) -> str:
    for enc in ("utf-8-sig", "utf-16", "cp1258", "latin1"):
        try:
            return raw_bytes.decode(enc)
        except UnicodeDecodeError:
            continue
    return raw_bytes.decode("utf-8", errors="replace")


def _looks_like_payroll_sheet(ws) -> bool:
    """Quickly inspect top 20 rows in read-only mode to see if a worksheet contains payroll headers."""
    for row in ws.iter_rows(min_row=1, max_row=20, values_only=True):
        cells = [_norm(c) for c in row if c is not None]
        if not cells:
            continue
        if any("mã nv" in c for c in cells) and any("họ và tên" in c for c in cells):
            return True
        if "employeenumber" in cells and "name" in cells:
            return True
    return False


def list_excel_sheets(uploaded_file, file_name: str = "") -> Tuple[List[str], str]:
    """
    Return (visible_sheet_names, best_default_sheet_name) for an uploaded Excel/CSV file.
    Prefers the workbook's active sheet if it contains payroll headers, otherwise the latest matching sheet.
    """
    name = file_name or getattr(uploaded_file, "name", None) or (
        str(uploaded_file) if isinstance(uploaded_file, (str, Path)) else ""
    )
    if str(name).lower().endswith(".csv"):
        return ["CSV"], "CSV"

    src = io.BytesIO(uploaded_file) if isinstance(uploaded_file, (bytes, bytearray)) else uploaded_file
    if hasattr(src, "seek"):
        src.seek(0)

    import openpyxl

    wb = openpyxl.load_workbook(src, read_only=True, data_only=True)
    try:
        visible = [ws.title for ws in wb.worksheets if getattr(ws, "sheet_state", "visible") == "visible"]
        sheets = visible or list(wb.sheetnames)
        if not sheets:
            return [], ""

        active_title = wb.active.title if wb.active is not None else sheets[0]
        if active_title in sheets and _looks_like_payroll_sheet(wb[active_title]):
            return sheets, active_title

        matching = [title for title in sheets if _looks_like_payroll_sheet(wb[title])]
        if matching:
            return sheets, matching[-1]

        return sheets, (active_title if active_title in sheets else sheets[0])
    finally:
        wb.close()
        if hasattr(src, "seek"):
            src.seek(0)


def _read_raw_grid(uploaded_file, sheet_name=0) -> pd.DataFrame:
    name = getattr(uploaded_file, "name", None) or (str(uploaded_file) if isinstance(uploaded_file, (str, Path)) else "")
    if str(name).lower().endswith(".csv"):
        if isinstance(uploaded_file, (str, Path)):
            raw_bytes = Path(uploaded_file).read_bytes()
        elif isinstance(uploaded_file, (bytes, bytearray)):
            raw_bytes = bytes(uploaded_file)
        else:
            if hasattr(uploaded_file, "seek"):
                uploaded_file.seek(0)
            raw_bytes = uploaded_file.read()
        text = _decode_csv_bytes(raw_bytes)
        sample_lines = text.splitlines()[:15]
        sep = ";" if sum(l.count(";") for l in sample_lines) > sum(l.count(",") for l in sample_lines) else ","
        return pd.read_csv(io.StringIO(text), sep=sep, header=None, dtype=object, skip_blank_lines=False)
    src = io.BytesIO(uploaded_file) if isinstance(uploaded_file, (bytes, bytearray)) else uploaded_file
    if hasattr(src, "seek"):
        src.seek(0)
    target_sheet = 0 if sheet_name in (None, "", "CSV") else sheet_name
    return pd.read_excel(src, sheet_name=target_sheet, header=None, dtype=object)


def _extract_top_metadata(raw_df: pd.DataFrame, header_idx: int) -> Dict[str, Any]:
    meta: Dict[str, Any] = {
        "company_name": "",
        "company_address": "",
        "payroll_period": "",
        "standard_days": 0.0,
    }
    for r in range(header_idx):
        row_vals = [_nfc(v) for v in raw_df.iloc[r].tolist()]
        non_empty = [(idx, v) for idx, v in enumerate(row_vals) if v]
        if not non_empty:
            continue

        first_val = non_empty[0][1]
        first_low = first_val.lower()

        if not meta["company_name"] and "công ty" in first_low:
            meta["company_name"] = first_val
            if r + 1 < header_idx:
                next_vals = [_nfc(v) for v in raw_df.iloc[r + 1].tolist() if _nfc(v)]
                if next_vals and "bảng" not in next_vals[0].lower() and not _PERIOD_RE.search(next_vals[0]):
                    meta["company_address"] = next_vals[0]
            continue

        if not meta["payroll_period"]:
            for _, cell_text in non_empty:
                if _PERIOD_RE.search(cell_text):
                    meta["payroll_period"] = cell_text
                    break

        for idx, cell_text in non_empty:
            if "ngày công tiêu chuẩn" in cell_text.lower():
                for c_i, after_val in non_empty:
                    if c_i > idx:
                        num = _to_float(after_val)
                        if num is not None and num > 0:
                            meta["standard_days"] = num
                            break
                if not meta["standard_days"]:
                    m_days = re.search(r"(\d+(?:[.,]\d+)?)\s*$", cell_text)
                    if m_days:
                        num = _to_float(m_days.group(1))
                        if num is not None and num > 0:
                            meta["standard_days"] = num
                break
    return meta


def _map_tranle_columns(h1: List[Any], h2: List[Any]) -> Dict[str, int]:
    """Map Tran Le 2-row merged header into canonical column indices (first match wins)."""
    col_map: Dict[str, int] = {}
    current_group = ""

    def claim(canonical: str, idx: int) -> None:
        if canonical not in col_map:
            col_map[canonical] = idx

    for idx in range(len(h1)):
        top = _norm(h1[idx])
        sub = _norm(h2[idx]) if idx < len(h2) else ""

        # Stop before historical scratch comparison block on the far right
        if "thay đổi so với bảng lương cũ" in top:
            break

        if top:
            current_group = top
        elif not sub:
            current_group = ""

        if top == "stt":
            claim("STT", idx)
        elif "mã nv" in top or top == "employeenumber":
            claim("EmployeeNumber", idx)
        elif "họ và tên" in top or top == "name":
            claim("Name", idx)
        elif "chức vụ" in top or top == "position":
            claim("Position", idx)
        elif "bộ phận" in top or "phòng ban" in top or top == "department":
            claim("Department", idx)
        elif top == "email":
            claim("Email", idx)
        elif "lương thỏa thuận" in top:
            claim("AgreedSalary", idx)
        elif "lương đóng bhxh" in top:
            claim("InsuranceSalary", idx)
        elif "lương chính" in top:
            claim("MainSalary", idx)
        elif top == "tổng thu nhập":
            claim("GrossIncome", idx)
        elif "giảm trừ bản thân" in top:
            claim("PersonalDeduction", idx)
        elif "tổng thu nhập chịu thuế" in top:
            claim("AssessableIncome", idx)
        elif "thu nhập tính thuế" in top:
            claim("TaxableIncome", idx)
        elif "thực lĩnh" in top:
            claim("NetPay", idx)
        elif "ghi chú" in top:
            claim("Note", idx)
        elif "pdfpassword" in top or "mật khẩu pdf" in top:
            claim("PDFPassword", idx)

        # Subheader matches (under merged parent groups)
        if "số công chính" in sub or "số công chính" in top:
            claim("WorkDays", idx)
        elif "làm thêm giờ" in sub and "công" in sub:
            claim("OTDays", idx)
        elif "lương làm thêm giờ" in sub or "tăng ca" in sub:
            claim("OvertimePay", idx)
        elif "kpi dự án" in sub:
            claim("ProjectKPI", idx)
        elif "kpi thương mại" in sub:
            claim("CommercialKPI", idx)
        elif "trang phục" in sub:
            claim("UniformAllowance", idx)
        elif "ăn ca" in sub:
            claim("MealAllowance", idx)
        elif "xăng xe" in sub:
            claim("FuelAllowance", idx)
        elif "số người phụ thuộc" in sub:
            claim("DependentsCount", idx)
        elif "giảm trừ người phụ thuộc" in sub:
            claim("DependentDeduction", idx)
        elif ("thuế tncn" in sub or "thuế tncn" in top) and "tính thuế" not in top and "chịu thuế" not in top:
            claim("PersonalIncomeTax", idx)
        elif "nlđ" in current_group or "trừ vào lương" in current_group:
            if "bhxh" in sub:
                claim("BHXH", idx)
            elif "bhyt" in sub:
                claim("BHYT", idx)
            elif "bhtn" in sub and "bnn" not in sub:
                claim("BHTN", idx)
            elif sub == "cộng":
                claim("TotalInsurance", idx)
        elif ("chi phí dn" in current_group or "chi phí doanh nghiệp" in current_group) and sub == "cộng":
            claim("EmployerInsurance", idx)

    return col_map


def _finalize_dataframe(df: pd.DataFrame, meta: Optional[Dict[str, Any]] = None) -> pd.DataFrame:
    df.columns = [unicodedata.normalize("NFC", str(c)).strip() for c in df.columns]

    for col in NUMERIC_COLUMNS:
        if col in df.columns:
            coerced = pd.to_numeric(df[col].map(_to_float), errors="coerce")
            # Keep NetPay as NaN when blank or broken Excel formula (#REF!, #VALUE!) so validator blocks it
            df[col] = coerced if col == "NetPay" else coerced.fillna(0.0)

    for col in STRING_COLUMNS:
        if col in df.columns:
            df[col] = df[col].fillna("").map(_nfc)

    if "TotalInsurance" not in df.columns or (df["TotalInsurance"] == 0).all():
        if {"BHXH", "BHYT", "BHTN"}.issubset(df.columns):
            df["TotalInsurance"] = df["BHXH"] + df["BHYT"] + df["BHTN"]

    if "TotalDeductions" not in df.columns or (df["TotalDeductions"] == 0).all():
        ins = df["TotalInsurance"] if "TotalInsurance" in df.columns else 0.0
        pit = df["PersonalIncomeTax"] if "PersonalIncomeTax" in df.columns else 0.0
        df["TotalDeductions"] = ins + pit

    df.attrs["payroll_meta"] = meta or {}
    return df


def load_excel_file(uploaded_file, sheet_name=0) -> pd.DataFrame:
    """
    Load either Tran Le's multi-row payroll sheet (.xlsx/.xls/.csv) or a flat canonical sheet.
    """
    raw_df = _read_raw_grid(uploaded_file, sheet_name=sheet_name)
    if raw_df.empty:
        return pd.DataFrame()

    # Locate the Tran Le header row containing "Mã NV" and "Họ và tên"
    header_idx: Optional[int] = None
    for idx in range(min(25, len(raw_df))):
        norm_cells = [_norm(v) for v in raw_df.iloc[idx].tolist()]
        if any("mã nv" in c for c in norm_cells) and any("họ và tên" in c for c in norm_cells):
            header_idx = idx
            break

    # Fallback: flat table whose first row already uses canonical headers
    if header_idx is None:
        headers = [_nfc(v) for v in raw_df.iloc[0].tolist()]
        email_col = next((i for i, h in enumerate(headers) if h.lower() == "email"), None)
        flat_df = raw_df.iloc[1:].copy()
        flat_df.columns = headers
        flat_df = flat_df.dropna(how="all")
        raw_rows = [int(i) for i in flat_df.index.tolist()]
        flat_df = flat_df.reset_index(drop=True)
        return _finalize_dataframe(
            flat_df,
            {"_email_col": email_col, "_row_map": dict(enumerate(raw_rows))},
        )

    meta = _extract_top_metadata(raw_df, header_idx)
    if (
        not meta["payroll_period"]
        and isinstance(sheet_name, str)
        and re.search(r"(?:thang|tháng|ky|kỳ|\bt)[_\s.-]*\d{1,2}", sheet_name, re.IGNORECASE)
    ):
        meta["payroll_period"] = _nfc(sheet_name)
    h1 = raw_df.iloc[header_idx].tolist()
    h2 = raw_df.iloc[header_idx + 1].tolist() if header_idx + 1 < len(raw_df) else []
    col_map = _map_tranle_columns(h1, h2)

    # Check if h2 was actually a subheader row or already data
    data_start = header_idx + 2
    if h2 and (_is_int_stt(h2[col_map.get("STT", 0)] if col_map else None) or any("@" in _nfc(v) for v in h2)):
        data_start = header_idx + 1

    records: List[Dict[str, Any]] = []
    raw_rows: List[int] = []
    current_department = ""

    for r_idx in range(data_start, len(raw_df)):
        row_vals = raw_df.iloc[r_idx].tolist()
        if not any(_nfc(v) for v in row_vals):
            continue

        def cell(key: str) -> str:
            c_idx = col_map.get(key)
            return _nfc(row_vals[c_idx]) if c_idx is not None and c_idx < len(row_vals) else ""

        c0 = _nfc(row_vals[col_map.get("STT", 0)]) if len(row_vals) > 0 else ""
        emp_no = cell("EmployeeNumber")
        name = cell("Name")

        # Stop when hitting the grand total row ("Tổng cộng")
        if _norm(c0) == "tổng cộng" or _norm(emp_no) == "tổng cộng" or _norm(name) == "tổng cộng":
            break

        stt_str = _is_int_stt(c0)

        # Department subtotal row (e.g. "I.Ban giám đốc", "VIII . VP HỒ CHÍ MINH")
        if stt_str is None and c0 and not emp_no and not cell("Email"):
            dept_clean = re.sub(r"^[IVXLCDM]+\s*[\.\-]\s*", "", c0, flags=re.IGNORECASE).strip()
            if dept_clean:
                current_department = dept_clean
            continue

        # Skip footer/signature rows
        if stt_str is None and not (emp_no and name):
            continue

        rec: Dict[str, Any] = {
            "STT": stt_str or "",
            "Department": current_department,
            "PayrollPeriod": meta["payroll_period"],
            "StandardDays": meta["standard_days"],
        }
        for key, c_idx in col_map.items():
            if c_idx < len(row_vals):
                val = _nfc(row_vals[c_idx])
                if key == "Department" and not val:
                    continue
                rec[key] = val

        # Ensure default columns exist (NetPay defaults to None if unmapped/blank so validation catches it)
        rec.setdefault("EmployerInsurance", 0.0)
        for req_col in REQUIRED_COLUMNS:
            default_val = "" if req_col in STRING_COLUMNS else (None if req_col == "NetPay" else 0.0)
            rec.setdefault(req_col, default_val)

        records.append(rec)
        raw_rows.append(r_idx)

    df = pd.DataFrame(records)
    if df.empty:
        return df

    meta["_email_col"] = col_map.get("Email")
    meta["_row_map"] = dict(enumerate(raw_rows))
    return _finalize_dataframe(df, meta)


def load_contact_roster(raw_bytes: bytes, file_name: str) -> pd.DataFrame:
    """Load recipient contacts from either a Tran Le payroll sheet or a flexible Email/Name sheet."""
    cols = ["EmployeeNumber", "Name", "Department", "Email"]
    _, default_sheet = list_excel_sheets(raw_bytes, file_name=file_name)
    sheet_arg = default_sheet if default_sheet and default_sheet != "CSV" else 0

    buf = io.BytesIO(raw_bytes)
    buf.name = file_name
    df_parsed = load_excel_file(buf, sheet_name=sheet_arg)
    if (
        not df_parsed.empty
        and "Email" in df_parsed.columns
        and "Name" in df_parsed.columns
        and "NetPay" in df_parsed.columns
        and df_parsed["NetPay"].notna().any()
    ):
        return pd.DataFrame({
            "EmployeeNumber": df_parsed["EmployeeNumber"].astype(str) if "EmployeeNumber" in df_parsed.columns else "",
            "Name": df_parsed["Name"].astype(str),
            "Department": df_parsed["Department"].astype(str) if "Department" in df_parsed.columns else "",
            "Email": df_parsed["Email"].astype(str),
        })[cols]

    # Flexible fallback for simple contact sheets (supports Excel, ,/; CSV, and Vietnamese headers)
    buf2 = io.BytesIO(raw_bytes)
    buf2.name = file_name
    raw_df = _read_raw_grid(buf2, sheet_name=sheet_arg)
    if raw_df.empty:
        return pd.DataFrame(columns=cols)

    hdr_idx: Optional[int] = None
    for idx in range(min(25, len(raw_df))):
        norm_cells = [_norm(v) for v in raw_df.iloc[idx].tolist()]
        if any(c in ("email", "e-mail", "mail") or "email" in c for c in norm_cells):
            hdr_idx = idx
            break
    if hdr_idx is None:
        return pd.DataFrame(columns=cols)

    headers = [_norm(v) for v in raw_df.iloc[hdr_idx].tolist()]
    email_col = next((i for i, h in enumerate(headers) if "email" in h or "mail" in h), None)
    if email_col is None:
        return pd.DataFrame(columns=cols)
    name_col = next((i for i, h in enumerate(headers) if "họ" in h or "tên" in h or "name" in h), None)
    dept_col = next((i for i, h in enumerate(headers) if "bộ phận" in h or "phòng" in h or "dept" in h), None)
    emp_col = next((i for i, h in enumerate(headers) if "mã" in h or "emp" in h), None)

    records = []
    for r_i in range(hdr_idx + 1, len(raw_df)):
        row_vals = raw_df.iloc[r_i].tolist()
        mail = _nfc(row_vals[email_col]) if email_col < len(row_vals) else ""
        if not mail:
            continue
        records.append({
            "EmployeeNumber": _nfc(row_vals[emp_col]) if (emp_col is not None and emp_col < len(row_vals)) else "",
            "Name": _nfc(row_vals[name_col]) if (name_col is not None and name_col < len(row_vals)) else "",
            "Department": _nfc(row_vals[dept_col]) if (dept_col is not None and dept_col < len(row_vals)) else "",
            "Email": mail,
        })
    return pd.DataFrame(records, columns=cols)


def update_payroll_emails_bytes(
    raw_bytes: bytes,
    file_name: str,
    sheet_name: Any,
    sheet_meta: Dict[str, Any],
    email_updates: Dict[int, str],
) -> bytes:
    """Patch updated Email cells directly in the original .xlsx/.csv bytes, preserving formulas and styles."""
    email_col = (sheet_meta or {}).get("_email_col")
    row_map = (sheet_meta or {}).get("_row_map") or {}
    if not raw_bytes or not email_updates or email_col is None:
        return raw_bytes

    updates_by_raw: Dict[int, str] = {}
    for df_idx, new_mail in email_updates.items():
        raw_r = row_map.get(df_idx, row_map.get(int(df_idx)))
        if raw_r is not None:
            updates_by_raw[int(raw_r)] = str(new_mail).strip()
    if not updates_by_raw:
        return raw_bytes

    col_i = int(email_col)
    if str(file_name).lower().endswith(".csv"):
        text = _decode_csv_bytes(raw_bytes)
        sample_lines = text.splitlines()[:15]
        sep = ";" if sum(l.count(";") for l in sample_lines) > sum(l.count(",") for l in sample_lines) else ","
        rows = list(csv.reader(io.StringIO(text), delimiter=sep))
        for raw_r, new_mail in updates_by_raw.items():
            if 0 <= raw_r < len(rows):
                if len(rows[raw_r]) <= col_i:
                    rows[raw_r].extend([""] * (col_i + 1 - len(rows[raw_r])))
                rows[raw_r][col_i] = new_mail
        out = io.StringIO()
        csv.writer(out, delimiter=sep, lineterminator="\r\n").writerows(rows)
        return out.getvalue().encode("utf-8-sig")

    import openpyxl
    from openpyxl.cell.cell import MergedCell

    wb = openpyxl.load_workbook(io.BytesIO(raw_bytes))
    try:
        ws = wb[sheet_name] if (isinstance(sheet_name, str) and sheet_name in wb.sheetnames) else wb.worksheets[0]
        for raw_r, new_mail in updates_by_raw.items():
            r_1, c_1 = raw_r + 1, col_i + 1
            cell = ws.cell(row=r_1, column=c_1)
            if isinstance(cell, MergedCell):
                for rng in ws.merged_cells.ranges:
                    if rng.min_row <= r_1 <= rng.max_row and rng.min_col <= c_1 <= rng.max_col:
                        ws.cell(row=rng.min_row, column=rng.min_col).value = new_mail
                        break
            else:
                cell.value = new_mail
        out_buf = io.BytesIO()
        wb.save(out_buf)
        return out_buf.getvalue()
    finally:
        wb.close()


def export_contacts_excel_bytes(contacts_df: pd.DataFrame, company_name: str = "") -> bytes:
    """Export company contact directory DataFrame into a formatted .xlsx workbook."""
    import openpyxl
    from openpyxl.styles import Font

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "DanhBaEmail"
    ws.append([company_name or "DANH BẠ EMAIL CÔNG TY"])
    ws.cell(row=1, column=1).font = Font(bold=True, size=12)
    ws.append([])
    ws.append(["STT", "Mã NV", "Họ và tên", "Bộ phận", "Email"])
    for c_i in range(1, 6):
        ws.cell(row=3, column=c_i).font = Font(bold=True)
    for idx, (_, row) in enumerate(contacts_df.iterrows(), start=1):
        ws.append([
            idx,
            str(row.get("EmployeeNumber") or ""),
            str(row.get("Name") or ""),
            str(row.get("Department") or ""),
            str(row.get("Email") or ""),
        ])
    for col_letter, w in (("A", 7), ("B", 14), ("C", 28), ("D", 24), ("E", 34)):
        ws.column_dimensions[col_letter].width = w
    buf = io.BytesIO()
    wb.save(buf)
    wb.close()
    return buf.getvalue()
