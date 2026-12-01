"""Excel/CSV payroll parser tailored to Tran Le multi-row payroll sheets."""

import io
import re
import unicodedata
from pathlib import Path
from typing import Any, Dict, List, Optional

import pandas as pd

from config.constants import NUMERIC_COLUMNS, REQUIRED_COLUMNS, STRING_COLUMNS


def _nfc(val: Any) -> str:
    if val is None or (isinstance(val, float) and pd.isna(val)) or pd.isna(val):
        return ""
    text = unicodedata.normalize("NFC", str(val)).strip()
    return "" if text.lower() == "nan" else text


def _norm(val: Any) -> str:
    return re.sub(r"\s+", " ", _nfc(val)).strip().lower()


def _to_float(val: Any) -> Optional[float]:
    txt = _nfc(val).replace(",", "")
    if not txt:
        return None
    try:
        return float(txt)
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


def _read_raw_grid(uploaded_file, sheet_name=0) -> pd.DataFrame:
    name = getattr(uploaded_file, "name", None) or (str(uploaded_file) if isinstance(uploaded_file, (str, Path)) else "")
    if str(name).lower().endswith(".csv"):
        if isinstance(uploaded_file, (str, Path)):
            raw_bytes = Path(uploaded_file).read_bytes()
        else:
            if hasattr(uploaded_file, "seek"):
                uploaded_file.seek(0)
            raw_bytes = uploaded_file.read()
        text = _decode_csv_bytes(raw_bytes)
        sample_lines = text.splitlines()[:15]
        sep = ";" if sum(l.count(";") for l in sample_lines) > sum(l.count(",") for l in sample_lines) else ","
        return pd.read_csv(io.StringIO(text), sep=sep, header=None, dtype=object)
    if hasattr(uploaded_file, "seek"):
        uploaded_file.seek(0)
    return pd.read_excel(uploaded_file, sheet_name=sheet_name, header=None, dtype=object)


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
                if next_vals and "bảng" not in next_vals[0].lower() and "tháng" not in next_vals[0].lower():
                    meta["company_address"] = next_vals[0]
            continue

        if not meta["payroll_period"] and re.search(r"(tháng|kỳ\s*lương)\s*\d+", first_low):
            meta["payroll_period"] = first_val
            continue

        for idx, cell_text in non_empty:
            if "ngày công tiêu chuẩn" in cell_text.lower():
                for _, after_val in non_empty:
                    num = _to_float(after_val)
                    if num is not None and num > 0:
                        meta["standard_days"] = num
                        break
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

    return col_map


def _finalize_dataframe(df: pd.DataFrame, meta: Optional[Dict[str, Any]] = None) -> pd.DataFrame:
    df.columns = [unicodedata.normalize("NFC", str(c)).strip() for c in df.columns]

    for col in NUMERIC_COLUMNS:
        if col in df.columns:
            coerced = pd.to_numeric(df[col], errors="coerce")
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
        flat_df = raw_df.iloc[1:].copy()
        flat_df.columns = headers
        flat_df = flat_df.dropna(how="all").reset_index(drop=True)
        return _finalize_dataframe(flat_df, {})

    meta = _extract_top_metadata(raw_df, header_idx)
    h1 = raw_df.iloc[header_idx].tolist()
    h2 = raw_df.iloc[header_idx + 1].tolist() if header_idx + 1 < len(raw_df) else []
    col_map = _map_tranle_columns(h1, h2)

    # Check if h2 was actually a subheader row or already data
    data_start = header_idx + 2
    if h2 and _is_int_stt(h2[col_map.get("STT", 0)] if col_map else None):
        data_start = header_idx + 1

    records: List[Dict[str, Any]] = []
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
            "PayrollPeriod": meta["payroll_period"] or "Kỳ lương hiện tại",
            "StandardDays": meta["standard_days"],
        }
        for key, c_idx in col_map.items():
            if c_idx < len(row_vals):
                rec[key] = _nfc(row_vals[c_idx])

        # Ensure default columns exist (NetPay defaults to None if unmapped/blank so validation catches it)
        for req_col in REQUIRED_COLUMNS:
            default_val = "" if req_col in STRING_COLUMNS else (None if req_col == "NetPay" else 0.0)
            rec.setdefault(req_col, default_val)

        records.append(rec)

    df = pd.DataFrame(records)
    if df.empty:
        return df

    # Recompute exact TotalInsurance & TotalDeductions per employee
    df = _finalize_dataframe(df, meta)
    df["TotalDeductions"] = df["TotalInsurance"] + df["PersonalIncomeTax"]
    return df
