"""
Payslip Automation System - Enterprise Streamlit Application
Generate, audit, preview, and dispatch encrypted payslips from Tran Le payroll workbooks.
"""

import atexit
import hashlib
import html
import io
import re
import shutil
import tempfile
import zipfile
from datetime import datetime
from pathlib import Path

import pandas as pd
import streamlit as st
import streamlit.components.v1 as components

from config.constants import (
    APP_DIR,
    BUNDLE_DIR,
    DEFAULT_COMPANY_ADDRESS,
    DEFAULT_COMPANY_NAME,
    DEFAULT_DOCUMENT_ID,
    DEFAULT_EFFECTIVITY_DATE,
    DEFAULT_FOOTER_TEXT,
    DEFAULT_LOGO_PATH,
    LOCAL_CONFIG_PATH,
    REQUIRED_COLUMNS,
    SMTP_FROM_ADDRESS,
    SMTP_PASSWORD,
    SMTP_PORT,
    SMTP_SECURE,
    SMTP_SERVER,
    SMTP_USER,
    parse_company_config_bytes,
    resolve_smtp_endpoint,
    save_company_config_local,
    serialize_company_config_bytes,
)
from ui.dialogs import (
    open_confirm_broadcast_dialog,
    open_confirm_send_dialog,
    open_contact_form_dialog,
    open_delete_contacts_dialog,
    open_folder_picker_dialog,
    open_import_contacts_dialog,
)
from ui.styles import (
    inject_corporate_theme,
    logo_data_uri,
    render_hero_banner,
    render_kpi_cards,
    render_sidebar_header,
    render_workflow_steps,
    smtp_status_badge,
)
from utils.email_sender import (
    EmailSender,
    render_custom_email_content,
    run_custom_email_batch,
    run_payslip_batch,
)
from utils.excel_handler import list_excel_sheets, load_contact_roster, load_excel_file
from utils.history_store import (
    DISPATCH_MODE_LABELS,
    get_db_stats,
    get_sent_emails_for_period,
    init_db,
    list_activity_types,
    list_history_periods,
    list_known_contacts,
    log_activity,
    query_activity_logs,
    query_history,
    record_sent,
    snapshot_db_bytes,
    unlock_history_records,
)
from utils.pdf_generator import (
    _summarize_departments,
    create_payslip_pdf,
    create_summary_excel_bytes,
    create_summary_pdf,
    generate_pdf_password,
    has_unicode_pdf_font,
)
from utils.validators import audit_payroll_rows, test_smtp_connection, validate_email, validate_excel_data

# Must be the very first Streamlit command
_FAVICON_PATH = str(BUNDLE_DIR / "assets" / "favicon.png")
st.set_page_config(
    page_title="Cổng Phát hành Phiếu lương — Trần Lê",
    page_icon=_FAVICON_PATH if Path(_FAVICON_PATH).is_file() else "📧",
    layout="wide",
    initial_sidebar_state="expanded",
)

# ---------- TEMP FILE LIFECYCLE ----------

_ACTIVE_TEMP_DIRS: set[str] = set()


@st.cache_resource(show_spinner=False)
def cleanup_old_temp_dirs() -> bool:
    """Clean up temporary payslip directories older than 24 hours once per server process."""
    try:
        temp_base = Path(tempfile.gettempdir())
        now = datetime.now()
        for temp_dir in temp_base.glob("payslip_*"):
            if temp_dir.is_dir():
                try:
                    age_hours = (now - datetime.fromtimestamp(temp_dir.stat().st_mtime)).total_seconds() / 3600
                    if age_hours > 24:
                        shutil.rmtree(temp_dir, ignore_errors=True)
                except (OSError, PermissionError):
                    pass
    except Exception:
        pass
    return True


def _make_temp_dir() -> str:
    path = tempfile.mkdtemp(prefix="payslip_")
    _ACTIVE_TEMP_DIRS.add(path)
    return path


def cleanup_temp_dir(temp_dir_path: str | None) -> None:
    if temp_dir_path:
        _ACTIVE_TEMP_DIRS.discard(str(temp_dir_path))
        p = Path(temp_dir_path)
        if p.exists() and str(p.parent) == tempfile.gettempdir():
            shutil.rmtree(p, ignore_errors=True)


cleanup_old_temp_dirs()


@atexit.register
def _cleanup_on_exit() -> None:
    for td in list(_ACTIVE_TEMP_DIRS):
        cleanup_temp_dir(td)


# ---------- CACHED HELPERS & BATCH WRAPPERS ----------


def _valid_logo_path(logo_path: str | None) -> str | None:
    return str(logo_path) if (logo_path and Path(logo_path).is_file()) else None


@st.cache_data(show_spinner=False)
def _cached_list_sheets(raw_bytes: bytes, file_name: str) -> tuple[list[str], str]:
    return list_excel_sheets(raw_bytes, file_name=file_name)


@st.cache_data(show_spinner=False)
def _cached_load_payroll(raw_bytes: bytes, file_name: str, sheet_name: str):
    buf = io.BytesIO(raw_bytes)
    buf.name = file_name
    df = load_excel_file(buf, sheet_name=sheet_name)
    meta = dict(df.attrs.get("payroll_meta", {})) if hasattr(df, "attrs") else {}
    return df, meta


@st.cache_data(show_spinner=False)
def _cached_employee_pdf(row_dict: dict, logo_path: str | None, company_config: dict, _rev: int = 2) -> tuple[bytes, str]:
    with tempfile.TemporaryDirectory() as tmp_dir:
        out = Path(create_payslip_pdf(row_dict, output_dir=tmp_dir, logo_path=logo_path, company_config=company_config))
        return out.read_bytes(), out.name


@st.cache_data(show_spinner=False)
def _cached_selected_zip(records: list[dict], logo_path: str | None, company_config: dict, _rev: int = 2) -> bytes:
    if not records:
        return b""
    buf = io.BytesIO()
    with tempfile.TemporaryDirectory() as tmp_dir, zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        for rec in records:
            pdf_file = Path(create_payslip_pdf(rec, output_dir=tmp_dir, logo_path=logo_path, company_config=company_config))
            zf.write(pdf_file, arcname=pdf_file.name)
    return buf.getvalue()


@st.cache_data(show_spinner=False)
def _cached_summary_pdf(base_df: pd.DataFrame, period_label: str, logo_path: str | None, company_config: dict, _rev: int = 2) -> tuple[bytes, str]:
    with tempfile.TemporaryDirectory() as tmp_dir:
        safe_period = re.sub(r"[^0-9A-Za-z_-]+", "_", period_label)
        out = Path(tmp_dir) / f"TongHopQuyLuong_{safe_period}.pdf"
        create_summary_pdf(base_df, output_path=str(out), logo_path=logo_path, company_config=company_config)
        return out.read_bytes(), out.name


@st.cache_data(show_spinner=False)
def _cached_summary_excel(base_df: pd.DataFrame, period_label: str, company_config: dict) -> tuple[bytes, str]:
    safe_period = re.sub(r"[^0-9A-Za-z_-]+", "_", period_label)
    return create_summary_excel_bytes(base_df, company_config=company_config), f"TongHopQuyLuong_{safe_period}.xlsx"


def _build_company_config(sheet_meta: dict) -> dict:
    return {
        "company_name": st.session_state.company_name or sheet_meta.get("company_name", ""),
        "company_address": st.session_state.company_address or sheet_meta.get("company_address", ""),
        "footer_text": st.session_state.footer_text,
        "document_id": st.session_state.document_id,
        "effectivity_date": st.session_state.effectivity_date,
    }


def _build_email_sender(comp_name: str, sender_label: str = "") -> EmailSender:
    default_name = f"Phòng HCNS - {comp_name}" if comp_name else "Phòng HCNS"
    return EmailSender(
        st.session_state.smtp_email,
        st.session_state.smtp_password,
        st.session_state.smtp_server,
        st.session_state.smtp_port,
        st.session_state.smtp_secure,
        st.session_state.smtp_from,
        sender_name=sender_label.strip() or default_name,
    )


def _parse_manual_emails(raw_text: str) -> tuple[list[dict], list[str]]:
    valid, invalid = [], []
    for token in re.split(r"[,;\s\n\r]+", str(raw_text or "").strip()):
        addr = token.strip()
        if not addr:
            continue
        if validate_email(addr):
            valid.append({"EmployeeNumber": "", "Name": addr.split("@")[0], "Department": "Nhập tay", "Email": addr})
        else:
            invalid.append(addr)
    return valid, invalid


def _dedupe_contacts(rows: list[dict]) -> list[dict]:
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


@st.cache_data(show_spinner=False)
def _cached_load_roster(raw_bytes: bytes, file_name: str) -> pd.DataFrame:
    df_roster = load_contact_roster(raw_bytes, file_name)
    if df_roster.empty:
        return df_roster
    return df_roster[df_roster["Email"].map(validate_email)].reset_index(drop=True)


def _load_contact_roster(uploaded_contacts) -> pd.DataFrame:
    return _cached_load_roster(uploaded_contacts.getvalue(), uploaded_contacts.name)


def _run_broadcast_ui(
    recipients: list[dict],
    *,
    subject: str,
    header_title: str,
    body_text: str,
    sender_label: str,
    attachments: list[tuple[str, bytes]],
    send_delay_sec: float,
    comp_name: str,
):
    progress_bar = st.progress(0)
    status_text = st.empty()
    sender = _build_email_sender(comp_name, sender_label=sender_label)

    def _update_bc(done: int, total: int, name_val: str) -> None:
        progress_bar.progress(done / total)
        status_text.text(f"Đang gửi tới {name_val} ({done}/{total})")

    results, quota_exceeded, conn_err = run_custom_email_batch(
        recipients,
        subject=subject,
        header_title=header_title,
        body_text=body_text,
        attachments=attachments,
        send_delay_sec=send_delay_sec,
        email_sender=sender,
        on_progress=_update_bc,
    )
    progress_bar.empty()
    status_text.empty()
    st.session_state.smtp_state = "failed" if conn_err else "verified"
    return results, quota_exceeded, conn_err


def _render_modern_directory(
    base_roster_df: pd.DataFrame,
    tab1_records: list[dict] | None,
    *,
    selection_for_send: bool = True,
) -> list[dict]:
    """Render modern Directory Table (first col: Chọn, last col: Thao tác Sửa/Xóa) + modal Add/Import/Delete."""
    rows_all = base_roster_df.to_dict("records") if not base_roster_df.empty else []
    existing_mails = {str(r.get("Email", "")).strip().lower() for r in rows_all if r.get("Email")}

    all_depts = [d for d in dict.fromkeys(str(r.get("Department") or "").strip() for r in rows_all) if d]
    f1, f2, b_add, b_imp = st.columns([1.8, 1.5, 1.05, 1.0], gap="small", vertical_alignment="bottom")
    with f1:
        kw = st.text_input("🔍 Tìm nhanh nhân sự", placeholder="Tên, mã NV hoặc email...", key="bc_dir_kw").strip().lower()
    with f2:
        sel_depts = st.multiselect("🏢 Bộ phận", options=all_depts, default=[], placeholder="Tất cả bộ phận...", key="bc_dir_dept")
    with b_add:
        if st.button("➕ Thêm email", type="primary", width="stretch", key="btn_open_add_dlg"):
            open_contact_form_dialog(mode="add", existing_emails=existing_mails)
    with b_imp:
        if st.button("📥 Nhập Excel", width="stretch", key="btn_open_imp_dlg"):
            open_import_contacts_dialog(tab1_records=tab1_records)

    filtered_rows = []
    for pos, r in enumerate(rows_all):
        cid = r.get("id")
        r_key = str(int(cid)) if pd.notna(cid) and cid is not None else f"tmp_{pos}"
        r["_row_key"] = r_key
        if sel_depts and str(r.get("Department") or "").strip() not in sel_depts:
            continue
        if kw:
            hay = f"{r.get('EmployeeNumber', '')} {r.get('Name', '')} {r.get('Department', '')} {r.get('Email', '')}".lower()
            if kw not in hay:
                continue
        filtered_rows.append(r)

    checked_all = [r for r in rows_all if st.session_state.get(f"bc_pick_{r.get('_row_key')}", False)]
    checked_deletable = [r for r in checked_all if pd.notna(r.get("id")) and r.get("id") is not None]

    if selection_for_send:
        act1, act2, act3, act_info = st.columns([1, 1, 1.3, 2.7], gap="small", vertical_alignment="center")
        if act1.button("✅ Chọn hết", width="stretch", key="bc_all_btn", disabled=not filtered_rows):
            for r in filtered_rows:
                st.session_state[f"bc_pick_{r['_row_key']}"] = True
            st.rerun()
        if act2.button("⬜ Bỏ chọn", width="stretch", key="bc_none_btn", disabled=not filtered_rows):
            for r in filtered_rows:
                st.session_state[f"bc_pick_{r['_row_key']}"] = False
            st.rerun()
        if act3.button(f"🗑️ Xóa đã chọn ({len(checked_deletable)})", width="stretch", key="bc_del_sel_btn", disabled=not checked_deletable):
            open_delete_contacts_dialog(checked_deletable)
        act_info.caption(f"Hiển thị **{len(filtered_rows)}/{len(rows_all)}** liên hệ • Đang chọn gửi: **{len(checked_all)}**")
    else:
        act3, act_info = st.columns([1.4, 4.6], gap="small", vertical_alignment="center")
        if act3.button(f"🗑️ Xóa đã chọn ({len(checked_deletable)})", width="stretch", key="bc_del_sel_btn", disabled=not checked_deletable):
            open_delete_contacts_dialog(checked_deletable)
        act_info.caption(
            f"Hiển thị **{len(filtered_rows)}/{len(rows_all)}** liên hệ • "
            f"Chế độ Toàn công ty luôn gửi tất cả **{len(rows_all)}** người (tích `Chọn` chỉ để xóa)"
        )

    page_size = 40
    total_pages = max(1, (len(filtered_rows) + page_size - 1) // page_size)
    cur_page = min(max(1, int(st.session_state.get("bc_dir_page", 1))), total_pages)
    if total_pages > 1:
        pg1, pg2, pg3 = st.columns([1, 2, 1], vertical_alignment="center")
        if pg1.button("◀ Trang trước", disabled=cur_page <= 1, key="bc_pg_prev", width="stretch"):
            st.session_state.bc_dir_page = cur_page - 1
            st.rerun()
        pg2.caption(f"Trang **{cur_page}/{total_pages}** ({len(filtered_rows)} liên hệ)")
        if pg3.button("Trang sau ▶", disabled=cur_page >= total_pages, key="bc_pg_next", width="stretch"):
            st.session_state.bc_dir_page = cur_page + 1
            st.rerun()
    start_i = (cur_page - 1) * page_size
    page_rows = filtered_rows[start_i:start_i + page_size]

    col_ratios = [0.68, 0.85, 1.85, 1.4, 2.25, 1.1]
    with st.container(height=350, border=True, key="tl_dir_table"):
        with st.container(key="tl_dir_head"):
            hc = st.columns(col_ratios, gap="small", vertical_alignment="center")
            hc[0].markdown("Chọn")
            hc[1].markdown("Mã NV")
            hc[2].markdown("Họ và tên")
            hc[3].markdown("Bộ phận")
            hc[4].markdown("Email")
            hc[5].markdown("Thao tác")

        if not page_rows:
            st.caption("*(Không có liên hệ nào phù hợp — bấm `➕ Thêm email` hoặc `📥 Nhập Excel` để bổ sung)*")
        for r in page_rows:
            r_key = r["_row_key"]
            has_db_id = pd.notna(r.get("id")) and r.get("id") is not None
            rc = st.columns(col_ratios, gap="small", vertical_alignment="center")
            with rc[0]:
                st.checkbox("Chọn", key=f"bc_pick_{r_key}", label_visibility="collapsed")
            emp_s = html.escape(str(r.get("EmployeeNumber") or "—"))
            name_s = html.escape(str(r.get("Name") or "—"))
            dept_raw = str(r.get("Department") or "").strip()
            dept_s = html.escape(dept_raw) if dept_raw else "—"
            mail_s = html.escape(str(r.get("Email") or ""))
            rc[1].markdown(f'<span class="tl-tbl-code">{emp_s}</span>', unsafe_allow_html=True)
            rc[2].markdown(f'<span class="tl-tbl-name">{name_s}</span>', unsafe_allow_html=True)
            rc[3].markdown(
                f'<span class="tl-tbl-dept" title="{dept_s}">{dept_s}</span>' if dept_raw else "—",
                unsafe_allow_html=True,
            )
            rc[4].markdown(f'<span class="tl-tbl-mail">{mail_s}</span>', unsafe_allow_html=True)
            with rc[5]:
                with st.container(horizontal=True, gap="small"):
                    if st.button("✏️", key=f"bc_edit_{r_key}", help=f"Sửa {r.get('Name')}", disabled=not has_db_id):
                        open_contact_form_dialog(mode="edit", contact=r, existing_emails=existing_mails)
                    if st.button("🗑️", key=f"bc_del_{r_key}", help=f"Xóa {r.get('Email')}", disabled=not has_db_id):
                        open_delete_contacts_dialog([r])

    return [r for r in rows_all if st.session_state.get(f"bc_pick_{r.get('_row_key')}", False)]


def _build_zip_bytes(results_df: pd.DataFrame) -> bytes:
    existing = [r["PDF"] for _, r in results_df.iterrows() if r.get("PDF") and Path(r["PDF"]).exists()]
    if not existing:
        return b""
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        for pdf_file in existing:
            zf.write(pdf_file, arcname=Path(pdf_file).name)
    return buf.getvalue()


def _add_test_row(total_employees: int) -> None:
    nid = st.session_state.get("test_row_next_id", 1)
    st.session_state.test_row_next_id = nid + 1
    next_emp = min(len(st.session_state.test_send_rows), max(0, total_employees - 1))
    st.session_state[f"test_emp_{nid}"] = next_emp
    st.session_state.test_send_rows.append({"id": nid})


def _remove_test_row(rid: int) -> None:
    if len(st.session_state.test_send_rows) > 1:
        st.session_state.test_send_rows = [r for r in st.session_state.test_send_rows if r["id"] != rid]
        st.session_state.pop(f"test_emp_{rid}", None)
        st.session_state.pop(f"test_mail_{rid}", None)


def _process_employees(
    target_df: pd.DataFrame,
    *,
    dry_run: bool,
    use_random_password: bool,
    custom_note: str,
    send_delay_sec: float,
    pdf_output_dir: str,
    company_config: dict,
    logo_path: str,
):
    progress_bar = st.progress(0)
    status_text = st.empty()
    sender = None if dry_run else _build_email_sender(company_config["company_name"])

    def _update_ui(done: int, total: int, emp_name: str) -> None:
        progress_bar.progress(done / total)
        status_text.text(f"Đang xử lý {emp_name} ({done}/{total})")

    results, quota_exceeded, conn_err = run_payslip_batch(
        target_df,
        dry_run=dry_run,
        use_random_password=use_random_password,
        custom_note=custom_note,
        send_delay_sec=send_delay_sec,
        pdf_output_dir=pdf_output_dir,
        company_config=company_config,
        logo_path=_valid_logo_path(logo_path),
        email_sender=sender,
        on_progress=_update_ui,
    )
    progress_bar.empty()
    status_text.empty()
    if not dry_run:
        st.session_state.smtp_state = "failed" if conn_err else "verified"
    return results, quota_exceeded, conn_err


def _render_modern_directory(
    base_roster_df: pd.DataFrame,
    tab1_records: list[dict] | None,
    *,
    selection_for_send: bool = True,
) -> list[dict]:
    """Render modern Directory Table (first col: Chọn, last col: Thao tác Sửa/Xóa) + modal Add/Import/Delete."""
    rows_all = base_roster_df.to_dict("records") if not base_roster_df.empty else []
    existing_mails = {str(r.get("Email", "")).strip().lower() for r in rows_all if r.get("Email")}

    all_depts = [d for d in dict.fromkeys(str(r.get("Department") or "").strip() for r in rows_all) if d]
    f1, f2, b_add, b_imp = st.columns([1.8, 1.5, 1.05, 1.0], gap="small", vertical_alignment="bottom")
    with f1:
        kw = st.text_input("🔍 Tìm nhanh nhân sự", placeholder="Tên, mã NV hoặc email...", key="bc_dir_kw").strip().lower()
    with f2:
        sel_depts = st.multiselect("🏢 Bộ phận", options=all_depts, default=[], placeholder="Tất cả bộ phận...", key="bc_dir_dept")
    with b_add:
        if st.button("➕ Thêm email", type="primary", width="stretch", key="btn_open_add_dlg"):
            open_contact_form_dialog(mode="add", existing_emails=existing_mails)
    with b_imp:
        if st.button("📥 Nhập Excel", width="stretch", key="btn_open_imp_dlg"):
            open_import_contacts_dialog(tab1_records=tab1_records)

    filtered_rows = []
    for pos, r in enumerate(rows_all):
        cid = r.get("id")
        r_key = str(int(cid)) if pd.notna(cid) and cid is not None else f"tmp_{pos}"
        r["_row_key"] = r_key
        if sel_depts and str(r.get("Department") or "").strip() not in sel_depts:
            continue
        if kw:
            hay = f"{r.get('EmployeeNumber', '')} {r.get('Name', '')} {r.get('Department', '')} {r.get('Email', '')}".lower()
            if kw not in hay:
                continue
        filtered_rows.append(r)

    checked_all = [r for r in rows_all if st.session_state.get(f"bc_pick_{r.get('_row_key')}", False)]
    checked_deletable = [r for r in checked_all if pd.notna(r.get("id")) and r.get("id") is not None]

    if selection_for_send:
        act1, act2, act3, act_info = st.columns([1, 1, 1.3, 2.7], gap="small", vertical_alignment="center")
        if act1.button("✅ Chọn hết", width="stretch", key="bc_all_btn", disabled=not filtered_rows):
            for r in filtered_rows:
                st.session_state[f"bc_pick_{r['_row_key']}"] = True
            st.rerun()
        if act2.button("⬜ Bỏ chọn", width="stretch", key="bc_none_btn", disabled=not filtered_rows):
            for r in filtered_rows:
                st.session_state[f"bc_pick_{r['_row_key']}"] = False
            st.rerun()
        if act3.button(f"🗑️ Xóa đã chọn ({len(checked_deletable)})", width="stretch", key="bc_del_sel_btn", disabled=not checked_deletable):
            open_delete_contacts_dialog(checked_deletable)
        act_info.caption(f"Hiển thị **{len(filtered_rows)}/{len(rows_all)}** liên hệ • Đang chọn gửi: **{len(checked_all)}**")
    else:
        act3, act_info = st.columns([1.4, 4.6], gap="small", vertical_alignment="center")
        if act3.button(f"🗑️ Xóa đã chọn ({len(checked_deletable)})", width="stretch", key="bc_del_sel_btn", disabled=not checked_deletable):
            open_delete_contacts_dialog(checked_deletable)
        act_info.caption(
            f"Hiển thị **{len(filtered_rows)}/{len(rows_all)}** liên hệ • "
            f"Chế độ Toàn công ty luôn gửi tất cả **{len(rows_all)}** người (tích `Chọn` chỉ để xóa)"
        )

    page_size = 40
    total_pages = max(1, (len(filtered_rows) + page_size - 1) // page_size)
    cur_page = min(max(1, int(st.session_state.get("bc_dir_page", 1))), total_pages)
    if total_pages > 1:
        pg1, pg2, pg3 = st.columns([1, 2, 1], vertical_alignment="center")
        if pg1.button("◀ Trang trước", disabled=cur_page <= 1, key="bc_pg_prev", width="stretch"):
            st.session_state.bc_dir_page = cur_page - 1
            st.rerun()
        pg2.caption(f"Trang **{cur_page}/{total_pages}** ({len(filtered_rows)} liên hệ)")
        if pg3.button("Trang sau ▶", disabled=cur_page >= total_pages, key="bc_pg_next", width="stretch"):
            st.session_state.bc_dir_page = cur_page + 1
            st.rerun()
    start_i = (cur_page - 1) * page_size
    page_rows = filtered_rows[start_i:start_i + page_size]

    col_ratios = [0.68, 0.85, 1.85, 1.4, 2.25, 1.1]
    with st.container(height=350, border=True, key="tl_dir_table"):
        with st.container(key="tl_dir_head"):
            hc = st.columns(col_ratios, gap="small", vertical_alignment="center")
            hc[0].markdown("Chọn")
            hc[1].markdown("Mã NV")
            hc[2].markdown("Họ và tên")
            hc[3].markdown("Bộ phận")
            hc[4].markdown("Email")
            hc[5].markdown("Thao tác")

        if not page_rows:
            st.caption("*(Không có liên hệ nào phù hợp — bấm `➕ Thêm email` hoặc `📥 Nhập Excel` để bổ sung)*")
        for r in page_rows:
            r_key = r["_row_key"]
            has_db_id = pd.notna(r.get("id")) and r.get("id") is not None
            rc = st.columns(col_ratios, gap="small", vertical_alignment="center")
            with rc[0]:
                st.checkbox("Chọn", key=f"bc_pick_{r_key}", label_visibility="collapsed")
            emp_s = html.escape(str(r.get("EmployeeNumber") or "—"))
            name_s = html.escape(str(r.get("Name") or "—"))
            dept_raw = str(r.get("Department") or "").strip()
            dept_s = html.escape(dept_raw) if dept_raw else "—"
            mail_s = html.escape(str(r.get("Email") or ""))
            rc[1].markdown(f'<span class="tl-tbl-code">{emp_s}</span>', unsafe_allow_html=True)
            rc[2].markdown(f'<span class="tl-tbl-name">{name_s}</span>', unsafe_allow_html=True)
            rc[3].markdown(
                f'<span class="tl-tbl-dept" title="{dept_s}">{dept_s}</span>' if dept_raw else "—",
                unsafe_allow_html=True,
            )
            rc[4].markdown(f'<span class="tl-tbl-mail">{mail_s}</span>', unsafe_allow_html=True)
            with rc[5]:
                with st.container(horizontal=True, gap="small"):
                    if st.button("✏️", key=f"bc_edit_{r_key}", help=f"Sửa {r.get('Name')}", disabled=not has_db_id):
                        open_contact_form_dialog(mode="edit", contact=r, existing_emails=existing_mails)
                    if st.button("🗑️", key=f"bc_del_{r_key}", help=f"Xóa {r.get('Email')}", disabled=not has_db_id):
                        open_delete_contacts_dialog([r])

    return [r for r in rows_all if st.session_state.get(f"bc_pick_{r.get('_row_key')}", False)]


# ---------- SESSION STATE INITIALIZATION (NON-BLOCKING) ----------


def init_session_state() -> None:
    defaults = {
        "df": None,
        "smtp_email": SMTP_USER,
        "smtp_password": SMTP_PASSWORD,
        "smtp_server": SMTP_SERVER,
        "smtp_port": SMTP_PORT,
        "smtp_secure": SMTP_SECURE,
        "smtp_from": SMTP_FROM_ADDRESS or SMTP_USER,
        "smtp_state": "untested",  # 'untested' | 'verified' | 'failed'
        "temp_dir": None,
        "logo_temp_dir": None,
        "processing_results": None,
        "results_zip_bytes": b"",
        "broadcast_results": None,
        "broadcast_params": {},
        "company_name": DEFAULT_COMPANY_NAME,
        "company_address": DEFAULT_COMPANY_ADDRESS,
        "footer_text": DEFAULT_FOOTER_TEXT,
        "document_id": DEFAULT_DOCUMENT_ID,
        "effectivity_date": DEFAULT_EFFECTIVITY_DATE,
        "company_logo_path": DEFAULT_LOGO_PATH,
        "config_loaded": False,
        "output_directory": str((APP_DIR / "payslips").resolve()),
        "auto_bootstrapped": False,
        "test_send_rows": [{"id": 0}],
        "test_row_next_id": 1,
        "editor_rev": 0,
        "editing_smtp": False,
        "settings_rev": 0,
    }
    for k, v in defaults.items():
        if k not in st.session_state:
            st.session_state[k] = v

    if not st.session_state.auto_bootstrapped:
        st.session_state.auto_bootstrapped = True
        init_db()
        if LOCAL_CONFIG_PATH.exists():
            ok, cfg, _ = parse_company_config_bytes(LOCAL_CONFIG_PATH.read_bytes())
            if ok and cfg:
                for k, v in cfg.items():
                    st.session_state[k] = v

        st.session_state.config_loaded = bool(st.session_state.smtp_email and st.session_state.smtp_password)


init_session_state()
inject_corporate_theme()

# ---------- SIDEBAR ----------

active_logo_uri = logo_data_uri(_valid_logo_path(st.session_state.company_logo_path))
smtp_dot, smtp_pill_html = smtp_status_badge(
    bool(st.session_state.config_loaded),
    str(st.session_state.smtp_state),
)
tls_tag = "SSL/TLS" if st.session_state.smtp_secure else "STARTTLS"
smtp_host_line = (
    f"{st.session_state.smtp_server}:{st.session_state.smtp_port} ({tls_tag})"
    if st.session_state.get("smtp_server") else "Chưa cấu hình máy chủ"
)
smtp_user_line = str(st.session_state.smtp_from or st.session_state.smtp_email or "Chưa nạp tài khoản gửi")

def _current_config_dict(**overrides) -> dict:
    cfg = {
        "company_name": st.session_state.company_name,
        "company_address": st.session_state.company_address,
        "footer_text": st.session_state.footer_text,
        "document_id": st.session_state.document_id,
        "effectivity_date": st.session_state.effectivity_date,
        "smtp_server": st.session_state.smtp_server,
        "smtp_port": st.session_state.smtp_port,
        "smtp_secure": st.session_state.smtp_secure,
        "smtp_email": st.session_state.smtp_email,
        "smtp_password": st.session_state.smtp_password,
        "smtp_from": st.session_state.smtp_from,
    }
    cfg.update(overrides)
    return cfg


def _save_config_safe(cfg: dict) -> None:
    try:
        save_company_config_local(cfg, LOCAL_CONFIG_PATH)
    except OSError:
        pass


def _handle_json_config_upload(uploaded_cfg, *, flash_ok_key: str, flash_err_key: str) -> None:
    ok, parsed_cfg, msg = parse_company_config_bytes(uploaded_cfg.getvalue())
    if not ok or not parsed_cfg:
        st.error(f"❌ {msg}")
        return
    for k, v in parsed_cfg.items():
        st.session_state[k] = v
    st.session_state.config_loaded = bool(parsed_cfg["smtp_email"] and parsed_cfg["smtp_password"])
    st.session_state.editing_smtp = False
    st.session_state.settings_rev = st.session_state.get("settings_rev", 0) + 1
    if st.session_state.config_loaded:
        with st.spinner("Đang kiểm tra kết nối SMTP..."):
            smtp_ok, smtp_msg = test_smtp_connection(
                parsed_cfg["smtp_email"],
                parsed_cfg["smtp_password"],
                parsed_cfg["smtp_server"],
                parsed_cfg["smtp_port"],
                parsed_cfg["smtp_secure"],
                parsed_cfg["smtp_from"],
            )
        st.session_state.smtp_state = "verified" if smtp_ok else "failed"
    else:
        smtp_ok, smtp_msg = False, "Đã đăng xuất"
        st.session_state.smtp_state = "untested"
    _save_config_safe(parsed_cfg)
    log_activity(
        "Đổi cấu hình",
        f"Nạp file cấu hình {uploaded_cfg.name}",
        detail=f"SMTP: {parsed_cfg['smtp_email'] or '(trống)'} ({smtp_msg})",
        status="Thành công" if smtp_ok else "Cảnh báo",
    )
    if smtp_ok or not st.session_state.config_loaded:
        st.session_state[flash_ok_key] = f"✅ {msg}"
    else:
        st.session_state[flash_err_key] = f"❌ Đã nạp file nhưng kiểm tra SMTP thất bại: {smtp_msg}"
    st.rerun()


def _render_sidebar_smtp_form(*, allow_cancel: bool) -> None:
    with st.form("sidebar_smtp_login_form"):
        in_email = st.text_input(
            "Email đăng nhập",
            value=st.session_state.smtp_email if allow_cancel else "",
            placeholder="vd: hcns@tranlecorp.com.vn",
        )
        in_pwd = st.text_input(
            "Mật khẩu",
            type="password",
            placeholder="Nhập mật khẩu tài khoản mail",
        )
        st.caption("Tự nhận diện máy chủ Trần Lê, Gmail hoặc Outlook.")
        if allow_cancel:
            c_ok, c_cancel = st.columns([1.4, 1])
            with c_ok:
                submitted = st.form_submit_button("🔑 Đăng nhập", type="primary", width="stretch")
            with c_cancel:
                cancelled = st.form_submit_button("Hủy", width="stretch")
        else:
            submitted = st.form_submit_button("🔑 Đăng nhập SMTP", type="primary", width="stretch")
            cancelled = False

    if cancelled:
        st.session_state.editing_smtp = False
        st.rerun()

    if submitted:
        clean_email = in_email.strip()
        if not clean_email or not validate_email(clean_email):
            st.error("❌ Vui lòng nhập địa chỉ email hợp lệ.")
        elif not in_pwd:
            st.error("❌ Vui lòng nhập mật khẩu email.")
        else:
            srv, prt, sec = resolve_smtp_endpoint(
                clean_email,
                st.session_state.smtp_server,
                st.session_state.smtp_port,
                st.session_state.smtp_secure,
            )
            with st.spinner("Đang đăng nhập và xác thực SMTP..."):
                ok, msg = test_smtp_connection(clean_email, in_pwd, srv, prt, sec, clean_email)
            if ok:
                new_cfg = _current_config_dict(
                    smtp_email=clean_email,
                    smtp_password=in_pwd,
                    smtp_from=clean_email,
                    smtp_server=srv,
                    smtp_port=prt,
                    smtp_secure=sec,
                )
                for k, v in new_cfg.items():
                    st.session_state[k] = v
                st.session_state.config_loaded = True
                st.session_state.smtp_state = "verified"
                st.session_state.editing_smtp = False
                st.session_state.settings_rev = st.session_state.get("settings_rev", 0) + 1
                _save_config_safe(new_cfg)
                log_activity(
                    "Đổi cấu hình",
                    f"Đăng nhập tài khoản SMTP {clean_email}",
                    detail=f"Máy chủ: {srv}:{prt}",
                )
                st.session_state.smtp_flash_ok = f"✅ Đã đăng nhập tài khoản {clean_email}"
                st.rerun()
            else:
                log_activity(
                    "Đổi cấu hình",
                    f"Đăng nhập SMTP thất bại ({clean_email})",
                    detail=msg,
                    status="Thất bại",
                )
                st.error(f"❌ {msg}")


db_stats = get_db_stats()

with st.sidebar:
    render_sidebar_header(active_logo_uri, smtp_dot, smtp_user_line, smtp_host_line)
    st.caption(
        f"🗄️ CSDL SQLite: **{db_stats['total_records']}** phiếu lưu • "
        f"**{db_stats['activity_count']}** nhật ký"
    )

    with st.expander("⚙️ Cài đặt", expanded=False):
        with st.container(border=True):
            st.subheader("Cấu hình")
            flash_ok = st.session_state.pop("smtp_flash_ok", None)
            if flash_ok:
                st.success(flash_ok)
            flash_err = st.session_state.pop("smtp_flash_err", None)
            if flash_err:
                st.error(flash_err)

            if st.session_state.config_loaded:
                if st.session_state.company_name:
                    st.caption("**Công ty:** " + st.session_state.company_name)
                st.caption("**Tài khoản SMTP:** " + st.session_state.smtp_email)
                st.caption("**Địa chỉ gửi (From):** " + st.session_state.smtp_from)
                st.caption(f"**Máy chủ SMTP:** {st.session_state.smtp_server}:{st.session_state.smtp_port} ({tls_tag})")
                status_map = {
                    "verified": "✅ Đã xác thực",
                    "failed": "❌ Xác thực thất bại",
                    "untested": "🔌 Đã nạp cấu hình",
                }
                st.caption(f"**Trạng thái:** {status_map.get(st.session_state.smtp_state, '🔌 Đã nạp cấu hình')}")

                if st.session_state.get("editing_smtp", False):
                    st.divider()
                    _render_sidebar_smtp_form(allow_cancel=True)
                else:
                    if st.button("🔑 Đổi tài khoản / Mật khẩu", type="primary", width="stretch"):
                        st.session_state.editing_smtp = True
                        st.rerun()
                    if st.button("🔄 Kiểm tra lại SMTP", width="stretch"):
                        with st.spinner("Đang kiểm tra kết nối SMTP..."):
                            ok, msg = test_smtp_connection(
                                st.session_state.smtp_email,
                                st.session_state.smtp_password,
                                st.session_state.smtp_server,
                                st.session_state.smtp_port,
                                st.session_state.smtp_secure,
                                st.session_state.smtp_from,
                            )
                        st.session_state.smtp_state = "verified" if ok else "failed"
                        log_activity(
                            "Kiểm tra SMTP",
                            f"Kiểm tra kết nối {st.session_state.smtp_server}:{st.session_state.smtp_port}",
                            detail=msg,
                            status="Thành công" if ok else "Thất bại",
                        )
                        if ok:
                            st.session_state.smtp_flash_ok = f"✅ {msg}"
                        else:
                            st.session_state.smtp_flash_err = f"❌ {msg}"
                        st.rerun()
                    if st.button(
                        "Xóa cấu hình",
                        help="Đăng xuất tài khoản hiện tại để đổi tài khoản hoặc nạp file JSON khác",
                        width="stretch",
                    ):
                        old_acc = st.session_state.smtp_email
                        st.session_state.smtp_email = ""
                        st.session_state.smtp_password = ""
                        st.session_state.smtp_from = ""
                        st.session_state.smtp_server = SMTP_SERVER
                        st.session_state.smtp_port = SMTP_PORT
                        st.session_state.smtp_secure = SMTP_SECURE
                        st.session_state.smtp_state = "untested"
                        st.session_state.config_loaded = False
                        st.session_state.editing_smtp = False
                        st.session_state.settings_rev = st.session_state.get("settings_rev", 0) + 1
                        _save_config_safe(_current_config_dict(logged_out=True))
                        log_activity("Đổi cấu hình", f"Đăng xuất tài khoản SMTP {old_acc}")
                        st.rerun()
            else:
                _render_sidebar_smtp_form(allow_cancel=False)
                st.divider()
                sb_cfg_file = st.file_uploader(
                    "Hoặc tải file cấu hình (.json)",
                    type=["json"],
                    key=f"sidebar_json_uploader_{st.session_state.get('settings_rev', 0)}",
                )
                if sb_cfg_file is not None:
                    _handle_json_config_upload(sb_cfg_file, flash_ok_key="smtp_flash_ok", flash_err_key="smtp_flash_err")

    with st.expander("📥 Tải biểu mẫu chuẩn", expanded=False):
        config_template_path = BUNDLE_DIR / "templates" / "company_config.json"
        if config_template_path.exists():
            st.download_button(
                label="📄 Mẫu Cấu hình (.json)",
                data=config_template_path.read_bytes(),
                file_name="company_config.json",
                mime="application/json",
                width="stretch",
            )
        payroll_template_path = BUNDLE_DIR / "templates" / "payroll_template.xlsx"
        if payroll_template_path.exists():
            st.download_button(
                label="📊 Mẫu Bảng lương (.xlsx)",
                data=payroll_template_path.read_bytes(),
                file_name="payroll_template.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                width="stretch",
            )

    with st.expander("ℹ️ Quy trình vận hành chuẩn", expanded=False):
        st.markdown(
            "1. **Nạp bảng lương** `.xlsx` / `.csv` và chọn đúng Sheet tháng.\n"
            "2. **Đối soát cảnh báo**, lọc bộ phận và duyệt ghi chú cá nhân.\n"
            "3. **Xem mặt phiếu PDF** hoặc xuất Báo cáo Tổng hợp trình BGĐ.\n"
            "4. **Gửi email thử** trước khi bấm Phát hành hàng loạt."
        )

# ---------- HERO BANNER & TOP WORKSPACE TABS ----------

render_hero_banner(
    st.session_state.company_name or DEFAULT_COMPANY_NAME,
    st.session_state.company_address or DEFAULT_COMPANY_ADDRESS,
    active_logo_uri,
    smtp_pill_html,
)

tab_dispatch, tab_broadcast, tab_reports, tab_history, tab_settings = st.tabs([
    "📤 Phát hành Phiếu lương",
    "📣 Gửi Mail Thông báo",
    "👁️ Xem PDF & Báo cáo BGĐ",
    "🕒 Nhật ký & Tra cứu Mật khẩu",
    "⚙️ Cấu hình Hệ thống",
])

loaded_valid_payroll = False
working_df = pd.DataFrame()
selected_df = pd.DataFrame()
sheet_meta: dict = {}
payroll_period = "N/A"

# =====================================================================
# TAB 1: PAYSLIP DISPATCH WORKFLOW
# =====================================================================
with tab_dispatch:
    step_bar_slot = st.empty()
    render_workflow_steps(step_bar_slot, has_file=False, has_results=st.session_state.processing_results is not None)

    with st.container(border=True):
        st.markdown("##### 📂 Bước 1 — Nạp dữ liệu bảng lương tháng")
        uploaded_file = st.file_uploader(
            "Chọn hoặc kéo thả file bảng lương Trần Lê (.xlsx / .csv)",
            type=["xlsx", "csv"],
            help="Hỗ trợ workbook Excel nhiều Sheet tháng và mẫu 'BẢNG THANH TOÁN LƯƠNG CHO CBCNV' nhiều dòng tiêu đề.",
        )

        selected_sheet = "CSV"
        if uploaded_file is not None:
            raw_file_bytes = uploaded_file.getvalue()
            try:
                sheet_list, default_sheet = _cached_list_sheets(raw_file_bytes, uploaded_file.name)
                if len(sheet_list) > 1:
                    default_idx = sheet_list.index(default_sheet) if default_sheet in sheet_list else 0
                    selected_sheet = st.selectbox(
                        f"📑 Workbook có {len(sheet_list)} sheet — Chọn Sheet bảng lương cần xử lý",
                        options=sheet_list,
                        index=default_idx,
                        key=f"sheet_sel_{uploaded_file.name}_{len(raw_file_bytes)}",
                    )
                elif sheet_list:
                    selected_sheet = sheet_list[0]
            except Exception as e:
                st.error(f"❌ Không đọc được danh sách sheet của file: {e}")
                uploaded_file = None

    if uploaded_file is not None:
        try:
            df, sheet_meta = _cached_load_payroll(uploaded_file.getvalue(), uploaded_file.name, selected_sheet)
            is_valid, validation_errors = validate_excel_data(df, REQUIRED_COLUMNS)

            if is_valid:
                loaded_valid_payroll = True
                file_sig = f"{uploaded_file.name}:{len(uploaded_file.getvalue())}:{selected_sheet}"
                is_new_file = st.session_state.get("active_file_sig") != file_sig
                if is_new_file:
                    # Reset batch results & temp PDFs so old row indices never bleed into a new file/sheet
                    if st.session_state.temp_dir:
                        cleanup_temp_dir(st.session_state.temp_dir)
                        st.session_state.temp_dir = None
                    st.session_state.processing_results = None
                    st.session_state.results_zip_bytes = b""
                    st.session_state.active_file_sig = file_sig
                    st.session_state.editor_rev = 0
                    st.session_state.editor_state_df = pd.DataFrame(
                        {
                            "Send": True,
                            "PrintNote": False,
                            "Note": df["Note"].astype(str) if "Note" in df.columns else "",
                        },
                        index=df.index,
                    )

                render_workflow_steps(
                    step_bar_slot,
                    has_file=True,
                    has_results=st.session_state.processing_results is not None,
                )
                state_df = st.session_state.editor_state_df
                payroll_period = df["PayrollPeriod"].iloc[0] if "PayrollPeriod" in df.columns else "N/A"
                kpi_slot = st.empty()

                audit_df = audit_payroll_rows(df)
                if is_new_file:
                    log_activity(
                        "Nạp bảng lương",
                        f"Nạp file {uploaded_file.name} (Sheet: {selected_sheet}) — {len(df)} nhân sự",
                        payroll_period=payroll_period,
                        detail=f"Lưu ý đối soát: {len(audit_df)} mục",
                    )
                warn_indices = set(audit_df["row_idx"].tolist()) if not audit_df.empty else set()
                if not audit_df.empty:
                    with st.expander(
                        f"⚠️ Phát hiện {len(audit_df)} lưu ý đối soát trên {len(warn_indices)} nhân sự (Bấm để rà soát chi tiết)",
                        expanded=False,
                    ):
                        audit_disp = audit_df[["EmployeeNumber", "Name", "Department", "Category", "Detail"]].rename(
                            columns={
                                "EmployeeNumber": "Mã NV",
                                "Name": "Họ và tên",
                                "Department": "Bộ phận",
                                "Category": "Loại lưu ý",
                                "Detail": "Chi tiết đối soát",
                            }
                        )
                        st.dataframe(audit_disp, width="stretch", hide_index=True)

                # Step 2: Interactive Data Preview, Search, Selective Send & Note Approval
                with st.expander("📊 Bước 2 — Kiểm duyệt danh sách nhận lương & Duyệt ghi chú in lên PDF", expanded=True):
                    all_depts = [d for d in dict.fromkeys(df["Department"].tolist()) if d] if "Department" in df.columns else []
                    f_c1, f_c2, f_c3, f_c4, f_c5 = st.columns(
                        [2.5, 2.2, 1.45, 1.05, 1.05],
                        gap="small",
                        vertical_alignment="bottom",
                    )
                    with f_c1:
                        selected_depts = st.multiselect(
                            "🏢 Bộ phận / Văn phòng",
                            options=all_depts,
                            default=[],
                            placeholder="Tất cả bộ phận...",
                        )
                    with f_c2:
                        emp_kw = st.text_input(
                            "🔍 Tìm nhanh nhân sự",
                            placeholder="Nhập tên, mã NV hoặc email...",
                        ).strip().lower()
                    with f_c3:
                        only_warn_btn = st.checkbox(
                            f"⚠️ Lưu ý ({len(warn_indices)})",
                            value=False,
                            disabled=not warn_indices,
                            help="Chỉ hiển thị những nhân viên có cảnh báo đối soát",
                        )
                    with f_c4:
                        btn_select_all = st.button(
                            "✅ Chọn hết",
                            width="stretch",
                            help="Tích chọn Gửi tất cả nhân viên đang hiển thị",
                        )
                    with f_c5:
                        btn_deselect_all = st.button(
                            "⬜ Bỏ chọn",
                            width="stretch",
                            help="Bỏ tích Gửi các nhân viên đang hiển thị",
                        )

                    vis_mask = pd.Series(True, index=df.index)
                    if selected_depts:
                        vis_mask &= df["Department"].isin(selected_depts)
                    if emp_kw:
                        kw_match = (
                            df["Name"].str.lower().str.contains(emp_kw, na=False, regex=False)
                            | df["EmployeeNumber"].str.lower().str.contains(emp_kw, na=False, regex=False)
                            | df["Email"].str.lower().str.contains(emp_kw, na=False, regex=False)
                        )
                        vis_mask &= kw_match
                    if only_warn_btn and warn_indices:
                        vis_mask &= df.index.isin(warn_indices)

                    visible_indices = df.index[vis_mask]

                    if btn_select_all:
                        st.session_state.editor_state_df.loc[visible_indices, "Send"] = True
                        st.session_state.editor_rev = st.session_state.get("editor_rev", 0) + 1
                        st.rerun()
                    elif btn_deselect_all:
                        st.session_state.editor_state_df.loc[visible_indices, "Send"] = False
                        st.session_state.editor_rev = st.session_state.get("editor_rev", 0) + 1
                        st.rerun()

                    editor_view = pd.DataFrame(index=visible_indices)
                    editor_view["Send"] = state_df.loc[visible_indices, "Send"]
                    editor_view["Flag"] = ["⚠️" if idx in warn_indices else "" for idx in visible_indices]
                    editor_view["STT"] = df.loc[visible_indices, "STT"] if "STT" in df.columns else ""
                    editor_view["EmployeeNumber"] = df.loc[visible_indices, "EmployeeNumber"]
                    editor_view["Name"] = df.loc[visible_indices, "Name"]
                    editor_view["Department"] = df.loc[visible_indices, "Department"] if "Department" in df.columns else ""
                    editor_view["Position"] = df.loc[visible_indices, "Position"]
                    editor_view["Email"] = df.loc[visible_indices, "Email"]
                    editor_view["WorkDays"] = df.loc[visible_indices, "WorkDays"]
                    editor_view["GrossIncome"] = df.loc[visible_indices, "GrossIncome"].map(lambda x: f"{x:,.0f}")
                    editor_view["TotalInsurance"] = df.loc[visible_indices, "TotalInsurance"].map(lambda x: f"{x:,.0f}")
                    editor_view["PersonalIncomeTax"] = df.loc[visible_indices, "PersonalIncomeTax"].map(lambda x: f"{x:,.0f}")
                    editor_view["NetPay"] = df.loc[visible_indices, "NetPay"].map(lambda x: f"{x:,.0f}")
                    editor_view["PrintNote"] = state_df.loc[visible_indices, "PrintNote"]
                    editor_view["Note"] = state_df.loc[visible_indices, "Note"]

                    edited_view = st.data_editor(
                        editor_view,
                        width="stretch",
                        height=350,
                        hide_index=True,
                        disabled=[
                            "Flag", "STT", "EmployeeNumber", "Name", "Department", "Position",
                            "Email", "WorkDays", "GrossIncome", "TotalInsurance",
                            "PersonalIncomeTax", "NetPay",
                        ],
                        column_config={
                            "Send": st.column_config.CheckboxColumn("Gửi", help="Tích để xuất PDF / gửi email cho nhân viên này"),
                            "Flag": st.column_config.TextColumn("Lưu ý", width="small"),
                            "STT": st.column_config.TextColumn("STT", width="small"),
                            "EmployeeNumber": st.column_config.TextColumn("Mã NV", width="small"),
                            "Name": st.column_config.TextColumn("Họ và tên"),
                            "Department": st.column_config.TextColumn("Bộ phận"),
                            "Position": st.column_config.TextColumn("Chức vụ"),
                            "Email": st.column_config.TextColumn("Email"),
                            "WorkDays": st.column_config.NumberColumn("Công chính", format="%.1f"),
                            "GrossIncome": st.column_config.TextColumn("Tổng thu nhập"),
                            "TotalInsurance": st.column_config.TextColumn("BH NLĐ"),
                            "PersonalIncomeTax": st.column_config.TextColumn("Thuế TNCN"),
                            "NetPay": st.column_config.TextColumn("Thực lĩnh CK"),
                            "PrintNote": st.column_config.CheckboxColumn("In Ghi chú", help="Tích nếu muốn in dòng Ghi chú này lên phiếu PDF"),
                            "Note": st.column_config.TextColumn("Ghi chú (sửa được)", width="medium"),
                        },
                        key=f"payroll_editor_{file_sig}_{st.session_state.get('editor_rev', 0)}_{'|'.join(selected_depts)}_{emp_kw}_{only_warn_btn}",
                    )

                    state_df.loc[visible_indices, ["Send", "PrintNote", "Note"]] = (
                        edited_view[["Send", "PrintNote", "Note"]].to_numpy()
                    )

                    working_df = df.copy()
                    working_df["Note"] = state_df["Note"]
                    working_df["PrintNote"] = state_df["PrintNote"]
                    st.session_state.df = working_df
                    selected_df = working_df[state_df["Send"].astype(bool)]

                    render_kpi_cards(
                        kpi_slot,
                        payroll_period=payroll_period,
                        working_df=working_df,
                        selected_df=selected_df,
                        dept_cnt=len(all_depts),
                    )

                # Options & Announcement
                with st.container(border=True):
                    st.markdown("##### ⚙️ Tùy chọn bảo mật, lời nhắn tháng & chế độ phát hành")
                    opt_c1, opt_c2, opt_c3 = st.columns([2, 2, 1.2], vertical_alignment="bottom")
                    with opt_c1:
                        use_random_password = st.checkbox(
                            "🔒 Đặt mật khẩu PDF ngẫu nhiên 6 ký tự (gửi kèm trong email)",
                            value=True,
                        )
                    with opt_c2:
                        dry_run = st.checkbox(
                            "🧪 Chế độ Chạy thử (chỉ xuất file PDF ra máy, không gửi email)",
                            value=False,
                        )
                    with opt_c3:
                        send_delay_sec = st.number_input(
                            "⏱️ Nhịp nghỉ (giây/mail)",
                            min_value=0.0,
                            max_value=10.0,
                            value=0.5,
                            step=0.1,
                            help="Khoảng nghỉ giữa mỗi email giúp tránh bị máy chủ khóa tạm thời khi gửi đông người.",
                        )
                    custom_email_note = st.text_area(
                        "📝 Lời nhắn thông báo bổ sung trong nội dung email kỳ này (tùy chọn)",
                        placeholder="Ví dụ: Anh/chị vui lòng kiểm tra phiếu lương và phản hồi về Phòng HCNS trước 17h00 ngày 05/12/2026.",
                        height=68,
                    )

                # Multi-row Test Email Sender
                with st.expander("📨 Gửi thử email kiểm tra trước khi phát hành hàng loạt", expanded=False):
                    hdr_c1, hdr_c2, hdr_c3 = st.columns([5, 5, 1])
                    hdr_c1.markdown("**Chọn nhân viên mẫu để xuất phiếu thử**")
                    hdr_c2.markdown("**Nhập email nhận bản thử** *(cách nhau dấu `,` nếu gửi nhiều)*")

                    emp_options = list(range(len(working_df)))
                    for row_item in st.session_state.test_send_rows:
                        rid = row_item["id"]
                        emp_key = f"test_emp_{rid}"
                        mail_key = f"test_mail_{rid}"
                        if st.session_state.get(emp_key, 0) >= len(working_df):
                            st.session_state[emp_key] = 0

                        r_c1, r_c2, r_c3 = st.columns([5, 5, 1])
                        with r_c1:
                            st.selectbox(
                                "Nhân viên mẫu",
                                options=emp_options,
                                format_func=lambda i: f"{working_df.iloc[i].get('STT') or i + 1}. {working_df.iloc[i]['EmployeeNumber']} — {working_df.iloc[i]['Name']}",
                                label_visibility="collapsed",
                                key=emp_key,
                            )
                        with r_c2:
                            st.text_input(
                                "Email nhận bản thử",
                                placeholder="nhap-email-nhan-test@gmail.com",
                                label_visibility="collapsed",
                                key=mail_key,
                            )
                        with r_c3:
                            st.button(
                                "✕",
                                key=f"del_test_{rid}",
                                width="stretch",
                                disabled=len(st.session_state.test_send_rows) <= 1,
                                on_click=_remove_test_row,
                                args=(rid,),
                            )

                    act_add_col, act_send_col = st.columns([1, 3])
                    with act_add_col:
                        st.button("➕ Thêm hàng", width="stretch", on_click=_add_test_row, args=(len(working_df),))
                    with act_send_col:
                        send_test_clicked = st.button("📨 Gửi email thử theo danh sách trên", width="stretch")

                    if send_test_clicked:
                        test_jobs = []
                        input_errors = []
                        for row_no, row_item in enumerate(st.session_state.test_send_rows, start=1):
                            rid = row_item["id"]
                            e_idx = st.session_state.get(f"test_emp_{rid}", 0)
                            raw_emails = (st.session_state.get(f"test_mail_{rid}", "") or "").strip()
                            addrs = [a.strip() for a in re.split(r"[,;]+", raw_emails) if a.strip()]
                            if not addrs:
                                input_errors.append(f"Hàng {row_no}: Chưa nhập địa chỉ email nhận bản thử.")
                                continue
                            for addr in addrs:
                                if not validate_email(addr):
                                    input_errors.append(f"Hàng {row_no}: Email `{addr}` không đúng định dạng.")
                                else:
                                    test_jobs.append((row_no, e_idx, addr))

                        if input_errors:
                            for err in input_errors:
                                st.error(f"❌ {err}")
                        elif not st.session_state.config_loaded:
                            st.error("❌ Chưa cấu hình tài khoản SMTP. Vui lòng thiết lập tại tab **Cấu hình Hệ thống**.")
                        else:
                            with st.spinner(f"Đang tạo PDF và gửi {len(test_jobs)} email thử..."):
                                test_company_cfg = _build_company_config(sheet_meta)
                                tester = _build_email_sender(test_company_cfg["company_name"])
                                conn_ok, conn_msg = tester.connect()
                                if not conn_ok:
                                    st.session_state.smtp_state = "failed"
                                    log_activity(
                                        "Gửi mail thử",
                                        f"Không kết nối được SMTP khi gửi thử ({len(test_jobs)} email)",
                                        payroll_period=payroll_period,
                                        detail=conn_msg,
                                        status="Thất bại",
                                    )
                                    st.error(f"❌ Không kết nối được máy chủ SMTP: {conn_msg}")
                                else:
                                    st.session_state.smtp_state = "verified"
                                    test_ok_cnt = 0
                                    test_targets = []
                                    with tempfile.TemporaryDirectory() as tmp_test_dir:
                                        for row_no, e_idx, target_addr in test_jobs:
                                            sample_row = working_df.iloc[e_idx]
                                            row_pwd = str(sample_row.get("PDFPassword", "")).strip()
                                            test_pwd = row_pwd or (generate_pdf_password(6) if use_random_password else None)
                                            test_pdf = create_payslip_pdf(
                                                sample_row,
                                                output_dir=tmp_test_dir,
                                                logo_path=_valid_logo_path(st.session_state.company_logo_path),
                                                company_config=test_company_cfg,
                                                pdf_password=test_pwd,
                                            )
                                            send_ok, send_msg, _ = tester.send_payslip(
                                                sample_row,
                                                test_pdf,
                                                pdf_password=test_pwd,
                                                to_override=target_addr,
                                                is_test=True,
                                                custom_note=custom_email_note,
                                            )
                                            db_test_warn = ""
                                            try:
                                                record_sent(
                                                    payroll_period=sample_row["PayrollPeriod"],
                                                    emp_no=sample_row["EmployeeNumber"],
                                                    name=sample_row["Name"],
                                                    email=target_addr,
                                                    net_pay=float(sample_row["NetPay"]),
                                                    pdf_password=test_pwd or "",
                                                    dispatch_mode="test",
                                                    status="Đã gửi" if send_ok else "Thất bại",
                                                    detail=f"Phiếu mẫu của {sample_row['Email']} gửi tới {target_addr} — {send_msg}",
                                                )
                                            except Exception as db_err:
                                                db_test_warn = f" *(⚠️ Lỗi ghi CSDL: {db_err})*"
                                            test_targets.append(target_addr)
                                            if send_ok:
                                                test_ok_cnt += 1
                                                pwd_info = f" | Mật khẩu mở PDF: `{test_pwd}`" if test_pwd else ""
                                                st.success(
                                                    f"✅ Hàng {row_no}: Đã gửi phiếu của **{sample_row['Name']}** tới **{target_addr}**{pwd_info}{db_test_warn}"
                                                )
                                            else:
                                                st.error(f"❌ Hàng {row_no} ({target_addr}): {send_msg}")
                                    tester.disconnect()
                                    log_activity(
                                        "Gửi mail thử",
                                        f"Gửi email thử: {test_ok_cnt}/{len(test_jobs)} thành công",
                                        payroll_period=payroll_period,
                                        detail=f"Người nhận: {', '.join(test_targets[:5])}",
                                        status="Thành công" if test_ok_cnt == len(test_jobs) else ("Cảnh báo" if test_ok_cnt > 0 else "Thất bại"),
                                    )

                # Step 3: Final Dispatch Card
                with st.container(border=True):
                    st.markdown("##### 🚀 Bước 3 — Phát hành Phiếu lương")
                    if dry_run:
                        st.markdown("**📁 Vị trí lưu file PDF chạy thử**")
                        dir_col, btn_col = st.columns([4, 1])
                        with btn_col:
                            if st.button("📂 Chọn thư mục...", width="stretch"):
                                st.session_state.browse_dir = st.session_state.output_directory
                                open_folder_picker_dialog()
                        with dir_col:
                            st.info(f"📍 `{st.session_state.output_directory or 'Chưa chọn thư mục'}`")

                    run_df = selected_df
                    if not dry_run and not selected_df.empty:
                        already_sent = get_sent_emails_for_period(payroll_period)
                        dup_mask = selected_df["Email"].str.lower().isin(already_sent)
                        if dup_mask.any():
                            dup_cnt = int(dup_mask.sum())
                            st.warning(
                                f"⚠️ Sổ lịch sử ghi nhận kỳ **{payroll_period}** đã gửi thành công cho "
                                f"**{dup_cnt}/{len(selected_df)}** nhân sự đang chọn."
                            )
                            skip_sent = st.checkbox(
                                "⏭️ Tự động bỏ qua nhân sự đã nhận phiếu lương kỳ này (chống gửi trùng)",
                                value=True,
                            )
                            if skip_sent:
                                run_df = selected_df[~dup_mask]

                    missing_requirements = []
                    if run_df.empty:
                        missing_requirements.append(
                            "Không có nhân sự nào cần xử lý (hãy tích chọn nhân sự hoặc mở khóa tại tab Nhật ký nếu cần gửi đính chính)."
                        )
                    if not dry_run and not st.session_state.config_loaded:
                        missing_requirements.append("Chưa thiết lập tài khoản SMTP (vào tab **Cấu hình Hệ thống** để điền & lưu).")
                    if dry_run:
                        if not st.session_state.output_directory:
                            missing_requirements.append("Vui lòng chọn thư mục lưu file PDF.")
                        elif Path(st.session_state.output_directory).exists() and not Path(st.session_state.output_directory).is_dir():
                            missing_requirements.append(f"Đường dẫn không phải thư mục hợp lệ: {st.session_state.output_directory}")

                    can_send = len(missing_requirements) == 0
                    if missing_requirements:
                        st.warning("⚠️ **Chưa thể bắt đầu:**\n" + "\n".join(f"• {r}" for r in missing_requirements))

                    st.session_state.last_custom_note = custom_email_note
                    st.session_state.last_send_delay = float(send_delay_sec)
                    st.session_state.last_use_random_pwd = bool(use_random_password)
                    st.session_state.last_sheet_meta = sheet_meta

                    action_label = (
                        f"🧪 Xuất thử file PDF ({len(run_df)} nhân viên)"
                        if dry_run else
                        f"🚀 Phát hành Email Phiếu lương ({len(run_df)} nhân viên)"
                    )
                    clicked_dispatch = st.button(action_label, type="primary", width="stretch", disabled=not can_send)
                    if clicked_dispatch and not dry_run:
                        open_confirm_send_dialog(
                            recipient_count=len(run_df),
                            payroll_period=payroll_period,
                            total_net_pay=float(run_df["NetPay"].sum()),
                            smtp_from=str(st.session_state.smtp_from or st.session_state.smtp_email),
                            use_random_password=bool(use_random_password),
                            warning_count=len(audit_df),
                            custom_note=custom_email_note,
                        )

                    execute_now = (clicked_dispatch and dry_run) or bool(st.session_state.pop("confirmed_live_dispatch", False))
                    if execute_now and can_send:
                        if dry_run:
                            pdf_output_dir = st.session_state.output_directory
                        else:
                            if st.session_state.temp_dir is None:
                                st.session_state.temp_dir = _make_temp_dir()
                            pdf_output_dir = st.session_state.temp_dir

                        company_config = _build_company_config(sheet_meta)
                        results, quota_exceeded, conn_err = _process_employees(
                            run_df,
                            dry_run=dry_run,
                            use_random_password=use_random_password,
                            custom_note=custom_email_note,
                            send_delay_sec=float(send_delay_sec),
                            pdf_output_dir=pdf_output_dir,
                            company_config=company_config,
                            logo_path=st.session_state.company_logo_path,
                        )
                        if conn_err:
                            log_activity(
                                "Gửi mail thật",
                                f"Kết nối SMTP thất bại khi phát hành ({len(run_df)} nhân sự)",
                                payroll_period=payroll_period,
                                detail=conn_err,
                                status="Thất bại",
                            )
                            st.error(conn_err)
                        elif results is not None:
                            results_df_out = pd.DataFrame(results)
                            st.session_state.processing_results = results_df_out
                            st.session_state.results_zip_bytes = _build_zip_bytes(results_df_out)
                            if dry_run:
                                ok_cnt = sum(1 for r in results if r["Status"] == "Đã tạo PDF")
                                log_activity(
                                    "Xuất PDF chạy thử",
                                    f"Xuất {ok_cnt}/{len(run_df)} file PDF chạy thử",
                                    payroll_period=payroll_period,
                                    detail=f"Thư mục: {pdf_output_dir} | Mật khẩu PDF: {'Có' if use_random_password else 'Không'}",
                                    status="Thành công" if ok_cnt == len(run_df) else "Cảnh báo",
                                )
                            else:
                                sent_cnt = sum(1 for r in results if r["Status"] == "Đã gửi")
                                fail_cnt = len(results) - sent_cnt
                                log_activity(
                                    "Gửi mail thật",
                                    f"Phát hành phiếu lương: {sent_cnt}/{len(run_df)} thành công",
                                    payroll_period=payroll_period,
                                    detail=f"Lỗi/chưa gửi: {fail_cnt} | Từ: {st.session_state.smtp_from or st.session_state.smtp_email}",
                                    status="Thành công" if fail_cnt == 0 else ("Cảnh báo" if sent_cnt > 0 else "Thất bại"),
                                )
                            if quota_exceeded:
                                sent_count = sum(1 for r in results if r["Status"] == "Đã gửi")
                                st.error(f"⚠️ Chạm hạn mức gửi mail của máy chủ! Đã gửi: {sent_count} | Còn lại: {len(run_df) - sent_count}")
                            elif dry_run:
                                st.toast(f"✅ Đã xuất PDF tại: {pdf_output_dir}")
                            else:
                                st.toast("✅ Đã hoàn tất phát hành phiếu lương!")
                            st.rerun()

            else:
                st.error("❌ Dữ liệu bảng lương chưa hợp lệ để xử lý!")
                for error in validation_errors:
                    st.error(f"• {error}")
                st.info(
                    "💡 **Gợi ý khắc phục:** Kiểm tra xem bạn đã chọn đúng Sheet bảng lương tháng chưa, "
                    "hoặc tải biểu mẫu chuẩn ở thanh bên trái để đối chiếu cột dữ liệu."
                )

        except Exception as e:
            st.error(f"❌ Lỗi khi đọc file bảng lương: {e}")

    # Batch Results & 1-Click Retry
    if st.session_state.processing_results is not None:
        results_df = st.session_state.processing_results
        with st.expander("📋 Kết quả xử lý phiên vừa chạy", expanded=True):
            c1, c2, c3 = st.columns(3)
            c1.metric("✅ Thành công", len(results_df[results_df["Status"].isin(["Đã gửi", "Đã tạo PDF"])]))
            c2.metric("❌ Thất bại / Chưa gửi", len(results_df[results_df["Status"].isin(["Thất bại", "Vượt hạn mức"])]))
            c3.metric("⚠️ Lỗi", len(results_df[results_df["Status"] == "Lỗi"]))

            res_cols = [c for c in ["Employee", "Email", "PDFPassword", "Status", "Message"] if c in results_df.columns]
            display_df = results_df[res_cols].rename(
                columns={
                    "Employee": "Nhân viên",
                    "PDFPassword": "Mật khẩu PDF",
                    "Status": "Trạng thái",
                    "Message": "Chi tiết",
                }
            )
            st.dataframe(display_df, width="stretch", hide_index=True)

            failed_rows_df = results_df[results_df["Status"].isin(["Thất bại", "Lỗi", "Vượt hạn mức"])]
            if not failed_rows_df.empty and st.session_state.get("df") is not None and "_row_idx" in results_df.columns:
                if st.button(f"🔄 Chỉ gửi lại {len(failed_rows_df)} nhân sự bị lỗi / vượt hạn mức", type="primary", width="stretch"):
                    if st.session_state.temp_dir is None:
                        st.session_state.temp_dir = _make_temp_dir()
                    retry_indices = [i for i in failed_rows_df["_row_idx"].tolist() if i in st.session_state.df.index]
                    retry_target_df = st.session_state.df.loc[retry_indices]
                    retry_cfg = _build_company_config(st.session_state.get("last_sheet_meta", {}))
                    retried_list, _, retry_err = _process_employees(
                        retry_target_df,
                        dry_run=False,
                        use_random_password=st.session_state.get("last_use_random_pwd", True),
                        custom_note=st.session_state.get("last_custom_note", ""),
                        send_delay_sec=st.session_state.get("last_send_delay", 0.5),
                        pdf_output_dir=st.session_state.temp_dir,
                        company_config=retry_cfg,
                        logo_path=st.session_state.company_logo_path,
                    )
                    if retry_err:
                        log_activity(
                            "Gửi mail thật",
                            f"Gửi bù thất bại do lỗi kết nối ({len(retry_target_df)} nhân sự)",
                            payroll_period=payroll_period,
                            detail=retry_err,
                            status="Thất bại",
                        )
                        st.error(retry_err)
                    elif retried_list is not None:
                        retry_ok = sum(1 for r in retried_list if r["Status"] == "Đã gửi")
                        log_activity(
                            "Gửi mail thật",
                            f"Gửi bù dòng lỗi: {retry_ok}/{len(retry_target_df)} thành công",
                            payroll_period=payroll_period,
                            status="Thành công" if retry_ok == len(retry_target_df) else ("Cảnh báo" if retry_ok > 0 else "Thất bại"),
                        )
                        updated_df = results_df.copy()
                        for item in retried_list:
                            match = updated_df["_row_idx"] == item["_row_idx"]
                            for col_k, val_k in item.items():
                                updated_df.loc[match, col_k] = val_k
                        st.session_state.processing_results = updated_df
                        st.session_state.results_zip_bytes = _build_zip_bytes(updated_df)
                        st.rerun()

            dl_c1, dl_c2, dl_c3 = st.columns(3)
            with dl_c1:
                st.download_button(
                    "📄 Tải báo cáo kết quả (.csv)",
                    data=display_df.to_csv(index=False).encode("utf-8-sig"),
                    file_name="ket_qua_phat_hanh_luong.csv",
                    mime="text/csv",
                    width="stretch",
                )
            with dl_c2:
                zip_bytes = st.session_state.get("results_zip_bytes") or b""
                st.download_button(
                    "📦 Tải toàn bộ PDF đã tạo (.zip)",
                    data=zip_bytes,
                    file_name="phieu_luong_batch.zip",
                    mime="application/zip",
                    width="stretch",
                    disabled=not zip_bytes,
                )
            with dl_c3:
                if st.button("🗑️ Đóng & xóa file tạm", width="stretch"):
                    if st.session_state.temp_dir:
                        cleanup_temp_dir(st.session_state.temp_dir)
                        st.session_state.temp_dir = None
                    st.session_state.processing_results = None
                    st.session_state.results_zip_bytes = b""
                    st.rerun()

# =====================================================================
# TAB 2: CUSTOM BULK EMAIL ANNOUNCEMENT (1 / MANY / ALL COMPANY)
# =====================================================================
with tab_broadcast:
    comp_disp = st.session_state.company_name or DEFAULT_COMPANY_NAME
    with st.container(border=True):
        st.markdown("##### 👥 Bước 1 — Chọn phạm vi & Danh sách người nhận")
        bc_scope = st.radio(
            "Phạm vi gửi",
            options=[
                "👤 Gửi 1 người",
                "👥 Gửi nhiều người (Chọn hoặc nhập)",
                "🏢 Gửi Toàn công ty",
            ],
            horizontal=True,
            key="bc_scope_radio",
        )

        # Persistent Company Directory (pre-populated in SQLite)
        dir_df = list_known_contacts()
        tab1_recs = working_df[["EmployeeNumber", "Name", "Department", "Email"]].to_dict("records") if (loaded_valid_payroll and not working_df.empty) else None
        if dir_df.empty and tab1_recs:
            base_roster_df = working_df[["EmployeeNumber", "Name", "Department", "Email"]].copy()
            roster_source_label = f"bảng lương đang nạp ở Tab 1 ({len(base_roster_df)} nhân sự)"
        else:
            base_roster_df = dir_df.copy()
            roster_source_label = f"Danh bạ Công ty lưu sẵn ({len(base_roster_df)} nhân sự)" if not dir_df.empty else ""

        dir_flash_ok = st.session_state.pop("bc_dir_ok", None)
        if dir_flash_ok:
            st.success(dir_flash_ok)
        dir_flash_err = st.session_state.pop("bc_dir_err", None)
        if dir_flash_err:
            st.error(dir_flash_err)

        selected_recipients: list[dict] = []
        invalid_manual_addrs: list[str] = []

        if bc_scope == "👤 Gửi 1 người":
            s_c1, s_c2, s_add = st.columns([1.4, 2.3, 0.9], vertical_alignment="bottom")
            pick_options = ["✍️ Nhập địa chỉ email trực tiếp"]
            roster_rows = base_roster_df.to_dict("records") if not base_roster_df.empty else []
            existing_mails_single = {str(r.get("Email", "")).strip().lower() for r in roster_rows if r.get("Email")}
            for idx_r, r_item in enumerate(roster_rows, start=1):
                lbl = f"{idx_r}. {r_item.get('EmployeeNumber') or 'NV'} — {r_item['Name']} ({r_item['Email']})"
                pick_options.append(lbl)

            with s_c1:
                picked = st.selectbox("Chọn nhanh nhân sự hoặc nhập tay", options=pick_options, key="bc_single_pick")
            with s_c2:
                if picked == "✍️ Nhập địa chỉ email trực tiếp":
                    in1, in2 = st.columns([1.6, 1])
                    with in1:
                        single_mail = st.text_input(
                            "Email người nhận (*)",
                            placeholder="nguoinhan@tranlecorp.com.vn hoặc gmail...",
                            key="bc_single_mail",
                        ).strip()
                    with in2:
                        single_name = st.text_input(
                            "Tên người nhận (cho biến {name})",
                            placeholder="Anh/Chị Nguyễn Văn A",
                            key="bc_single_name",
                        ).strip()
                    if single_mail:
                        if validate_email(single_mail):
                            selected_recipients = [{"EmployeeNumber": "", "Name": single_name or single_mail.split("@")[0], "Department": "", "Email": single_mail}]
                        else:
                            invalid_manual_addrs = [single_mail]
                else:
                    picked_idx = pick_options.index(picked) - 1
                    chosen = roster_rows[picked_idx]
                    st.info(f"📧 Sẽ gửi tới **{chosen['Name']}** — `{chosen['Email']}`")
                    selected_recipients = [chosen]
            with s_add:
                if st.button("➕ Thêm email", width="stretch", key="btn_single_add_dlg"):
                    open_contact_form_dialog(mode="add", existing_emails=existing_mails_single)

        elif bc_scope == "👥 Gửi nhiều người (Chọn hoặc nhập)":
            picked_rows = _render_modern_directory(base_roster_df, tab1_recs)
            selected_recipients.extend(picked_rows)
            extra_raw = st.text_area(
                "Hoặc nhập thêm email ngoài danh bạ (cách nhau bởi dấu phẩy `,`, chấm phẩy `;` hoặc xuống dòng)",
                placeholder="a@tranlecorp.com.vn, b@gmail.com\nc@tranlecorp.com.vn",
                height=72,
                key="bc_manual_multi",
            )
            manual_ok, invalid_manual_addrs = _parse_manual_emails(extra_raw)
            selected_recipients.extend(manual_ok)
        else:
            if base_roster_df.empty:
                st.info("📂 Danh bạ hiện đang trống. Bấm **➕ Thêm email** hoặc **📥 Nhập Excel** để tạo danh sách.")
            else:
                selected_recipients = base_roster_df.to_dict("records")
                st.success(f"🏢 Đã tự động nạp toàn công ty từ {roster_source_label}.")
            with st.expander(f"📒 Xem & Quản lý Danh bạ Công ty — Thêm / Sửa / Xóa ({len(base_roster_df)} người)", expanded=False):
                _render_modern_directory(base_roster_df, tab1_recs, selection_for_send=False)

        selected_recipients = _dedupe_contacts(selected_recipients)
        if invalid_manual_addrs:
            st.error(f"❌ Email sai định dạng: {', '.join(invalid_manual_addrs)}")
        st.caption(f"🎯 Tổng số người nhận hợp lệ (đã lọc trùng): **{len(selected_recipients)}** người")

    with st.container(border=True):
        st.markdown("##### ✍️ Bước 2 — Thiết kế Header, Tiêu đề & Nội dung Email")
        h1, h2 = st.columns(2)
        with h1:
            bc_header = st.text_input(
                "Header đầu thư (Dòng tiêu đề lớn nổi bật bên trong Email)",
                value="THÔNG BÁO TỪ PHÒNG HÀNH CHÍNH NHÂN SỰ",
                key="bc_header_input",
            )
            bc_sender_label = st.text_input(
                "Tên người gửi hiển thị",
                value=f"Phòng HCNS - {comp_disp}",
                key="bc_sender_input",
            )
        with h2:
            bc_subject = st.text_input(
                "Tiêu đề Email (Subject)",
                value=f"Thông báo nội bộ — {comp_disp}",
                help="Có thể dùng {name} hoặc {email} để chèn tự động tên từng người nhận.",
                key="bc_subject_input",
            )
            bc_delay = st.number_input(
                "⏱️ Nhịp nghỉ giữa mỗi email (giây)",
                min_value=0.0,
                max_value=10.0,
                value=0.5,
                step=0.1,
                key="bc_delay_input",
            )

        bc_body = st.text_area(
            "Nội dung Email (hỗ trợ biến `{name}`, `{email}` và xuống dòng tự nhiên)",
            value=(
                "Kính gửi {name},\n\n"
                "Phòng Hành chính Nhân sự xin thông báo đến Anh/Chị nội dung sau:\n"
                "- ...\n\n"
                "Anh/Chị vui lòng theo dõi và phối hợp thực hiện.\n"
                "Nếu có thắc mắc, xin vui lòng phản hồi trực tiếp lại email này."
            ),
            height=170,
            key="bc_body_input",
        )
        bc_files = st.file_uploader(
            "📎 Đính kèm tài liệu / thông báo PDF, Word, Excel (tùy chọn, chọn được nhiều file)",
            accept_multiple_files=True,
            key="bc_attach_uploader",
        )
        bc_attachments = [(f.name, f.getvalue()) for f in bc_files] if bc_files else []

        sample_rec = selected_recipients[0] if selected_recipients else {"Name": "Nguyễn Văn An", "Email": "an.nv@tranlecorp.com.vn"}
        p_subj, _, _, p_html = render_custom_email_content(
            recipient_name=sample_rec["Name"],
            recipient_email=sample_rec["Email"],
            sender_name=bc_sender_label or f"Phòng HCNS - {comp_disp}",
            reply_to=st.session_state.smtp_from or st.session_state.smtp_email,
            subject=bc_subject,
            header_title=bc_header,
            body_text=bc_body,
        )
        with st.expander("👁️ Xem trước giao diện Email thực tế trước khi gửi", expanded=False):
            st.caption(f"**Subject:** `{p_subj}`" + (f" | **Đính kèm ({len(bc_attachments)}):** {', '.join(n for n, _ in bc_attachments)}" if bc_attachments else ""))
            components.html(p_html, height=390, scrolling=True)

    # Dispatch Button & Validation
    bc_errors = []
    if not selected_recipients:
        bc_errors.append("Chưa có người nhận email hợp lệ")
    if not bc_subject.strip():
        bc_errors.append("Tiêu đề Email (Subject) không được để trống")
    if not bc_body.strip():
        bc_errors.append("Nội dung Email không được để trống")
    if not st.session_state.config_loaded:
        bc_errors.append("Chưa nạp cấu hình SMTP (bên thanh trái hoặc Tab Cấu hình)")

    if bc_errors:
        st.warning("⚠️ **Chưa thể gửi:** " + " • ".join(bc_errors))

    if st.button(
        f"📣 Gửi Email Thông báo ({len(selected_recipients)} người)",
        type="primary",
        width="stretch",
        disabled=bool(bc_errors),
        key="btn_bc_open_confirm",
    ):
        open_confirm_broadcast_dialog(
            recipient_count=len(selected_recipients),
            scope_label=bc_scope,
            subject=bc_subject.strip(),
            header_title=bc_header.strip() or bc_subject.strip(),
            smtp_from=st.session_state.smtp_from or st.session_state.smtp_email,
            attachment_names=[n for n, _ in bc_attachments],
        )

    if st.session_state.pop("confirmed_broadcast_send", False):
        st.session_state.broadcast_params = {
            "recipients": selected_recipients,
            "subject": bc_subject.strip(),
            "header_title": bc_header.strip() or bc_subject.strip(),
            "body_text": bc_body,
            "sender_label": bc_sender_label.strip(),
            "attachments": bc_attachments,
            "send_delay_sec": float(bc_delay),
            "scope": bc_scope,
        }
        bc_res, bc_quota, bc_conn_err = _run_broadcast_ui(
            selected_recipients,
            subject=bc_subject.strip(),
            header_title=bc_header.strip() or bc_subject.strip(),
            body_text=bc_body,
            sender_label=bc_sender_label.strip(),
            attachments=bc_attachments,
            send_delay_sec=float(bc_delay),
            comp_name=comp_disp,
        )
        if bc_conn_err:
            st.error(bc_conn_err)
        elif bc_res is not None:
            bc_df = pd.DataFrame(bc_res)
            st.session_state.broadcast_results = bc_df
            sent_n = int((bc_df["Status"] == "Đã gửi").sum())
            fail_n = len(bc_df) - sent_n
            log_activity(
                "Gửi mail thông báo",
                f"{bc_scope}: {sent_n}/{len(bc_df)} thành công — {bc_subject.strip()}",
                detail=f"Header: {bc_header.strip()} | Đính kèm: {len(bc_attachments)} file" + (" | Vượt hạn mức" if bc_quota else ""),
                status="Thành công" if fail_n == 0 else "Cảnh báo",
            )
            st.rerun()

    if st.session_state.get("broadcast_results") is not None:
        bc_res_df = st.session_state.broadcast_results
        with st.expander("📋 Kết quả Gửi Mail Thông báo", expanded=True):
            r1, r2 = st.columns(2)
            r1.metric("✅ Đã gửi", int((bc_res_df["Status"] == "Đã gửi").sum()))
            r2.metric("❌ Lỗi / Vượt hạn mức", int((bc_res_df["Status"] != "Đã gửi").sum()))
            disp_bc = bc_res_df[["Name", "Email", "Status", "Message"]].rename(
                columns={"Name": "Người nhận", "Status": "Trạng thái", "Message": "Chi tiết"}
            )
            st.dataframe(disp_bc, width="stretch", hide_index=True)

            retry_bc_rows = bc_res_df[bc_res_df["Status"] != "Đã gửi"]
            bp = st.session_state.get("broadcast_params") or {}
            if not retry_bc_rows.empty and bp.get("recipients"):
                if st.button(f"🔄 Chỉ gửi lại {len(retry_bc_rows)} người bị lỗi / vượt hạn mức", type="primary", width="stretch", key="btn_bc_retry"):
                    retry_targets = [
                        {"_row_idx": int(r["_row_idx"]), "Name": r["Name"], "Email": r["Email"]}
                        for _, r in retry_bc_rows.iterrows()
                    ]
                    ret_list, _, ret_err = _run_broadcast_ui(
                        retry_targets,
                        subject=bp["subject"],
                        header_title=bp["header_title"],
                        body_text=bp["body_text"],
                        sender_label=bp.get("sender_label", ""),
                        attachments=bp.get("attachments", []),
                        send_delay_sec=float(bp.get("send_delay_sec", 0.5)),
                        comp_name=comp_disp,
                    )
                    if ret_err:
                        st.error(ret_err)
                    elif ret_list is not None:
                        upd_bc = bc_res_df.copy()
                        for it in ret_list:
                            m = upd_bc["Email"].str.lower() == str(it["Email"]).lower()
                            for ck, vk in it.items():
                                upd_bc.loc[m, ck] = vk
                        st.session_state.broadcast_results = upd_bc
                        ret_ok = sum(1 for it in ret_list if it.get("Status") == "Đã gửi")
                        log_activity(
                            "Gửi bù thông báo",
                            f"Gửi lại {ret_ok}/{len(ret_list)} người thành công — {bp['subject']}",
                            status="Thành công" if ret_ok == len(ret_list) else "Cảnh báo",
                        )
                        st.rerun()

            d1, d2 = st.columns(2)
            d1.download_button(
                "📄 Tải kết quả (.csv)",
                data=disp_bc.to_csv(index=False).encode("utf-8-sig"),
                file_name="ket_qua_gui_thong_bao.csv",
                mime="text/csv",
                width="stretch",
            )
            if d2.button("🗑️ Xóa kết quả thông báo", width="stretch", key="btn_bc_clear"):
                st.session_state.broadcast_results = None
                st.rerun()


# =====================================================================
# TAB 3: LIVE PDF PREVIEW & EXECUTIVE SUMMARY (PDF + EXCEL)
# =====================================================================
with tab_reports:
    if not loaded_valid_payroll:
        st.info("📂 Vui lòng tải file bảng lương hợp lệ tại tab **📤 Phát hành Phiếu lương** để xem trước PDF và xuất báo cáo tổng hợp trình Ban Giám Đốc.")
    else:
        if not has_unicode_pdf_font():
            st.warning("⚠️ Hệ thống chưa tìm thấy font Unicode tiếng Việt (Arial / DejaVuSans). Hãy chép `DejaVuSans.ttf` vào thư mục `assets/` để tránh lỗi dấu trên PDF.")

        preview_cfg = _build_company_config(sheet_meta)
        logo_valid = _valid_logo_path(st.session_state.company_logo_path)

        with st.container(border=True):
            st.markdown("##### 📄 Xem & Tải Mặt phiếu lương nhân viên")
            p_c1, p_c2, p_c3 = st.columns([3.5, 1.3, 1.5], vertical_alignment="bottom")
            with p_c1:
                prev_idx = st.selectbox(
                    "Chọn nhân sự",
                    options=list(range(len(working_df))),
                    format_func=lambda i: f"{working_df.iloc[i].get('STT') or i + 1}. {working_df.iloc[i]['EmployeeNumber']} — {working_df.iloc[i]['Name']} ({working_df.iloc[i].get('Department') or 'Khối chung'})",
                    key="live_preview_emp_idx",
                )
            prev_bytes, prev_name = _cached_employee_pdf(working_df.iloc[prev_idx].to_dict(), logo_valid, preview_cfg)
            with p_c2:
                prev_emp_label = f"{working_df.iloc[prev_idx]['EmployeeNumber']} — {working_df.iloc[prev_idx]['Name']}"
                st.download_button(
                    "📥 Tải phiếu này (.pdf)",
                    data=prev_bytes,
                    file_name=prev_name,
                    mime="application/pdf",
                    width="stretch",
                    on_click=lambda lbl=prev_emp_label, per=payroll_period, fn=prev_name: log_activity(
                        "Tải PDF trực tiếp",
                        f"Tải phiếu lương PDF cá nhân ({lbl})",
                        payroll_period=per,
                        detail=f"{fn} (bản xem trước không khóa)",
                    ),
                )
            with p_c3:
                zip_records = selected_df.to_dict("records")
                zip_fname = f"PhieuLuong_{re.sub(r'[^0-9A-Za-z_-]+', '_', payroll_period)}.zip"
                st.download_button(
                    f"📦 Tải ZIP ({len(zip_records)} người)",
                    data=lambda recs=zip_records, lg=logo_valid, cfg=preview_cfg: _cached_selected_zip(recs, lg, cfg),
                    file_name=zip_fname,
                    mime="application/zip",
                    width="stretch",
                    disabled=selected_df.empty,
                    on_click=lambda cnt=len(zip_records), per=payroll_period, fn=zip_fname: log_activity(
                        "Tải PDF trực tiếp",
                        f"Tải gói ZIP {cnt} phiếu lương",
                        payroll_period=per,
                        detail=f"{fn} (bản xem trước không khóa)",
                    ),
                )

            if st.toggle("👁️ Hiển thị khung xem trực tiếp mặt phiếu PDF ngay trên trang", value=True, key="toggle_emp_pdf"):
                st.pdf(prev_bytes, height=540)

        with st.container(border=True):
            st.markdown(f"##### 📊 Báo cáo Tổng hợp Quỹ lương theo Phòng ban — {payroll_period} (Trình ký BGĐ)")
            summary_rows, tot_gross, tot_emp_ins, _ = _summarize_departments(working_df)
            sum_table = pd.DataFrame(
                [
                    {
                        "STT": r[0],
                        "Bộ phận / Văn phòng": r[1],
                        "Nhân sự": r[2],
                        "Lương chính": f"{r[3]:,.0f}",
                        "Tăng ca & KPI": f"{r[4]:,.0f}",
                        "Tổng thu nhập": f"{r[5]:,.0f}",
                        "BH DN (21.5%)": f"{r[6]:,.0f}",
                        "BH NLĐ (10.5%)": f"{r[7]:,.0f}",
                        "Thuế TNCN": f"{r[8]:,.0f}",
                        "Thực lĩnh CK": f"{r[9]:,.0f}",
                    }
                    for r in summary_rows
                ]
            )
            st.dataframe(sum_table, width="stretch", hide_index=True)
            st.caption(
                f"**Tổng chi phí lương & bảo hiểm doanh nghiệp (Tổng thu nhập + BH DN 21.5%):** "
                f"`{(tot_gross + tot_emp_ins):,.0f} VNĐ`"
            )

            sum_pdf_bytes, sum_pdf_name = _cached_summary_pdf(working_df, payroll_period, logo_valid, preview_cfg)
            sum_xlsx_bytes, sum_xlsx_name = _cached_summary_excel(working_df, payroll_period, preview_cfg)
            ex_c1, ex_c2 = st.columns(2)
            with ex_c1:
                st.download_button(
                    "📥 Tải PDF Báo cáo Tổng hợp (Trình ký BGĐ)",
                    data=sum_pdf_bytes,
                    file_name=sum_pdf_name,
                    mime="application/pdf",
                    type="primary",
                    width="stretch",
                    on_click=lambda cnt=len(working_df), per=payroll_period, fn=sum_pdf_name: log_activity(
                        "Xuất báo cáo BGĐ",
                        f"Tải PDF Báo cáo Tổng hợp Quỹ lương ({cnt} nhân sự)",
                        payroll_period=per,
                        detail=fn,
                    ),
                )
            with ex_c2:
                st.download_button(
                    "📊 Tải Excel Tổng hợp Quỹ lương (.xlsx)",
                    data=sum_xlsx_bytes,
                    file_name=sum_xlsx_name,
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    width="stretch",
                    on_click=lambda cnt=len(working_df), per=payroll_period, fn=sum_xlsx_name: log_activity(
                        "Xuất báo cáo BGĐ",
                        f"Tải Excel Tổng hợp Quỹ lương ({cnt} nhân sự)",
                        payroll_period=per,
                        detail=fn,
                    ),
                )

            if st.toggle("👁️ Xem trực tiếp bản in PDF Báo cáo Tổng hợp", value=False, key="toggle_sum_pdf"):
                st.pdf(sum_pdf_bytes, height=540)

# =====================================================================
# TAB 3: AUDIT LOG, PASSWORD LOOKUP & RESEND UNLOCK
# =====================================================================
with tab_history:
    db_live_stats = db_stats
    with st.container(border=True):
        top_title_col, top_bk_col = st.columns([3.6, 1.4], vertical_alignment="center")
        with top_title_col:
            st.markdown("##### 🗄️ Cơ sở dữ liệu SQLite — Tra cứu Mật khẩu PDF & Nhật ký Sử dụng")
            st.caption(f"📍 File CSDL: `{db_live_stats['db_path']}`")
        with top_bk_col:
            has_db_file = Path(db_live_stats["db_path"]).is_file()
            st.download_button(
                "📥 Sao lưu CSDL (.db)",
                data=snapshot_db_bytes,
                file_name=f"payslip_history_backup_{datetime.now().strftime('%Y%m%d_%H%M')}.db",
                mime="application/octet-stream",
                width="stretch",
                disabled=not has_db_file,
                on_click=lambda: log_activity("Sao lưu CSDL", "Tải bản sao lưu file payslip_history.db"),
            )

        m_c1, m_c2, m_c3, m_c4 = st.columns(4)
        m_c1.metric("📄 Tổng phiếu lưu CSDL", f"{db_live_stats['total_records']:,}")
        m_c2.metric("📨 Đã gửi chính thức", f"{db_live_stats['live_sent_count']:,}")
        m_c3.metric("🔑 Mật khẩu PDF lưu trữ", f"{db_live_stats['password_count']:,}")
        m_c4.metric("📜 Nhật ký sử dụng", f"{db_live_stats['activity_count']:,}")

        sub_pwd, sub_act = st.tabs([
            "🔑 Tra cứu Mật khẩu PDF & Lịch sử Phiếu lương",
            "📜 Nhật ký Hoạt động Phần mềm",
        ])

        with sub_pwd:
            periods_available = list_history_periods()
            mode_options = {
                "": "Tất cả hình thức",
                "live": "Gửi thật (Chính thức)",
                "dry_run": "Chạy thử PDF (Xuất máy)",
                "test": "Gửi mail thử",
            }
            h_c1, h_c2, h_c3, h_c4 = st.columns([1.7, 1.7, 2.4, 1.8], vertical_alignment="bottom")
            with h_c1:
                selected_hist_period = st.selectbox(
                    "Lọc theo Kỳ lương",
                    options=["Tất cả kỳ lương"] + periods_available,
                    index=0,
                )
            with h_c2:
                selected_hist_mode = st.selectbox(
                    "Hình thức tạo / gửi",
                    options=list(mode_options.keys()),
                    format_func=lambda k: mode_options[k],
                    index=0,
                )
            with h_c3:
                hist_search = st.text_input(
                    "Tìm theo Họ tên, Mã NV hoặc Email",
                    placeholder="VD: Nguyễn Văn Ánh, Nguyen Van Anh, TLEC.01...",
                )
            with h_c4:
                reveal_sensitive = st.toggle(
                    "👁️ Hiện Mật khẩu PDF & Thực lĩnh",
                    value=False,
                    help="Mặc định ẩn số tiền và mật khẩu trên màn hình để bảo mật khi làm việc nơi đông người.",
                )

            period_arg = "" if selected_hist_period == "Tất cả kỳ lương" else selected_hist_period
            hist_df = query_history(
                hist_search,
                limit=500,
                period=period_arg,
                mode=selected_hist_mode,
                include_id=True,
            )

            if hist_df.empty:
                st.caption("*(Chưa có dữ liệu phiếu lương / mật khẩu PDF nào khớp với bộ lọc hiện tại)*")
            else:
                hist_view = hist_df.drop(columns=["id"]).copy()
                hist_view["dispatch_mode"] = hist_view["dispatch_mode"].map(
                    lambda m: DISPATCH_MODE_LABELS.get(m, m)
                )
                if reveal_sensitive:
                    hist_view["net_pay"] = hist_view["net_pay"].map(lambda x: f"{x:,.0f} VNĐ")
                    hist_view["pdf_password"] = hist_view["pdf_password"].replace("", "(Không khóa)")
                else:
                    hist_view["net_pay"] = "•••••••• VNĐ"
                    hist_view["pdf_password"] = hist_view["pdf_password"].map(
                        lambda p: "••••••" if p else "(Không khóa)"
                    )

                hist_view = hist_view[
                    [
                        "payroll_period",
                        "dispatch_mode",
                        "emp_no",
                        "name",
                        "email",
                        "pdf_password",
                        "net_pay",
                        "status",
                        "sent_at",
                        "detail",
                    ]
                ].rename(
                    columns={
                        "payroll_period": "Kỳ lương",
                        "dispatch_mode": "Hình thức",
                        "emp_no": "Mã NV",
                        "name": "Họ và tên",
                        "email": "Email",
                        "pdf_password": "Mật khẩu PDF",
                        "net_pay": "Thực lĩnh",
                        "status": "Trạng thái",
                        "sent_at": "Thời gian",
                        "detail": "Chi tiết",
                    }
                )
                st.dataframe(hist_view, width="stretch", height=340, hide_index=True)
                if len(hist_df) >= 500:
                    st.caption(
                        "ℹ️ Đang hiển thị tối đa 500 bản ghi gần nhất. Hãy chọn **Kỳ lương** hoặc **Hình thức** cụ thể để xem và xuất đầy đủ."
                    )

                exp_label = (
                    "📥 Xuất Biên bản & Mật khẩu PDF đầy đủ (.csv)"
                    if reveal_sensitive else
                    "📥 Xuất Biên bản (đã che mật khẩu & số tiền) (.csv)"
                )
                st.download_button(
                    exp_label,
                    data=hist_view.to_csv(index=False).encode("utf-8-sig"),
                    file_name="nhat_ky_phieu_luong_mat_khau.csv",
                    mime="text/csv",
                    on_click=lambda rev=reveal_sensitive: log_activity(
                        "Xuất biên bản",
                        f"Xuất biên bản lịch sử phiếu lương CSV ({'hiện mật khẩu' if rev else 'che mật khẩu'})",
                    ),
                )

                locked_df = query_history(
                    hist_search,
                    limit=2000,
                    period=period_arg,
                    mode="live",
                    status="Đã gửi",
                    include_id=True,
                )
                with st.expander("🔓 Cấp quyền gửi lại bản đính chính (Giữ nguyên lịch sử mật khẩu cũ)", expanded=False):
                    st.caption(
                        "Khi cần điều chỉnh số liệu và gửi lại phiếu lương mới cho cá nhân, hãy gỡ khóa chống trùng bên dưới. "
                        "Mật khẩu PDF của lần gửi trước vẫn được giữ lại trong CSDL để tra cứu khi cần."
                    )
                    if locked_df.empty:
                        st.caption("*(Không có bản ghi gửi chính thức nào đang khóa chống gửi trùng trong danh sách lọc hiện tại)*")
                    else:
                        id_map = {
                            int(r["id"]): f"#{r['id']} — {r['payroll_period']} | {r['emp_no']} - {r['name']} ({r['email']}) — {r['sent_at']}"
                            for _, r in locked_df.iterrows()
                        }
                        picked_ids = st.multiselect(
                            "Chọn nhân sự cần gỡ khóa gửi trùng",
                            options=list(id_map.keys()),
                            format_func=lambda k: id_map[k],
                        )
                        if st.button(
                            f"🔓 Gỡ khóa gửi lại cho {len(picked_ids)} nhân sự đã chọn",
                            disabled=not picked_ids,
                        ):
                            unlocked_cnt = unlock_history_records(picked_ids)
                            unlocked_names = ", ".join(
                                f"{r['emp_no']} ({r['name']})"
                                for _, r in locked_df[locked_df["id"].isin(picked_ids)].iterrows()
                            )
                            log_activity(
                                "Gỡ khóa gửi lại",
                                f"Gỡ khóa chống gửi trùng cho {unlocked_cnt} bản ghi",
                                payroll_period=period_arg,
                                detail=unlocked_names[:300],
                            )
                            st.toast(f"✅ Đã gỡ khóa {unlocked_cnt} bản ghi (mật khẩu cũ vẫn được bảo lưu trong CSDL).")
                            st.rerun()

        with sub_act:
            act_types = list_activity_types()
            a_c1, a_c2 = st.columns([1.8, 3.2])
            with a_c1:
                selected_act_type = st.selectbox(
                    "Lọc theo nhóm thao tác",
                    options=["Tất cả thao tác"] + act_types,
                    index=0,
                )
            with a_c2:
                act_search = st.text_input(
                    "Tìm kiếm nội dung nhật ký sử dụng",
                    placeholder="VD: xuất PDF, cấu hình, T10/2026, lỗi...",
                )

            act_arg = "" if selected_act_type == "Tất cả thao tác" else selected_act_type
            act_df = query_activity_logs(act_search, action_type=act_arg, limit=500)
            if act_df.empty:
                st.caption("*(Chưa có nhật ký sử dụng nào khớp với bộ lọc hiện tại)*")
            else:
                act_view = act_df.rename(
                    columns={
                        "created_at": "Thời gian",
                        "action_type": "Thao tác",
                        "payroll_period": "Kỳ lương",
                        "summary": "Nội dung thực hiện",
                        "detail": "Chi tiết",
                        "status": "Kết quả",
                    }
                )
                st.dataframe(act_view, width="stretch", height=340, hide_index=True)
                st.download_button(
                    "📥 Xuất Nhật ký Sử dụng (.csv)",
                    data=act_view.to_csv(index=False).encode("utf-8-sig"),
                    file_name="nhat_ky_su_dung_he_thong.csv",
                    mime="text/csv",
                )

# =====================================================================
# TAB 4: IN-APP SYSTEM SETTINGS (COMPANY, PDF FOOTER, SMTP & LOGO)
# =====================================================================
with tab_settings:
    s_rev = st.session_state.get("settings_rev", 0)
    set_left, set_right = st.columns([1.65, 1])

    with set_left:
        with st.container(border=True):
            st.markdown("##### 🏢 Thiết lập Thông tin Công ty, Biểu mẫu PDF & Máy chủ Email SMTP")
            t4_ok = st.session_state.pop("tab4_flash_ok", None)
            if t4_ok:
                st.success(t4_ok)
            t4_err = st.session_state.pop("tab4_flash_err", None)
            if t4_err:
                st.error(t4_err)

            with st.form("system_settings_form"):
                f_comp_name = st.text_input("Tên doanh nghiệp hiển thị trên PDF & Email", value=st.session_state.company_name, key=f"t4_cname_{s_rev}")
                f_comp_addr = st.text_input("Địa chỉ trụ sở", value=st.session_state.company_address, key=f"t4_caddr_{s_rev}")
                doc_c1, doc_c2 = st.columns(2)
                with doc_c1:
                    f_doc_id = st.text_input("Mã hiệu biểu mẫu (góc phải dưới PDF)", value=st.session_state.document_id, placeholder="VD: BM-HCNS-TL01", key=f"t4_doc_{s_rev}")
                with doc_c2:
                    f_eff_date = st.text_input("Ngày hiệu lực biểu mẫu", value=st.session_state.effectivity_date, placeholder="VD: 01/01/2026", key=f"t4_eff_{s_rev}")
                f_footer = st.text_area(
                    "Ghi chú mặc định cuối phiếu PDF (để trống = dùng câu chuẩn của Trần Lê)",
                    value=st.session_state.footer_text,
                    height=75,
                    key=f"t4_foot_{s_rev}",
                )

                st.divider()
                st.markdown("**📧 Máy chủ & Tài khoản gửi Email (SMTP / SMTPS)**")
                s_c1, s_c2, s_c3 = st.columns([2.5, 1, 1.3], vertical_alignment="bottom")
                with s_c1:
                    f_smtp_server = st.text_input("Máy chủ SMTP (Host)", value=st.session_state.smtp_server, key=f"t4_srv_{s_rev}")
                with s_c2:
                    f_smtp_port = st.number_input("Cổng (Port)", min_value=1, max_value=65535, value=int(st.session_state.smtp_port or 465), key=f"t4_prt_{s_rev}")
                with s_c3:
                    f_smtp_secure = st.checkbox("SSL/TLS trực tiếp (465)", value=bool(st.session_state.smtp_secure), key=f"t4_sec_{s_rev}")

                u_c1, u_c2 = st.columns(2)
                with u_c1:
                    f_smtp_email = st.text_input("Tài khoản đăng nhập SMTP", value=st.session_state.smtp_email, key=f"t4_usr_{s_rev}")
                with u_c2:
                    f_smtp_from = st.text_input("Địa chỉ người gửi (From / Reply-To)", value=st.session_state.smtp_from, key=f"t4_frm_{s_rev}")
                f_smtp_pwd = st.text_input("Mật khẩu SMTP / App Password", value=st.session_state.smtp_password, type="password", key=f"t4_pwd_{s_rev}")

                b_save, b_save_test = st.columns(2)
                with b_save:
                    submitted_save = st.form_submit_button("💾 Lưu cấu hình vào máy", width="stretch")
                with b_save_test:
                    submitted_test = st.form_submit_button("🔌 Lưu & Kiểm tra kết nối SMTP", type="primary", width="stretch")

            if submitted_save or submitted_test:
                clean_email = f_smtp_email.strip()
                clean_from = f_smtp_from.strip()
                prev_email = str(st.session_state.smtp_email or "").strip()
                prev_from = str(st.session_state.smtp_from or "").strip()
                if not clean_from or (prev_from.lower() == prev_email.lower() and clean_from.lower() == prev_email.lower()):
                    clean_from = clean_email

                srv_in = f_smtp_server.strip()
                prt_in = int(f_smtp_port)
                sec_in = bool(f_smtp_secure)
                if clean_email.lower() != prev_email.lower() and srv_in == st.session_state.smtp_server and prt_in == int(st.session_state.smtp_port or 465):
                    srv_in, prt_in, sec_in = resolve_smtp_endpoint(clean_email, srv_in, prt_in, sec_in)

                new_cfg = {
                    "company_name": f_comp_name.strip() or DEFAULT_COMPANY_NAME,
                    "company_address": f_comp_addr.strip(),
                    "footer_text": f_footer.strip(),
                    "document_id": f_doc_id.strip(),
                    "effectivity_date": f_eff_date.strip(),
                    "smtp_server": srv_in or SMTP_SERVER,
                    "smtp_port": prt_in,
                    "smtp_secure": sec_in,
                    "smtp_email": clean_email,
                    "smtp_password": f_smtp_pwd,
                    "smtp_from": clean_from,
                }

                if clean_email and not validate_email(clean_email):
                    st.error("❌ Tài khoản đăng nhập SMTP không đúng định dạng email.")
                elif clean_from and not validate_email(clean_from):
                    st.error("❌ Địa chỉ người gửi (From) không đúng định dạng email.")
                elif submitted_test:
                    if not (clean_email and f_smtp_pwd):
                        st.error("❌ Vui lòng nhập đầy đủ Tài khoản và Mật khẩu SMTP để kiểm tra.")
                    else:
                        with st.spinner("Đang kiểm tra kết nối tới máy chủ SMTP..."):
                            ok, msg = test_smtp_connection(
                                clean_email, f_smtp_pwd, new_cfg["smtp_server"], prt_in, sec_in, clean_from
                            )
                        log_activity(
                            "Đổi cấu hình",
                            f"Lưu & kiểm tra SMTP ({new_cfg['smtp_server']}:{prt_in})",
                            detail=f"Tài khoản: {clean_email} — {msg}",
                            status="Thành công" if ok else "Thất bại",
                        )
                        if ok:
                            for k, v in new_cfg.items():
                                st.session_state[k] = v
                            st.session_state.config_loaded = True
                            st.session_state.smtp_state = "verified"
                            st.session_state.editing_smtp = False
                            st.session_state.settings_rev = s_rev + 1
                            _save_config_safe(new_cfg)
                            st.session_state.tab4_flash_ok = f"✅ Đã lưu vào `company_config.json` & {msg}"
                            st.rerun()
                        else:
                            st.error(f"❌ Kiểm tra SMTP thất bại (giữ nguyên cấu hình cũ trên máy): {msg}")
                else:
                    for k, v in new_cfg.items():
                        st.session_state[k] = v
                    st.session_state.config_loaded = bool(clean_email and f_smtp_pwd)
                    st.session_state.smtp_state = "untested"
                    st.session_state.editing_smtp = False
                    st.session_state.settings_rev = s_rev + 1
                    _save_config_safe({**new_cfg, "logged_out": not st.session_state.config_loaded})
                    log_activity(
                        "Đổi cấu hình",
                        f"Lưu cấu hình công ty & SMTP ({new_cfg['company_name']})",
                        detail=f"Máy chủ: {new_cfg['smtp_server']}:{prt_in} | Tài khoản: {clean_email or '(trống)'}",
                    )
                    st.session_state.tab4_flash_ok = "✅ Đã lưu cấu hình vào `company_config.json`!"
                    st.rerun()

    with set_right:
        with st.container(border=True):
            st.markdown("##### 📂 Nhập / Xuất file cấu hình JSON")
            current_cfg_bytes = serialize_company_config_bytes(_current_config_dict())
            st.download_button(
                "📥 Xuất file company_config.json hiện tại",
                data=current_cfg_bytes,
                file_name="company_config.json",
                mime="application/json",
                width="stretch",
                on_click=lambda: log_activity("Đổi cấu hình", "Xuất file company_config.json"),
            )

            uploaded_cfg = st.file_uploader(
                "Hoặc nạp cấu hình từ file .json có sẵn",
                type=["json"],
                key=f"settings_json_uploader_{s_rev}",
            )
            if uploaded_cfg is not None:
                _handle_json_config_upload(uploaded_cfg, flash_ok_key="tab4_flash_ok", flash_err_key="tab4_flash_err")

        with st.container(border=True):
            st.markdown("##### 🖼️ Logo thương hiệu in trên PDF")
            if active_logo_uri:
                st.image(_valid_logo_path(st.session_state.company_logo_path), width=160)
            has_custom_logo = (
                st.session_state.get("company_logo_path")
                and st.session_state.company_logo_path != DEFAULT_LOGO_PATH
                and Path(st.session_state.company_logo_path).exists()
            )
            if has_custom_logo:
                if st.button("↩️ Khôi phục logo mặc định Trần Lê", width="stretch"):
                    st.session_state.company_logo_path = DEFAULT_LOGO_PATH
                    log_activity("Đổi cấu hình", "Khôi phục logo thương hiệu mặc định Trần Lê")
                    st.rerun()
            else:
                new_logo = st.file_uploader("Thay logo tùy chỉnh (PNG / JPG)", type=["png", "jpg", "jpeg"])
                if new_logo is not None:
                    if not st.session_state.logo_temp_dir:
                        st.session_state.logo_temp_dir = _make_temp_dir()
                    raw_logo = new_logo.getvalue()
                    logo_hash = hashlib.sha1(raw_logo).hexdigest()[:8]
                    ext = Path(new_logo.name).suffix.lower() or ".png"
                    logo_dest = Path(st.session_state.logo_temp_dir) / f"custom_logo_{logo_hash}{ext}"
                    logo_dest.write_bytes(raw_logo)
                    st.session_state.company_logo_path = str(logo_dest)
                    log_activity("Đổi cấu hình", f"Thay logo thương hiệu tùy chỉnh ({new_logo.name})")
                    st.rerun()
