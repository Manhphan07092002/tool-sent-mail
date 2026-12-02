"""Streamlit caching wrappers and progress-tracked batch runners."""

from __future__ import annotations

import io
import re
import tempfile
from pathlib import Path
from typing import Callable

import pandas as pd
import streamlit as st

from ui.state import build_email_sender, valid_logo_path
from utils import history_store, validators
from utils.email_sender import run_custom_email_batch, run_payslip_batch
from utils.temp_storage import build_zip_bytes, cleanup_old_temp_dirs


def db_cache_sig(db_stats: dict | None = None) -> tuple:
    """Return a lightweight invalidation key for SQLite read caches."""
    stats = db_stats if db_stats is not None else history_store.get_db_stats()
    return (
        stats.get("db_path", ""),
        int(stats.get("mtime_ns", 0)),
        int(stats.get("total_records", 0)),
        int(stats.get("live_sent_count", 0)),
        int(stats.get("activity_count", 0)),
    )


@st.cache_data(show_spinner=False)
def cached_audit_payroll(_df: pd.DataFrame, file_sig: str) -> pd.DataFrame:
    """Cache anomaly audit rows per loaded file/sheet signature."""
    _ = file_sig
    return validators.audit_payroll_rows(_df)


@st.cache_data(show_spinner=False)
def cached_sent_emails(payroll_period: str, db_sig: tuple) -> set[str]:
    _ = db_sig
    return history_store.get_sent_emails_for_period(payroll_period)


@st.cache_data(show_spinner=False)
def cached_known_contacts(db_sig: tuple, dir_rev: int = 0) -> pd.DataFrame:
    _ = (db_sig, dir_rev)
    return history_store.list_known_contacts()


@st.cache_data(show_spinner=False)
def cached_history_periods(db_sig: tuple) -> list[str]:
    _ = db_sig
    return history_store.list_history_periods()


@st.cache_data(show_spinner=False)
def cached_query_history(
    search_query: str,
    limit: int,
    period: str,
    mode: str,
    status: str,
    include_id: bool,
    db_sig: tuple,
) -> pd.DataFrame:
    _ = db_sig
    return history_store.query_history(
        search_query,
        limit=limit,
        period=period,
        mode=mode,
        status=status,
        include_id=include_id,
    )


@st.cache_data(show_spinner=False)
def cached_activity_types(db_sig: tuple) -> list[str]:
    _ = db_sig
    return history_store.list_activity_types()


@st.cache_data(show_spinner=False)
def cached_query_activity_logs(
    search_query: str,
    action_type: str,
    limit: int,
    db_sig: tuple,
) -> pd.DataFrame:
    _ = db_sig
    return history_store.query_activity_logs(
        search_query,
        action_type=action_type,
        limit=limit,
    )


@st.cache_resource(show_spinner=False)
def init_temp_cleanup_once() -> bool:
    """Clean up stale temporary payslip directories once per server process."""
    return cleanup_old_temp_dirs()


@st.cache_data(show_spinner=False)
def cached_list_sheets(raw_bytes: bytes, file_name: str) -> tuple[list[str], str]:
    from utils.excel_handler import list_excel_sheets

    return list_excel_sheets(raw_bytes, file_name=file_name)


@st.cache_data(show_spinner=False)
def cached_load_payroll(raw_bytes: bytes, file_name: str, sheet_name: str):
    from utils.excel_handler import load_excel_file

    buf = io.BytesIO(raw_bytes)
    buf.name = file_name
    df = load_excel_file(buf, sheet_name=sheet_name)
    meta = dict(df.attrs.get("payroll_meta", {})) if hasattr(df, "attrs") else {}
    return df, meta


@st.cache_data(show_spinner=False)
def cached_employee_pdf(row_dict: dict, logo_path: str | None, company_config: dict, _rev: int = 2) -> tuple[bytes, str]:
    from utils.pdf_generator import create_payslip_pdf

    with tempfile.TemporaryDirectory() as tmp_dir:
        out = Path(create_payslip_pdf(row_dict, output_dir=tmp_dir, logo_path=logo_path, company_config=company_config))
        return out.read_bytes(), out.name


@st.cache_data(show_spinner=False)
def cached_selected_zip(records: list[dict], logo_path: str | None, company_config: dict, _rev: int = 2) -> bytes:
    if not records:
        return b""
    from utils.pdf_generator import create_payslip_pdf

    with tempfile.TemporaryDirectory() as tmp_dir:
        pdfs = [
            create_payslip_pdf(rec, output_dir=tmp_dir, logo_path=logo_path, company_config=company_config)
            for rec in records
        ]
        return build_zip_bytes(pdfs)


@st.cache_data(show_spinner=False)
def cached_summary_pdf(
    base_df: pd.DataFrame,
    period_label: str,
    logo_path: str | None,
    company_config: dict,
    _rev: int = 2,
) -> tuple[bytes, str]:
    from utils.pdf_generator import create_summary_pdf

    with tempfile.TemporaryDirectory() as tmp_dir:
        safe_period = re.sub(r"[^0-9A-Za-z_-]+", "_", period_label)
        out = Path(tmp_dir) / f"TongHopQuyLuong_{safe_period}.pdf"
        create_summary_pdf(base_df, output_path=str(out), logo_path=logo_path, company_config=company_config)
        return out.read_bytes(), out.name


@st.cache_data(show_spinner=False)
def cached_summary_excel(base_df: pd.DataFrame, period_label: str, company_config: dict) -> tuple[bytes, str]:
    from utils.pdf_generator import create_summary_excel_bytes

    safe_period = re.sub(r"[^0-9A-Za-z_-]+", "_", period_label)
    return create_summary_excel_bytes(base_df, company_config=company_config), f"TongHopQuyLuong_{safe_period}.xlsx"


def _run_with_progress(
    batch_fn: Callable[[Callable[[int, int, str], None]], tuple],
    *,
    status_prefix: str,
    track_smtp_state: bool = True,
):
    progress_bar = st.progress(0)
    status_text = st.empty()

    def _on_progress(done: int, total: int, name_val: str) -> None:
        progress_bar.progress(done / total)
        status_text.text(f"{status_prefix} {name_val} ({done}/{total})")

    try:
        results, quota_exceeded, conn_err = batch_fn(_on_progress)
    finally:
        progress_bar.empty()
        status_text.empty()

    if track_smtp_state:
        st.session_state.smtp_state = "failed" if conn_err else "verified"
    return results, quota_exceeded, conn_err


def run_payslip_with_progress(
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
    sender = None if dry_run else build_email_sender(company_config["company_name"])
    return _run_with_progress(
        lambda cb: run_payslip_batch(
            target_df,
            dry_run=dry_run,
            use_random_password=use_random_password,
            custom_note=custom_note,
            send_delay_sec=send_delay_sec,
            pdf_output_dir=pdf_output_dir,
            company_config=company_config,
            logo_path=valid_logo_path(logo_path),
            email_sender=sender,
            on_progress=cb,
        ),
        status_prefix="Đang xử lý",
        track_smtp_state=not dry_run,
    )


def run_broadcast_with_progress(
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
    sender = build_email_sender(comp_name, sender_label=sender_label)
    return _run_with_progress(
        lambda cb: run_custom_email_batch(
            recipients,
            subject=subject,
            header_title=header_title,
            body_text=body_text,
            attachments=attachments,
            send_delay_sec=send_delay_sec,
            email_sender=sender,
            on_progress=cb,
        ),
        status_prefix="Đang gửi tới",
        track_smtp_state=True,
    )
