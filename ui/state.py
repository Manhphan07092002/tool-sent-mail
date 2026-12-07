"""Streamlit session state lifecycle, runtime context, and config synchronization."""

from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path

import pandas as pd
import streamlit as st

import config.constants as constants
from utils import history_store, validators
from utils.email_sender import EmailSender


@dataclass
class PayrollContext:
    """Shared payroll state produced in Tab 1 and consumed by Tab 2 & Tab 3."""

    loaded_valid: bool = False
    working_df: pd.DataFrame = field(default_factory=pd.DataFrame)
    selected_df: pd.DataFrame = field(default_factory=pd.DataFrame)
    sheet_meta: dict = field(default_factory=dict)
    payroll_period: str = "N/A"


def valid_logo_path(logo_path: str | None) -> str | None:
    return str(logo_path) if (logo_path and Path(logo_path).is_file()) else None


def init_session_state() -> None:
    """Initialize Streamlit session_state defaults and auto-load persisted local config once."""
    defaults = {
        "df": None,
        "smtp_email": constants.SMTP_USER,
        "smtp_password": constants.SMTP_PASSWORD,
        "smtp_server": constants.SMTP_SERVER,
        "smtp_port": constants.SMTP_PORT,
        "smtp_secure": constants.SMTP_SECURE,
        "smtp_from": constants.SMTP_FROM_ADDRESS or constants.SMTP_USER,
        "smtp_state": "untested",  # 'untested' | 'verified' | 'failed'
        "temp_dir": None,
        "processing_results": None,
        "results_zip_bytes": b"",
        "broadcast_results": None,
        "broadcast_params": {},
        "company_name": constants.DEFAULT_COMPANY_NAME,
        "company_address": constants.DEFAULT_COMPANY_ADDRESS,
        "footer_text": constants.DEFAULT_FOOTER_TEXT,
        "document_id": constants.DEFAULT_DOCUMENT_ID,
        "effectivity_date": constants.DEFAULT_EFFECTIVITY_DATE,
        "company_logo_path": constants.DEFAULT_LOGO_PATH,
        "config_loaded": False,
        "output_directory": str((constants.APP_DIR / "payslips").resolve()),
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
        history_store.init_db()
        if constants.LOCAL_CONFIG_PATH.exists():
            ok, cfg, _ = constants.parse_company_config_bytes(constants.LOCAL_CONFIG_PATH.read_bytes())
            if ok and cfg:
                for k, v in cfg.items():
                    if k != "logged_out":
                        st.session_state[k] = v

        st.session_state.config_loaded = bool(st.session_state.smtp_email and st.session_state.smtp_password)


def build_company_config(sheet_meta: dict) -> dict:
    return {
        "company_name": st.session_state.company_name or sheet_meta.get("company_name", ""),
        "company_address": st.session_state.company_address or sheet_meta.get("company_address", ""),
        "footer_text": st.session_state.footer_text,
        "document_id": st.session_state.document_id,
        "effectivity_date": st.session_state.effectivity_date,
    }


def build_email_sender(comp_name: str, sender_label: str = "") -> EmailSender:
    default_name = f"Phòng Kế toán - {comp_name}" if comp_name else "Phòng Kế toán"
    return EmailSender(
        st.session_state.smtp_email,
        st.session_state.smtp_password,
        st.session_state.smtp_server,
        st.session_state.smtp_port,
        st.session_state.smtp_secure,
        st.session_state.smtp_from,
        sender_name=sender_label.strip() or default_name,
    )


def current_config_dict(**overrides) -> dict:
    cfg = {
        "company_name": st.session_state.company_name,
        "company_address": st.session_state.company_address,
        "footer_text": st.session_state.footer_text,
        "document_id": st.session_state.document_id,
        "effectivity_date": st.session_state.effectivity_date,
        "company_logo_path": st.session_state.company_logo_path,
        "smtp_server": st.session_state.smtp_server,
        "smtp_port": st.session_state.smtp_port,
        "smtp_secure": st.session_state.smtp_secure,
        "smtp_email": st.session_state.smtp_email,
        "smtp_password": st.session_state.smtp_password,
        "smtp_from": st.session_state.smtp_from,
    }
    cfg.update(overrides)
    return cfg


def save_config_safe(cfg: dict) -> None:
    try:
        constants.save_company_config_local(cfg, constants.LOCAL_CONFIG_PATH)
    except OSError:
        pass


def apply_session_config(
    cfg: dict,
    *,
    config_loaded: bool,
    smtp_state: str,
    editing_smtp: bool = False,
) -> None:
    """Write normalized config keys into session_state and bump settings revision."""
    for k, v in cfg.items():
        if k != "logged_out":
            st.session_state[k] = v
    st.session_state.config_loaded = config_loaded
    st.session_state.smtp_state = smtp_state
    st.session_state.editing_smtp = editing_smtp
    st.session_state.settings_rev = st.session_state.get("settings_rev", 0) + 1


def handle_json_config_upload(uploaded_cfg, *, flash_ok_key: str, flash_err_key: str) -> None:
    """Validate an uploaded company_config.json, preserve same-account saved password, verify SMTP, and rerun."""
    ok, parsed_cfg, msg = constants.parse_company_config_bytes(uploaded_cfg.getvalue())
    if not ok or not parsed_cfg:
        st.error(msg)
        return

    cur_email = str(st.session_state.get("smtp_email") or "").strip().lower()
    cur_pwd = str(st.session_state.get("smtp_password") or "")
    new_email = str(parsed_cfg.get("smtp_email") or "").strip()
    if (
        not parsed_cfg.get("logged_out")
        and new_email
        and not parsed_cfg.get("smtp_password")
        and cur_pwd
        and new_email.lower() == cur_email
    ):
        parsed_cfg["smtp_password"] = cur_pwd

    has_creds = bool(parsed_cfg["smtp_email"] and parsed_cfg["smtp_password"])
    if has_creds:
        with st.spinner("Đang kiểm tra kết nối SMTP..."):
            smtp_ok, smtp_msg = validators.test_smtp_connection(
                parsed_cfg["smtp_email"],
                parsed_cfg["smtp_password"],
                parsed_cfg["smtp_server"],
                parsed_cfg["smtp_port"],
                parsed_cfg["smtp_secure"],
                parsed_cfg["smtp_from"],
            )
        smtp_state = "verified" if smtp_ok else "failed"
    elif new_email and not parsed_cfg.get("logged_out"):
        smtp_ok, smtp_msg = False, "File JSON không kèm mật khẩu SMTP"
        smtp_state = "untested"
        msg = "Đã nạp cấu hình công ty. File JSON không kèm mật khẩu SMTP — vui lòng nhập mật khẩu để gửi mail."
    else:
        smtp_ok, smtp_msg = False, "Đã đăng xuất"
        smtp_state = "untested"

    apply_session_config(parsed_cfg, config_loaded=has_creds, smtp_state=smtp_state, editing_smtp=False)
    save_config_safe(parsed_cfg)
    history_store.log_activity(
        "Đổi cấu hình",
        f"Nạp file cấu hình {uploaded_cfg.name}",
        detail=f"SMTP: {parsed_cfg['smtp_email'] or '(trống)'} ({smtp_msg})",
        status="Thành công" if smtp_ok else "Cảnh báo",
    )
    if smtp_ok or not has_creds:
        st.session_state[flash_ok_key] = msg
    else:
        st.session_state[flash_err_key] = f"Đã nạp file nhưng kiểm tra SMTP thất bại: {smtp_msg}"
    st.rerun()


def add_test_row(total_employees: int) -> None:
    nid = st.session_state.get("test_row_next_id", 1)
    st.session_state.test_row_next_id = nid + 1
    next_emp = min(len(st.session_state.test_send_rows), max(0, total_employees - 1))
    st.session_state[f"test_emp_{nid}"] = next_emp
    st.session_state.test_send_rows.append({"id": nid})


def remove_test_row(rid: int) -> None:
    if len(st.session_state.test_send_rows) > 1:
        st.session_state.test_send_rows = [r for r in st.session_state.test_send_rows if r["id"] != rid]
        st.session_state.pop(f"test_emp_{rid}", None)
        st.session_state.pop(f"test_mail_{rid}", None)
