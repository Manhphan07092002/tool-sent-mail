"""Sidebar navigation, SMTP quick-login/switch form, templates, and user guide."""

from __future__ import annotations

import streamlit as st

import config.constants as constants
from ui.state import (
    apply_session_config,
    current_config_dict,
    handle_json_config_upload,
    save_config_safe,
)
from ui.icons import fi
from ui.styles import render_sidebar_header
from utils import history_store, validators


def _render_sidebar_smtp_form(*, allow_cancel: bool) -> None:
    with st.form("sidebar_smtp_login_form"):
        in_email = st.text_input(
            "Email đăng nhập",
            value=st.session_state.smtp_email if allow_cancel else "",
            placeholder="vd: ketoan@tranlecorp.com.vn",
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
                with st.container(key="sb_login_submit"):
                    submitted = st.form_submit_button("Đăng nhập", type="primary", width="stretch")
            with c_cancel:
                cancelled = st.form_submit_button("Hủy", width="stretch")
        else:
            with st.container(key="sb_login_btn"):
                submitted = st.form_submit_button("Đăng nhập SMTP", type="primary", width="stretch")
            cancelled = False

    if cancelled:
        st.session_state.editing_smtp = False
        st.rerun()

    if submitted:
        clean_email = in_email.strip()
        if not clean_email or not validators.validate_email(clean_email):
            st.error("Vui lòng nhập địa chỉ email hợp lệ.")
        elif not in_pwd:
            st.error("Vui lòng nhập mật khẩu email.")
        else:
            srv, prt, sec = constants.resolve_smtp_endpoint(
                clean_email,
                st.session_state.smtp_server,
                st.session_state.smtp_port,
                st.session_state.smtp_secure,
            )
            with st.spinner("Đang đăng nhập và xác thực SMTP..."):
                ok, msg = validators.test_smtp_connection(clean_email, in_pwd, srv, prt, sec, clean_email)
            if ok:
                new_cfg = current_config_dict(
                    smtp_email=clean_email,
                    smtp_password=in_pwd,
                    smtp_from=clean_email,
                    smtp_server=srv,
                    smtp_port=prt,
                    smtp_secure=sec,
                )
                apply_session_config(new_cfg, config_loaded=True, smtp_state="verified", editing_smtp=False)
                save_config_safe(new_cfg)
                history_store.log_activity(
                    "Đổi cấu hình",
                    f"Đăng nhập tài khoản SMTP {clean_email}",
                    detail=f"Máy chủ: {srv}:{prt}",
                )
                st.session_state.smtp_flash_ok = f"Đã đăng nhập tài khoản {clean_email}"
                st.rerun()
            else:
                history_store.log_activity(
                    "Đổi cấu hình",
                    f"Đăng nhập SMTP thất bại ({clean_email})",
                    detail=msg,
                    status="Thất bại",
                )
                st.error(msg)


def render_sidebar(
    *,
    active_logo_uri: str,
    smtp_dot: str,
    smtp_user_line: str,
    smtp_host_line: str,
    tls_tag: str,
    db_stats: dict,
) -> None:
    """Render the left corporate sidebar with DB summary, SMTP controls, templates, and guide."""
    with st.sidebar:
        render_sidebar_header(active_logo_uri, smtp_dot, smtp_user_line, smtp_host_line)
        st.markdown(
            f'<div style="font-size:12px;color:#475569;margin:2px 0 10px 2px;" class="tl-inline-ico">'
            f'<span style="color:#1e293b;display:inline-flex;">{fi("database")}</span><span>CSDL SQLite: <b>{db_stats["total_records"]}</b> phiếu lưu • <b>{db_stats["activity_count"]}</b> nhật ký</span>'
            f'</div>',
            unsafe_allow_html=True,
        )

        with st.container(key="tl_sb_exp_settings"):
            with st.expander("Cài đặt", expanded=False):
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
                            "verified": ("check-circle", "#047857", "Đã xác thực"),
                            "failed": ("circle-xmark", "#dc2626", "Xác thực thất bại"),
                            "untested": ("plug-circle-check", "#1d4ed8", "Đã nạp cấu hình"),
                        }
                        st_ico, st_col, st_lbl = status_map.get(
                            st.session_state.smtp_state, ("plug-circle-check", "#1d4ed8", "Đã nạp cấu hình")
                        )
                        st.markdown(
                            f'<div style="font-size:12.5px;color:#334155;margin:4px 0 8px 0;" class="tl-inline-ico">'
                            f'<b>Trạng thái:</b> <span style="color:{st_col};" class="tl-inline-ico">{fi(st_ico)}<span>{st_lbl}</span></span>'
                            f'</div>',
                            unsafe_allow_html=True,
                        )

                        if st.session_state.get("editing_smtp", False):
                            st.divider()
                            _render_sidebar_smtp_form(allow_cancel=True)
                        else:
                            if st.button("Đổi tài khoản / Mật khẩu", type="primary", width="stretch", key="sb_switch_btn"):
                                st.session_state.editing_smtp = True
                                st.rerun()
                            if st.button("Kiểm tra lại SMTP", width="stretch", key="sb_test_smtp_btn"):
                                with st.spinner("Đang kiểm tra kết nối SMTP..."):
                                    ok, msg = validators.test_smtp_connection(
                                        st.session_state.smtp_email,
                                        st.session_state.smtp_password,
                                        st.session_state.smtp_server,
                                        st.session_state.smtp_port,
                                        st.session_state.smtp_secure,
                                        st.session_state.smtp_from,
                                    )
                                st.session_state.smtp_state = "verified" if ok else "failed"
                                history_store.log_activity(
                                    "Kiểm tra SMTP",
                                    f"Kiểm tra kết nối {st.session_state.smtp_server}:{st.session_state.smtp_port}",
                                    detail=msg,
                                    status="Thành công" if ok else "Thất bại",
                                )
                                if ok:
                                    st.session_state.smtp_flash_ok = msg
                                else:
                                    st.session_state.smtp_flash_err = msg
                                st.rerun()
                            if st.button(
                                "Xóa cấu hình",
                                help="Đăng xuất tài khoản hiện tại để đổi tài khoản hoặc nạp file JSON khác",
                                width="stretch",
                                key="sb_logout_btn",
                            ):
                                old_acc = st.session_state.smtp_email
                                logout_cfg = current_config_dict(
                                    smtp_email="",
                                    smtp_password="",
                                    smtp_from="",
                                    smtp_server=constants.SMTP_SERVER,
                                    smtp_port=constants.SMTP_PORT,
                                    smtp_secure=constants.SMTP_SECURE,
                                )
                                apply_session_config(logout_cfg, config_loaded=False, smtp_state="untested", editing_smtp=False)
                                save_config_safe({**logout_cfg, "logged_out": True})
                                history_store.log_activity("Đổi cấu hình", f"Đăng xuất tài khoản SMTP {old_acc}")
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
                            handle_json_config_upload(sb_cfg_file, flash_ok_key="smtp_flash_ok", flash_err_key="smtp_flash_err")

        with st.container(key="tl_sb_exp_tpl"):
            with st.expander("Tải biểu mẫu chuẩn", expanded=False):
                config_template_path = constants.BUNDLE_DIR / "templates" / "company_config.json"
                if config_template_path.exists():
                    st.download_button(
                        label="Mẫu Cấu hình (.json)",
                        data=config_template_path.read_bytes(),
                        file_name="company_config.json",
                        mime="application/json",
                        width="stretch",
                        key="sb_dl_cfg_tpl",
                    )
                payroll_template_path = constants.BUNDLE_DIR / "templates" / "payroll_template.xlsx"
                if payroll_template_path.exists():
                    st.download_button(
                        label="Mẫu Bảng lương (.xlsx)",
                        data=payroll_template_path.read_bytes(),
                        file_name="payroll_template.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        width="stretch",
                        key="sb_dl_pay_tpl",
                    )

        with st.container(key="tl_sb_exp_guide"):
            with st.expander("Quy trình vận hành chuẩn", expanded=False):
                st.markdown(
                    "1. **Nạp bảng lương** `.xlsx` / `.csv` và chọn đúng Sheet tháng.\n"
                    "2. **Đối soát cảnh báo**, lọc bộ phận và duyệt ghi chú cá nhân.\n"
                    "3. **Xem mặt phiếu PDF** hoặc xuất Báo cáo Tổng hợp trình BGĐ.\n"
                    "4. **Gửi email thử** trước khi bấm Phát hành hàng loạt."
                )
