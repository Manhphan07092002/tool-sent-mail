"""Tab 5: In-app system settings (company profile, PDF template, SMTP, JSON, and brand logo)."""

from __future__ import annotations

import hashlib
import io
from pathlib import Path

from PIL import Image
import streamlit as st

import config.constants as constants
from ui.icons import fi, sec_heading
from ui.state import (
    apply_session_config,
    current_config_dict,
    handle_json_config_upload,
    save_config_safe,
    valid_logo_path,
)
from utils import history_store, validators


@st.fragment
def _render_settings_form(s_rev: int) -> None:
    with st.container(border=True):
        sec_heading("Thiết lập Thông tin Công ty, Biểu mẫu PDF & Máy chủ Email SMTP", "building")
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
                f_doc_id = st.text_input("Mã hiệu biểu mẫu (góc phải dưới PDF)", value=st.session_state.document_id, placeholder="VD: BM-KT-TL01", key=f"t4_doc_{s_rev}")
            with doc_c2:
                f_eff_date = st.text_input("Ngày hiệu lực biểu mẫu", value=st.session_state.effectivity_date, placeholder="VD: 01/01/2026", key=f"t4_eff_{s_rev}")
            f_footer = st.text_area(
                "Ghi chú mặc định cuối phiếu PDF (để trống = dùng câu chuẩn của Trần Lê)",
                value=st.session_state.footer_text,
                height=75,
                key=f"t4_foot_{s_rev}",
            )

            st.divider()
            st.markdown(
                f'<div class="tl-sec-head tl-sec-sub">{fi("envelope")}<span>Máy chủ &amp; Tài khoản gửi Email (SMTP / SMTPS)</span></div>',
                unsafe_allow_html=True,
            )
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
                with st.container(key="t5_btn_save"):
                    submitted_save = st.form_submit_button("Lưu cấu hình vào máy", width="stretch")
            with b_save_test:
                with st.container(key="t5_btn_save_test"):
                    submitted_test = st.form_submit_button("Lưu & Kiểm tra kết nối SMTP", type="primary", width="stretch")

        if not (submitted_save or submitted_test):
            return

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
            srv_in, prt_in, sec_in = constants.resolve_smtp_endpoint(clean_email, srv_in, prt_in, sec_in)

        new_cfg = current_config_dict(
            company_name=f_comp_name.strip() or constants.DEFAULT_COMPANY_NAME,
            company_address=f_comp_addr.strip(),
            footer_text=f_footer.strip(),
            document_id=f_doc_id.strip(),
            effectivity_date=f_eff_date.strip(),
            smtp_server=srv_in or constants.SMTP_SERVER,
            smtp_port=prt_in,
            smtp_secure=sec_in,
            smtp_email=clean_email,
            smtp_password=f_smtp_pwd,
            smtp_from=clean_from,
        )

        if clean_email and not validators.validate_email(clean_email):
            st.error("Tài khoản đăng nhập SMTP không đúng định dạng email.")
        elif clean_from and not validators.validate_email(clean_from):
            st.error("Địa chỉ người gửi (From) không đúng định dạng email.")
        elif submitted_test:
            if not (clean_email and f_smtp_pwd):
                st.error("Vui lòng nhập đầy đủ Tài khoản và Mật khẩu SMTP để kiểm tra.")
            else:
                with st.spinner("Đang kiểm tra kết nối tới máy chủ SMTP..."):
                    ok, msg = validators.test_smtp_connection(
                        clean_email, f_smtp_pwd, new_cfg["smtp_server"], prt_in, sec_in, clean_from
                    )
                history_store.log_activity(
                    "Đổi cấu hình",
                    f"Lưu & kiểm tra SMTP ({new_cfg['smtp_server']}:{prt_in})",
                    detail=f"Tài khoản: {clean_email} — {msg}",
                    status="Thành công" if ok else "Thất bại",
                )
                if ok:
                    apply_session_config(new_cfg, config_loaded=True, smtp_state="verified", editing_smtp=False)
                    save_config_safe(new_cfg)
                    st.session_state.tab4_flash_ok = f"Đã lưu vào `company_config.json` & {msg}"
                    st.rerun()
                else:
                    st.error(f"Kiểm tra SMTP thất bại (giữ nguyên cấu hình cũ trên máy): {msg}")
        else:
            has_creds = bool(clean_email and f_smtp_pwd)
            apply_session_config(new_cfg, config_loaded=has_creds, smtp_state="untested", editing_smtp=False)
            save_config_safe({**new_cfg, "logged_out": not (clean_email or f_smtp_pwd)})
            history_store.log_activity(
                "Đổi cấu hình",
                f"Lưu cấu hình công ty & SMTP ({new_cfg['company_name']})",
                detail=f"Máy chủ: {new_cfg['smtp_server']}:{prt_in} | Tài khoản: {clean_email or '(trống)'}",
            )
            st.session_state.tab4_flash_ok = "Đã lưu cấu hình vào `company_config.json`!"
            st.rerun()


@st.fragment
def _render_json_and_logo_panel(s_rev: int, active_logo_uri: str) -> None:
    with st.container(border=True):
        sec_heading("Nhập / Xuất file cấu hình JSON", "folder-open")
        include_pwd = st.checkbox(
            "Bao gồm mật khẩu SMTP trong file xuất",
            value=False,
            key="t5_exp_pwd",
        )
        st.download_button(
            "Xuất file company_config.json hiện tại",
            data=lambda inc=include_pwd: constants.serialize_company_config_bytes(
                {**current_config_dict(), **({} if inc else {"smtp_password": ""})}
            ),
            file_name="company_config.json",
            mime="application/json",
            width="stretch",
            key="t5_dl_json",
            on_click=lambda: history_store.log_activity("Đổi cấu hình", "Xuất file company_config.json"),
        )

        uploaded_cfg = st.file_uploader(
            "Hoặc nạp cấu hình từ file .json có sẵn",
            type=["json"],
            key=f"settings_json_uploader_{s_rev}",
        )
        if uploaded_cfg is not None:
            handle_json_config_upload(uploaded_cfg, flash_ok_key="tab4_flash_ok", flash_err_key="tab4_flash_err")

    with st.container(border=True):
        sec_heading("Logo thương hiệu in trên PDF", "images")
        if active_logo_uri:
            try:
                st.image(valid_logo_path(st.session_state.company_logo_path), width=160)
            except Exception:
                st.warning("File logo hiện tại bị lỗi định dạng. Hãy bấm khôi phục bên dưới.")
        has_custom_logo = (
            st.session_state.get("company_logo_path")
            and st.session_state.company_logo_path != constants.DEFAULT_LOGO_PATH
            and Path(st.session_state.company_logo_path).exists()
        )
        if has_custom_logo:
            if st.button("Khôi phục logo mặc định Trần Lê", width="stretch", key="t5_btn_reset_logo"):
                for old_logo in constants.APP_DIR.glob("custom_logo_*"):
                    old_logo.unlink(missing_ok=True)
                st.session_state.company_logo_path = constants.DEFAULT_LOGO_PATH
                save_config_safe(current_config_dict())
                history_store.log_activity("Đổi cấu hình", "Khôi phục logo thương hiệu mặc định Trần Lê")
                st.rerun()
        else:
            new_logo = st.file_uploader("Thay logo tùy chỉnh (PNG / JPG)", type=["png", "jpg", "jpeg"])
            if new_logo is not None:
                raw_logo = new_logo.getvalue()
                try:
                    with Image.open(io.BytesIO(raw_logo)) as img:
                        img.verify()
                except Exception:
                    st.error("File ảnh logo không hợp lệ hoặc bị hỏng. Vui lòng chọn ảnh PNG hoặc JPG chuẩn.")
                    return
                logo_hash = hashlib.sha1(raw_logo).hexdigest()[:8]
                ext = Path(new_logo.name).suffix.lower() or ".png"
                logo_dest = constants.APP_DIR / f"custom_logo_{logo_hash}{ext}"
                for old_logo in constants.APP_DIR.glob("custom_logo_*"):
                    if old_logo != logo_dest:
                        old_logo.unlink(missing_ok=True)
                logo_dest.write_bytes(raw_logo)
                st.session_state.company_logo_path = str(logo_dest)
                save_config_safe(current_config_dict())
                history_store.log_activity("Đổi cấu hình", f"Thay logo thương hiệu tùy chỉnh ({new_logo.name})")
                st.rerun()


def render_settings_tab(active_logo_uri: str) -> None:
    """Render Tab 5 (In-app System Settings)."""
    s_rev = st.session_state.get("settings_rev", 0)
    set_left, set_right = st.columns([1.65, 1])
    with set_left:
        _render_settings_form(s_rev)
    with set_right:
        _render_json_and_logo_panel(s_rev, active_logo_uri)
