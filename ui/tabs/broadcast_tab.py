"""Tab 2: Custom bulk email announcement (1 person / multi-select / whole company)."""

from __future__ import annotations

import pandas as pd
import streamlit as st
import streamlit.components.v1 as components

import config.constants as constants
from ui.cache import cached_known_contacts, db_cache_sig, run_broadcast_with_progress
from ui.components.directory_table import (
    render_failed_recipients_editor,
    render_modern_directory,
    validate_recipient_email_edits,
)
from ui.dialogs import open_confirm_broadcast_dialog, open_contact_form_dialog
from ui.icons import fi, sec_heading
from ui.state import PayrollContext
from utils import history_store, validators
from utils.email_sender import render_custom_email_content
from utils.excel_handler import export_contacts_excel_bytes


def _select_recipients(ctx: PayrollContext) -> tuple[str, list[dict], list[str]]:
    with st.container(border=True):
        sec_heading("Bước 1 — Chọn phạm vi & Danh sách người nhận", "users-alt")
        bc_scope = st.radio(
            "Phạm vi gửi",
            options=[
                "Gửi 1 người",
                "Gửi nhiều người (Chọn hoặc nhập)",
                "Gửi Toàn công ty",
            ],
            horizontal=True,
            key="bc_scope_radio",
        )

        dir_df = cached_known_contacts(db_cache_sig(), int(st.session_state.get("dir_rev", 0)))
        tab1_recs = (
            ctx.working_df[["EmployeeNumber", "Name", "Department", "Email"]].to_dict("records")
            if (ctx.loaded_valid and not ctx.working_df.empty)
            else None
        )
        if dir_df.empty and tab1_recs:
            base_roster_df = ctx.working_df[["EmployeeNumber", "Name", "Department", "Email"]].copy()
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

        if bc_scope == "Gửi 1 người":
            s_c1, s_c2, s_add = st.columns([1.4, 2.3, 0.9], vertical_alignment="bottom")
            pick_options = ["Nhập địa chỉ email trực tiếp"]
            roster_rows = base_roster_df.to_dict("records") if not base_roster_df.empty else []
            existing_mails_single = {str(r.get("Email", "")).strip().lower() for r in roster_rows if r.get("Email")}
            for idx_r, r_item in enumerate(roster_rows, start=1):
                lbl = f"{idx_r}. {r_item.get('EmployeeNumber') or 'NV'} — {r_item['Name']} ({r_item['Email']})"
                pick_options.append(lbl)

            with s_c1:
                picked = st.selectbox("Chọn nhanh nhân sự hoặc nhập tay", options=pick_options, key="bc_single_pick")
            with s_c2:
                if picked == "Nhập địa chỉ email trực tiếp":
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
                        if validators.validate_email(single_mail):
                            selected_recipients = [{
                                "EmployeeNumber": "",
                                "Name": single_name or single_mail.split("@")[0],
                                "Department": "",
                                "Email": single_mail,
                            }]
                        else:
                            invalid_manual_addrs = [single_mail]
                else:
                    picked_idx = pick_options.index(picked) - 1
                    chosen = roster_rows[picked_idx]
                    st.info(f"Sẽ gửi tới **{chosen['Name']}** — `{chosen['Email']}`")
                    selected_recipients = [chosen]
            with s_add:
                if st.button("Thêm email", width="stretch", key="btn_single_add_dlg"):
                    open_contact_form_dialog(mode="add", existing_emails=existing_mails_single)

        elif bc_scope == "Gửi nhiều người (Chọn hoặc nhập)":
            picked_rows = render_modern_directory(base_roster_df, tab1_recs)
            selected_recipients.extend(picked_rows)
            extra_raw = st.text_area(
                "Hoặc nhập thêm email ngoài danh bạ (cách nhau bởi dấu phẩy `,`, chấm phẩy `;` hoặc xuống dòng)",
                placeholder="a@tranlecorp.com.vn, b@gmail.com\nc@tranlecorp.com.vn",
                height=72,
                key="bc_manual_multi",
            )
            manual_ok, invalid_manual_addrs = validators.parse_manual_emails(extra_raw)
            selected_recipients.extend(manual_ok)
        else:
            if base_roster_df.empty:
                st.info("Danh bạ hiện đang trống. Bấm **Thêm email** hoặc **Nhập Excel** để tạo danh sách.")
            else:
                selected_recipients = base_roster_df.to_dict("records")
                st.success(f"Đã tự động nạp toàn công ty từ {roster_source_label}.")
                if not dir_df.empty and tab1_recs:
                    dir_mails = {str(m).strip().lower() for m in dir_df["Email"] if m}
                    missing_t1 = [
                        r for r in tab1_recs
                        if str(r.get("Email", "")).strip() and str(r.get("Email", "")).strip().lower() not in dir_mails
                    ]
                    if missing_t1:
                        syn_c1, syn_c2 = st.columns([3.2, 1.3], vertical_alignment="center")
                        syn_c1.info(
                            f"Phát hiện **{len(missing_t1)}** nhân sự ở Tab 1 chưa có trong Danh bạ Công ty lưu sẵn."
                        )
                        if syn_c2.button("Đồng bộ thêm từ Tab 1", width="stretch", key="bc_sync_tab1"):
                            cnt = history_store.upsert_company_contacts(missing_t1)
                            history_store.log_activity("Cập nhật danh bạ", f"Đồng bộ {cnt} nhân sự mới từ Tab 1")
                            st.session_state.dir_rev = st.session_state.get("dir_rev", 0) + 1
                            st.session_state.bc_dir_ok = f"Đã đồng bộ thêm {cnt} nhân sự từ Tab 1 vào Danh bạ."
                            st.rerun()
            with st.container(key="tl_exp_bc_dir"):
                with st.expander(f"Xem & Quản lý Danh bạ Công ty — Thêm / Sửa / Xóa ({len(base_roster_df)} người)", expanded=False):
                    render_modern_directory(base_roster_df, tab1_recs, selection_for_send=False)

        selected_recipients = validators.dedupe_contacts(selected_recipients)
        if invalid_manual_addrs:
            st.error(f"Email sai định dạng: {', '.join(invalid_manual_addrs)}")
        st.markdown(
            f'<div style="font-size:12.5px;color:#64748b;margin-top:4px;" class="tl-inline-ico">'
            f'{fi("bullseye-arrow")}<span>Tổng số người nhận hợp lệ (đã lọc trùng): <b>{len(selected_recipients)}</b> người</span>'
            f'</div>',
            unsafe_allow_html=True,
        )

    return bc_scope, selected_recipients, invalid_manual_addrs


def _render_broadcast_results(comp_disp: str) -> None:
    if st.session_state.get("broadcast_results") is None:
        return
    bc_res_df = st.session_state.broadcast_results
    with st.container(key="tl_exp_bc_res"):
        with st.expander("Kết quả Gửi Mail Thông báo", expanded=True):
            bc_retry_flash = st.session_state.pop("bc_retry_flash_err", None)
            if bc_retry_flash:
                st.error(bc_retry_flash)

            r1, r2 = st.columns(2)
            r1.metric("Đã gửi", int((bc_res_df["Status"] == "Đã gửi").sum()))
            r2.metric("Lỗi / Vượt hạn mức", int((bc_res_df["Status"] != "Đã gửi").sum()))
            disp_bc = bc_res_df[["Name", "Email", "Status", "Message"]].rename(
                columns={"Name": "Người nhận", "Status": "Trạng thái", "Message": "Chi tiết"}
            )
            st.dataframe(disp_bc, width="stretch", hide_index=True)

            retry_bc_rows = bc_res_df[bc_res_df["Status"] != "Đã gửi"]
            bp = st.session_state.get("broadcast_params") or {}
            if not retry_bc_rows.empty and bp.get("recipients"):
                bc_retry_rev = int(st.session_state.get("bc_retry_rev", 0))
                ed_bc = render_failed_recipients_editor(
                    retry_bc_rows,
                    name_col="Name",
                    name_label="Người nhận",
                    editor_key=f"bc_failed_editor_{bc_retry_rev}_{len(retry_bc_rows)}",
                    hint_target="Danh bạ Công ty",
                )
                bc_indices = [int(v) for v in ed_bc["orig_indices"]]
                bc_names = ed_bc["orig_names"]
                bc_new_mails = ed_bc["new_emails"]
                bc_chosen_pos = ed_bc["chosen_pos"]
                bc_changed = {int(k): v for k, v in ed_bc["chosen_changed"].items()}
                bc_btn_lbl = (
                    f"Cập nhật {len(bc_changed)} Email & Gửi lại ({len(bc_chosen_pos)} người)"
                    if bc_changed
                    else f"Chỉ gửi lại {len(bc_chosen_pos)} người bị lỗi / vượt hạn mức"
                )
                if st.button(bc_btn_lbl, type="primary", width="stretch", disabled=not bc_chosen_pos, key="btn_bc_retry"):
                    bc_errs = validate_recipient_email_edits(
                        target_positions=bc_chosen_pos,
                        orig_indices=bc_indices,
                        orig_names=bc_names,
                        new_emails=bc_new_mails,
                        changed_map=bc_changed,
                        full_df=bc_res_df,
                        index_col="_row_idx",
                    )
                    if bc_errs:
                        st.error("**Vui lòng kiểm tra lại Email vừa sửa:**\n" + "\n".join(bc_errs))
                    else:
                        upd_bc = bc_res_df.copy()
                        if bc_changed:
                            for r_i, (old_m, new_m) in bc_changed.items():
                                upd_bc.loc[upd_bc["_row_idx"] == r_i, "Email"] = new_m
                                history_store.replace_contact_email(old_m, new_m)
                            for idx_p, rec_item in enumerate(bp.get("recipients", [])):
                                r_key = int(rec_item.get("_row_idx", idx_p))
                                if r_key in bc_changed:
                                    rec_item["Email"] = bc_changed[r_key][1]
                            st.session_state.broadcast_results = upd_bc
                            st.session_state.dir_rev = int(st.session_state.get("dir_rev", 0)) + 1
                            st.session_state.bc_retry_rev = bc_retry_rev + 1
                            st.session_state.bc_contacts_updated = True

                        retry_targets = [
                            {"_row_idx": bc_indices[p], "Name": bc_names[p], "Email": bc_new_mails[p]}
                            for p in bc_chosen_pos
                        ]
                        ret_list, _, ret_err = run_broadcast_with_progress(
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
                            if bc_changed:
                                st.session_state.bc_retry_flash_err = ret_err
                                st.rerun()
                            st.error(ret_err)
                        elif ret_list is not None:
                            for it in ret_list:
                                m = upd_bc["_row_idx"] == it["_row_idx"]
                                for ck, vk in it.items():
                                    upd_bc.loc[m, ck] = vk
                            st.session_state.broadcast_results = upd_bc
                            ret_ok = sum(1 for it in ret_list if it.get("Status") == "Đã gửi")
                            history_store.log_activity(
                                "Gửi bù thông báo",
                                f"Gửi lại {ret_ok}/{len(ret_list)} người thành công — {bp['subject']}",
                                status="Thành công" if ret_ok == len(ret_list) else "Cảnh báo",
                            )
                            st.rerun()

            if st.session_state.get("bc_contacts_updated"):
                latest_contacts = history_store.list_known_contacts()
                if not latest_contacts.empty:
                    st.download_button(
                        "Tải Danh bạ Email Công ty đã cập nhật (.xlsx)",
                        data=lambda df_c=latest_contacts, cn=comp_disp: export_contacts_excel_bytes(df_c, cn),
                        file_name="danh_ba_email_cong_ty.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        width="stretch",
                        key="bc_dl_updated_xlsx",
                    )

            d1, d2 = st.columns(2)
            d1.download_button(
                "Tải kết quả (.csv)",
                data=disp_bc.to_csv(index=False).encode("utf-8-sig"),
                file_name="ket_qua_gui_thong_bao.csv",
                mime="text/csv",
                width="stretch",
                key="bc_dl_csv",
            )
            if d2.button("Xóa kết quả thông báo", width="stretch", key="btn_bc_clear"):
                st.session_state.broadcast_results = None
                st.session_state.broadcast_params = {}
                st.session_state.bc_contacts_updated = False
                st.rerun()


@st.fragment
def render_broadcast_tab(ctx: PayrollContext) -> None:
    """Render Tab 2 (Custom Bulk Email Announcement) isolated in a fragment for instant UI updates."""
    comp_disp = st.session_state.company_name or constants.DEFAULT_COMPANY_NAME
    bc_scope, selected_recipients, _ = _select_recipients(ctx)

    with st.container(border=True):
        sec_heading("Bước 2 — Thiết kế Header, Tiêu đề & Nội dung Email", "pen-field")
        h1, h2 = st.columns(2)
        with h1:
            bc_header = st.text_input(
                "Header đầu thư (Dòng tiêu đề lớn nổi bật bên trong Email)",
                value="THÔNG BÁO TỪ PHÒNG KẾ TOÁN",
                key="bc_header_input",
            )
            bc_sender_label = st.text_input(
                "Tên người gửi hiển thị",
                value=f"Phòng Kế toán - {comp_disp}",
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
                "Nhịp nghỉ giữa mỗi email (giây)",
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
                "Phòng Kế toán xin thông báo đến Anh/Chị nội dung sau:\n"
                "- ...\n\n"
                "Anh/Chị vui lòng theo dõi và phối hợp thực hiện.\n"
                "Nếu có thắc mắc, xin vui lòng phản hồi trực tiếp lại email này."
            ),
            height=170,
            key="bc_body_input",
        )
        bc_files = st.file_uploader(
            "Đính kèm tài liệu / thông báo PDF, Word, Excel (tùy chọn, chọn được nhiều file)",
            accept_multiple_files=True,
            key="bc_attach_uploader",
        )
        bc_attachments = [(f.name, f.getvalue()) for f in bc_files] if bc_files else []

        sample_rec = selected_recipients[0] if selected_recipients else {"Name": "Nguyễn Văn An", "Email": "an.nv@tranlecorp.com.vn"}
        p_subj, _, _, p_html = render_custom_email_content(
            recipient_name=sample_rec["Name"],
            recipient_email=sample_rec["Email"],
            sender_name=bc_sender_label or f"Phòng Kế toán - {comp_disp}",
            reply_to=st.session_state.smtp_from or st.session_state.smtp_email,
            subject=bc_subject,
            header_title=bc_header,
            body_text=bc_body,
        )
        with st.container(key="tl_exp_bc_preview"):
            with st.expander("Xem trước giao diện Email thực tế trước khi gửi", expanded=False):
                st.caption(
                    f"**Subject:** `{p_subj}`"
                    + (f" | **Đính kèm ({len(bc_attachments)}):** {', '.join(n for n, _ in bc_attachments)}" if bc_attachments else "")
                )
                components.html(p_html, height=390, scrolling=True)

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
        st.warning("**Chưa thể gửi:** " + " • ".join(bc_errors))

    if st.button(
        f"Gửi Email Thông báo ({len(selected_recipients)} người)",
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
        bc_res, bc_quota, bc_conn_err = run_broadcast_with_progress(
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
            history_store.log_activity(
                "Gửi mail thông báo",
                f"{bc_scope}: {sent_n}/{len(bc_df)} thành công — {bc_subject.strip()}",
                detail=f"Header: {bc_header.strip()} | Đính kèm: {len(bc_attachments)} file" + (" | Vượt hạn mức" if bc_quota else ""),
                status="Thành công" if fail_n == 0 else "Cảnh báo",
            )
            st.rerun()

    _render_broadcast_results(comp_disp)
