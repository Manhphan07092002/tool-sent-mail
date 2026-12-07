"""Tab 1: Payslip dispatch workflow (upload, audit, edit notes, test email, batch send)."""

from __future__ import annotations

import re
from datetime import datetime
from pathlib import Path

import pandas as pd
import streamlit as st

import config.constants as constants
from ui.cache import (
    cached_audit_payroll,
    cached_list_sheets,
    cached_load_payroll,
    cached_sent_emails,
    db_cache_sig,
    run_payslip_with_progress,
)
from ui.components.directory_table import (
    render_failed_recipients_editor,
    validate_recipient_email_edits,
)
from ui.dialogs import open_confirm_send_dialog, open_folder_picker_dialog
from ui.icons import fi, sec_heading
from ui.state import (
    PayrollContext,
    add_test_row,
    build_company_config,
    build_email_sender,
    remove_test_row,
    valid_logo_path,
)
from ui.styles import render_kpi_cards, render_workflow_steps
from utils import history_store, validators
from utils.email_sender import run_test_payslip_emails
from utils.excel_handler import update_payroll_emails_bytes
from utils.temp_storage import build_zip_bytes, cleanup_temp_dir, make_temp_dir


def _render_audit_warnings(audit_df: pd.DataFrame, warn_indices: set) -> None:
    if audit_df.empty:
        return
    with st.container(key="tl_exp_audit"):
        with st.expander(
            f"Phát hiện {len(audit_df)} lưu ý đối soát trên {len(warn_indices)} nhân sự (Bấm để rà soát chi tiết)",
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


def _render_payroll_editor(
    df: pd.DataFrame,
    file_sig: str,
    payroll_period: str,
    warn_indices: set,
    kpi_slot,
) -> tuple[pd.DataFrame, pd.DataFrame]:
    state_df = st.session_state.editor_state_df
    with st.container(key="tl_exp_editor"):
        with st.expander("Bước 2 — Kiểm duyệt danh sách nhận lương & Duyệt ghi chú in lên PDF", expanded=True):
            all_depts = [d for d in dict.fromkeys(df["Department"].tolist()) if d] if "Department" in df.columns else []
            f_c1, f_c2, f_c3, f_c4, f_c5 = st.columns(
                [2.5, 2.2, 1.45, 1.05, 1.05],
                gap="small",
                vertical_alignment="bottom",
            )
            with f_c1:
                selected_depts = st.multiselect(
                    "Bộ phận / Văn phòng",
                    options=all_depts,
                    default=[],
                    placeholder="Tất cả bộ phận...",
                    key="t1_dept_filter",
                )
            with f_c2:
                emp_kw = st.text_input(
                    "Tìm nhanh nhân sự",
                    placeholder="Nhập tên, mã NV hoặc email...",
                    key="t1_emp_kw",
                ).strip().lower()
            with f_c3:
                only_warn_btn = st.checkbox(
                    f"Lưu ý ({len(warn_indices)})",
                    value=False,
                    disabled=not warn_indices,
                    help="Chỉ hiển thị những nhân viên có cảnh báo đối soát",
                    key="t1_only_warn",
                )
            with f_c4:
                btn_select_all = st.button(
                    "Chọn hết",
                    width="stretch",
                    help="Tích chọn Gửi tất cả nhân viên đang hiển thị",
                    key="t1_btn_all",
                )
            with f_c5:
                btn_deselect_all = st.button(
                    "Bỏ chọn",
                    width="stretch",
                    help="Bỏ tích Gửi các nhân viên đang hiển thị",
                    key="t1_btn_none",
                )

            vis_mask = pd.Series(True, index=df.index)
            if selected_depts:
                vis_mask &= df["Department"].isin(selected_depts)
            if emp_kw:
                vis_mask &= pd.Series(
                    [
                        history_store.vn_matches(f"{n} {e} {m}", emp_kw)
                        for n, e, m in zip(df["Name"], df["EmployeeNumber"], df["Email"])
                    ],
                    index=df.index,
                )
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
            editor_view["Flag"] = ["⚠" if idx in warn_indices else "" for idx in visible_indices]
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
    return working_df, selected_df


def _render_test_email_panel(
    working_df: pd.DataFrame,
    sheet_meta: dict,
    payroll_period: str,
    *,
    use_random_password: bool,
    custom_email_note: str,
) -> None:
    with st.container(key="tl_exp_test"):
        with st.expander("Gửi thử email kiểm tra trước khi phát hành hàng loạt", expanded=False):
            hdr_c1, hdr_c2, _ = st.columns([5, 5, 1])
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
                        "",
                        key=f"del_test_{rid}",
                        width="stretch",
                        disabled=len(st.session_state.test_send_rows) <= 1,
                        on_click=remove_test_row,
                        args=(rid,),
                    )

            act_add_col, act_send_col = st.columns([1, 3])
            with act_add_col:
                st.button("Thêm hàng", width="stretch", key="t1_btn_add_test", on_click=add_test_row, args=(len(working_df),))
            with act_send_col:
                send_test_clicked = st.button("Gửi email thử theo danh sách trên", width="stretch", key="t1_btn_send_test")

            if not send_test_clicked:
                return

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
                    if not validators.validate_email(addr):
                        input_errors.append(f"Hàng {row_no}: Email `{addr}` không đúng định dạng.")
                    else:
                        test_jobs.append((row_no, e_idx, addr))

            if input_errors:
                for err in input_errors:
                    st.error(err)
            elif not st.session_state.config_loaded:
                st.error("Chưa cấu hình tài khoản SMTP. Vui lòng thiết lập tại tab **Cấu hình Hệ thống**.")
            else:
                with st.spinner(f"Đang tạo PDF và gửi {len(test_jobs)} email thử..."):
                    test_company_cfg = build_company_config(sheet_meta)
                    tester = build_email_sender(test_company_cfg["company_name"])
                    outcomes, test_ok_cnt, test_targets, conn_msg = run_test_payslip_emails(
                        working_df,
                        test_jobs,
                        use_random_password=use_random_password,
                        custom_note=custom_email_note,
                        logo_path=valid_logo_path(st.session_state.company_logo_path),
                        company_config=test_company_cfg,
                        email_sender=tester,
                    )

                if conn_msg:
                    st.session_state.smtp_state = "failed"
                    history_store.log_activity(
                        "Gửi mail thử",
                        f"Không kết nối được SMTP khi gửi thử ({len(test_jobs)} email)",
                        payroll_period=payroll_period,
                        detail=conn_msg,
                        status="Thất bại",
                    )
                    st.error(f"Không kết nối được máy chủ SMTP: {conn_msg}")
                else:
                    st.session_state.smtp_state = "verified"
                    for item in outcomes:
                        if item["send_ok"]:
                            pwd_info = f" | Mật khẩu mở PDF: `{item['test_pwd']}`" if item["test_pwd"] else ""
                            st.success(
                                f"Hàng {item['row_no']}: Đã gửi phiếu của **{item['name']}** tới **{item['target_addr']}**{pwd_info}{item['db_warn']}"
                            )
                        else:
                            st.error(f"Hàng {item['row_no']} ({item['target_addr']}): {item['send_msg']}")
                    history_store.log_activity(
                        "Gửi mail thử",
                        f"Gửi email thử: {test_ok_cnt}/{len(test_jobs)} thành công",
                        payroll_period=payroll_period,
                        detail=f"Người nhận: {', '.join(test_targets[:5])}",
                        status="Thành công" if test_ok_cnt == len(test_jobs) else ("Cảnh báo" if test_ok_cnt > 0 else "Thất bại"),
                    )


def _render_dispatch_card(
    selected_df: pd.DataFrame,
    audit_df: pd.DataFrame,
    sheet_meta: dict,
    payroll_period: str,
    *,
    dry_run: bool,
    use_random_password: bool,
    send_delay_sec: float,
    custom_email_note: str,
) -> None:
    with st.container(border=True):
        sec_heading("Bước 3 — Phát hành Phiếu lương", "rocket-lunch")
        if dry_run:
            st.markdown(
                f'<div class="tl-inline-ico" style="font-weight:700;color:#0f172a;margin-bottom:6px;">'
                f'{fi("folder-open")}<span>Vị trí lưu file PDF chạy thử</span></div>',
                unsafe_allow_html=True,
            )
            dir_col, btn_col = st.columns([4, 1])
            with btn_col:
                if st.button("Chọn thư mục...", width="stretch", key="t1_btn_browse_dir"):
                    st.session_state.browse_dir = st.session_state.output_directory
                    open_folder_picker_dialog()
            with dir_col:
                st.info(f"`{st.session_state.output_directory or 'Chưa chọn thư mục'}`")

        run_df = selected_df
        if not dry_run and not selected_df.empty:
            already_sent = cached_sent_emails(payroll_period, db_cache_sig())
            dup_mask = selected_df["Email"].str.lower().isin(already_sent)
            if dup_mask.any():
                dup_cnt = int(dup_mask.sum())
                st.warning(
                    f"Sổ lịch sử ghi nhận kỳ **{payroll_period}** đã gửi thành công cho "
                    f"**{dup_cnt}/{len(selected_df)}** nhân sự đang chọn."
                )
                skip_sent = st.checkbox(
                    "Tự động bỏ qua nhân sự đã nhận phiếu lương kỳ này (chống gửi trùng)",
                    value=True,
                    key="t1_skip_dup",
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
            st.warning("**Chưa thể bắt đầu:**\n" + "\n".join(f"• {r}" for r in missing_requirements))

        st.session_state.last_custom_note = custom_email_note
        st.session_state.last_send_delay = float(send_delay_sec)
        st.session_state.last_use_random_pwd = bool(use_random_password)
        st.session_state.last_dry_run = bool(dry_run)
        st.session_state.last_output_dir = st.session_state.output_directory
        st.session_state.last_sheet_meta = sheet_meta

        action_label = (
            f"Xuất thử file PDF ({len(run_df)} nhân viên)"
            if dry_run else
            f"Phát hành Email Phiếu lương ({len(run_df)} nhân viên)"
        )
        clicked_dispatch = st.button(action_label, type="primary", width="stretch", disabled=not can_send, key="t1_btn_dispatch")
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
                    st.session_state.temp_dir = make_temp_dir()
                pdf_output_dir = st.session_state.temp_dir

            company_config = build_company_config(sheet_meta)
            results, quota_exceeded, conn_err = run_payslip_with_progress(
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
                history_store.log_activity(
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
                pdf_list = results_df_out["PDF"].tolist() if "PDF" in results_df_out.columns else []
                st.session_state.results_zip_bytes = build_zip_bytes(pdf_list)
                if dry_run:
                    ok_cnt = sum(1 for r in results if r["Status"] == "Đã tạo PDF")
                    history_store.log_activity(
                        "Xuất PDF chạy thử",
                        f"Xuất {ok_cnt}/{len(run_df)} file PDF chạy thử",
                        payroll_period=payroll_period,
                        detail=f"Thư mục: {pdf_output_dir} | Mật khẩu PDF: {'Có' if use_random_password else 'Không'}",
                        status="Thành công" if ok_cnt == len(run_df) else "Cảnh báo",
                    )
                else:
                    sent_cnt = sum(1 for r in results if r["Status"] == "Đã gửi")
                    fail_cnt = len(results) - sent_cnt
                    history_store.log_activity(
                        "Gửi mail thật",
                        f"Phát hành phiếu lương: {sent_cnt}/{len(run_df)} thành công",
                        payroll_period=payroll_period,
                        detail=f"Lỗi/chưa gửi: {fail_cnt} | Từ: {st.session_state.smtp_from or st.session_state.smtp_email}",
                        status="Thành công" if fail_cnt == 0 else ("Cảnh báo" if sent_cnt > 0 else "Thất bại"),
                    )
                if quota_exceeded:
                    sent_count = sum(1 for r in results if r["Status"] == "Đã gửi")
                    st.error(f"Chạm hạn mức gửi mail của máy chủ! Đã gửi: {sent_count} | Còn lại: {len(run_df) - sent_count}")
                elif dry_run:
                    st.toast(f"Đã xuất PDF tại: {pdf_output_dir}")
                else:
                    st.toast("Đã hoàn tất phát hành phiếu lương!")
                st.rerun()


def _render_patched_download_bar(note_text: str, *, key: str, primary: bool = False) -> None:
    patched_bytes = st.session_state.get("patched_payroll_bytes") or b""
    if not patched_bytes:
        return
    p_name = st.session_state.get("patched_payroll_name") or "bang_luong_cap_nhat.xlsx"
    p_mime = (
        "text/csv"
        if p_name.lower().endswith(".csv")
        else "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )
    c_msg, c_btn = st.columns([2.1, 1.2], vertical_alignment="center")
    (c_msg.success if primary else c_msg.info)(note_text.format(name=p_name))
    with c_btn:
        st.download_button(
            f"Tải file đã cập nhật ({p_name})",
            data=patched_bytes,
            file_name=p_name,
            mime=p_mime,
            type="primary" if primary else "secondary",
            width="stretch",
            key=key,
        )


def _render_batch_results(payroll_period: str) -> None:
    if st.session_state.processing_results is None:
        return
    if payroll_period == "N/A" and st.session_state.get("df") is not None and "PayrollPeriod" in st.session_state.df.columns and not st.session_state.df.empty:
        payroll_period = str(st.session_state.df["PayrollPeriod"].iloc[0] or "N/A")
    results_df = st.session_state.processing_results
    with st.container(key="tl_exp_batch"):
        with st.expander("Kết quả xử lý phiên vừa chạy", expanded=True):
            retry_flash_err = st.session_state.pop("t1_retry_flash_err", None)
            if retry_flash_err:
                st.error(retry_flash_err)

            c1, c2, c3 = st.columns(3)
            c1.metric("Thành công", len(results_df[results_df["Status"].isin(["Đã gửi", "Đã tạo PDF"])]))
            c2.metric("Thất bại / Chưa gửi", len(results_df[results_df["Status"].isin(["Thất bại", "Vượt hạn mức"])]))
            c3.metric("Lỗi", len(results_df[results_df["Status"] == "Lỗi"]))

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
                was_dry_run = bool(st.session_state.get("last_dry_run", False))
                retry_rev = int(st.session_state.get("retry_editor_rev", 0))
                ed_state = render_failed_recipients_editor(
                    failed_rows_df,
                    name_col="Employee",
                    name_label="Nhân viên",
                    editor_key=f"t1_failed_editor_{retry_rev}_{len(failed_rows_df)}",
                    hint_target="file Excel bảng lương",
                )
                orig_indices = ed_state["orig_indices"]
                chosen_positions = ed_state["chosen_pos"]
                chosen_changed = ed_state["chosen_changed"]
                all_changed = ed_state["all_changed"]
                chosen_cnt = len(chosen_positions)

                if was_dry_run:
                    retry_label = (
                        f"Cập nhật {len(chosen_changed)} Email & Xuất lại PDF ({chosen_cnt} nhân sự)"
                        if chosen_changed
                        else f"Xuất lại PDF cho {chosen_cnt} nhân sự bị lỗi"
                    )
                else:
                    retry_label = (
                        f"Cập nhật {len(chosen_changed)} Email & Gửi lại ({chosen_cnt} nhân sự)"
                        if chosen_changed
                        else f"Chỉ gửi lại {chosen_cnt} nhân sự bị lỗi / vượt hạn mức"
                    )

                def _apply_email_changes(target_pos: list[int], target_changes: dict) -> bool:
                    errs = validate_recipient_email_edits(
                        target_positions=target_pos,
                        orig_indices=orig_indices,
                        orig_names=ed_state["orig_names"],
                        new_emails=ed_state["new_emails"],
                        changed_map=target_changes,
                        full_df=st.session_state.df,
                    )
                    if errs:
                        st.error("**Vui lòng kiểm tra lại địa chỉ Email vừa sửa:**\n" + "\n".join(errs))
                        return False
                    if not target_changes:
                        return True

                    overrides = dict(st.session_state.get("email_overrides") or {})
                    upd_res = results_df.copy()
                    for ri, (old_m, new_m) in target_changes.items():
                        overrides[ri] = new_m
                        if ri in st.session_state.df.index:
                            st.session_state.df.loc[ri, "Email"] = new_m
                        upd_res.loc[upd_res["_row_idx"] == ri, "Email"] = new_m
                        history_store.replace_contact_email(old_m, new_m)

                    st.session_state.email_overrides = overrides
                    st.session_state.processing_results = upd_res
                    st.session_state.dir_rev = int(st.session_state.get("dir_rev", 0)) + 1
                    st.session_state.editor_rev = int(st.session_state.get("editor_rev", 0)) + 1
                    st.session_state.retry_editor_rev = retry_rev + 1

                    raw_src = st.session_state.get("active_raw_bytes")
                    fname_src = st.session_state.get("active_file_name") or "bang_luong_cap_nhat.xlsx"
                    if raw_src:
                        st.session_state.patched_payroll_bytes = update_payroll_emails_bytes(
                            raw_src,
                            fname_src,
                            st.session_state.get("active_sheet_name", 0),
                            st.session_state.get("last_sheet_meta") or {},
                            overrides,
                        )
                        st.session_state.patched_payroll_name = fname_src

                    history_store.log_activity(
                        "Cập nhật Email bảng lương",
                        f"Sửa {len(target_changes)} địa chỉ email lỗi trong bảng lương",
                        payroll_period=payroll_period,
                        detail=", ".join(f"{om} -> {nm}" for om, nm in list(target_changes.values())[:5]),
                    )
                    return True

                if all_changed:
                    act_retry_c, act_save_c = st.columns([2, 1.15])
                else:
                    act_retry_c, act_save_c = st.container(), None

                with act_retry_c:
                    clicked_retry = st.button(
                        retry_label,
                        type="primary",
                        width="stretch",
                        disabled=chosen_cnt == 0,
                        key="t1_btn_retry",
                    )
                clicked_save_only = False
                if act_save_c is not None:
                    with act_save_c:
                        clicked_save_only = st.button(
                            f"Chỉ lưu {len(all_changed)} Email vào Excel",
                            width="stretch",
                            key="t1_btn_save_mail_only",
                        )

                if clicked_save_only:
                    all_changed_pos = [p for p, ri in enumerate(orig_indices) if ri in all_changed]
                    if _apply_email_changes(all_changed_pos, all_changed):
                        st.toast("Đã cập nhật địa chỉ Email mới vào bảng lương!")
                        st.rerun()

                if clicked_retry:
                    if _apply_email_changes(chosen_positions, chosen_changed):
                        cur_results_df = st.session_state.processing_results
                        if was_dry_run:
                            retry_out_dir = st.session_state.get("last_output_dir") or st.session_state.output_directory
                        else:
                            if st.session_state.temp_dir is None:
                                st.session_state.temp_dir = make_temp_dir()
                            retry_out_dir = st.session_state.temp_dir
                        retry_indices = [orig_indices[p] for p in chosen_positions if orig_indices[p] in st.session_state.df.index]
                        retry_target_df = st.session_state.df.loc[retry_indices]
                        retry_cfg = build_company_config(st.session_state.get("last_sheet_meta", {}))
                        retried_list, _, retry_err = run_payslip_with_progress(
                            retry_target_df,
                            dry_run=was_dry_run,
                            use_random_password=st.session_state.get("last_use_random_pwd", True),
                            custom_note=st.session_state.get("last_custom_note", ""),
                            send_delay_sec=st.session_state.get("last_send_delay", 0.5),
                            pdf_output_dir=retry_out_dir,
                            company_config=retry_cfg,
                            logo_path=st.session_state.company_logo_path,
                        )
                        if retry_err:
                            history_store.log_activity(
                                "Gửi mail thật",
                                f"Gửi bù thất bại do lỗi kết nối ({len(retry_target_df)} nhân sự)",
                                payroll_period=payroll_period,
                                detail=retry_err,
                                status="Thất bại",
                            )
                            if chosen_changed:
                                st.session_state.t1_retry_flash_err = retry_err
                                st.rerun()
                            st.error(retry_err)
                        elif retried_list is not None:
                            ok_status = "Đã tạo PDF" if was_dry_run else "Đã gửi"
                            retry_ok = sum(1 for r in retried_list if r["Status"] == ok_status)
                            history_store.log_activity(
                                "Xuất PDF chạy thử" if was_dry_run else "Gửi mail thật",
                                f"{'Xuất lại' if was_dry_run else 'Gửi bù'} dòng lỗi: {retry_ok}/{len(retry_target_df)} thành công",
                                payroll_period=payroll_period,
                                status="Thành công" if retry_ok == len(retry_target_df) else ("Cảnh báo" if retry_ok > 0 else "Thất bại"),
                            )
                            updated_df = cur_results_df.copy()
                            for item in retried_list:
                                match = updated_df["_row_idx"] == item["_row_idx"]
                                for col_k, val_k in item.items():
                                    updated_df.loc[match, col_k] = val_k
                            st.session_state.processing_results = updated_df
                            pdf_list = updated_df["PDF"].tolist() if "PDF" in updated_df.columns else []
                            st.session_state.results_zip_bytes = build_zip_bytes(pdf_list)
                            st.rerun()

            _render_patched_download_bar(
                f"Đã cập nhật **{len(st.session_state.get('email_overrides') or {})} địa chỉ Email mới** "
                "vào file `{name}` (giữ nguyên định dạng & công thức kế toán).",
                key="t1_dl_updated_xlsx",
                primary=True,
            )

            dl_c1, dl_c2, dl_c3 = st.columns(3)
            with dl_c1:
                st.download_button(
                    "Tải báo cáo kết quả (.csv)",
                    data=display_df.to_csv(index=False).encode("utf-8-sig"),
                    file_name="ket_qua_phat_hanh_luong.csv",
                    mime="text/csv",
                    width="stretch",
                    key="t1_dl_csv",
                )
            with dl_c2:
                zip_bytes = st.session_state.get("results_zip_bytes") or b""
                st.download_button(
                    "Tải toàn bộ PDF đã tạo (.zip)",
                    data=zip_bytes,
                    file_name="phieu_luong_batch.zip",
                    mime="application/zip",
                    width="stretch",
                    disabled=not zip_bytes,
                    key="t1_dl_zip",
                )
            with dl_c3:
                if st.button("Đóng & xóa file tạm", width="stretch", key="t1_btn_clear"):
                    if st.session_state.temp_dir:
                        cleanup_temp_dir(st.session_state.temp_dir)
                        st.session_state.temp_dir = None
                    st.session_state.processing_results = None
                    st.session_state.results_zip_bytes = b""
                    st.rerun()


def default_payslip_note_example(payroll_period: str = "") -> str:
    """Build a context-aware monthly feedback note example (05th of the month following payroll_period)."""
    m = re.search(r"(\d{1,2})\s*[./-]\s*(20\d{2})", str(payroll_period or ""))
    if m and 1 <= int(m.group(1)) <= 12:
        month, year = int(m.group(1)), int(m.group(2))
    else:
        now = datetime.now()
        month, year = now.month, now.year
    next_m, next_y = (1, year + 1) if month == 12 else (month + 1, year)
    return (
        f"Anh/chị vui lòng kiểm tra phiếu lương và phản hồi về Phòng Kế toán "
        f"trước 17h00 ngày 05/{next_m:02d}/{next_y}."
    )


def _render_loaded_workspace(
    df: pd.DataFrame,
    file_sig: str,
    payroll_period: str,
    sheet_meta: dict,
    audit_df: pd.DataFrame,
    warn_indices: set,
) -> tuple[pd.DataFrame, pd.DataFrame]:
    kpi_slot = st.empty()
    _render_audit_warnings(audit_df, warn_indices)
    working_df, selected_df = _render_payroll_editor(df, file_sig, payroll_period, warn_indices, kpi_slot)

    with st.container(border=True):
        sec_heading("Tùy chọn bảo mật, lời nhắn tháng & chế độ phát hành", "sliders-h-square")
        opt_c1, opt_c2, opt_c3 = st.columns([2, 2, 1.2], vertical_alignment="bottom")
        with opt_c1:
            use_random_password = st.checkbox(
                "Đặt mật khẩu PDF ngẫu nhiên 6 ký tự (gửi kèm trong email)",
                value=True,
                key="t1_pwd_chk",
            )
        with opt_c2:
            dry_run = st.checkbox(
                "Chế độ Chạy thử (chỉ xuất file PDF ra máy, không gửi email)",
                value=False,
                key="t1_dry_chk",
            )
        with opt_c3:
            send_delay_sec = st.number_input(
                "Nhịp nghỉ (giây/mail)",
                min_value=0.0,
                max_value=10.0,
                value=0.5,
                step=0.1,
                help="Khoảng nghỉ giữa mỗi email giúp tránh bị máy chủ khóa tạm thời khi gửi đông người.",
                key="t1_delay_num",
            )
        note_example = default_payslip_note_example(payroll_period)
        custom_email_note = st.text_area(
            "Lời nhắn thông báo bổ sung trong nội dung email kỳ này (tùy chọn — nhấn phím Tab để điền mẫu nhanh)",
            placeholder=f"Ví dụ: {note_example}",
            height=68,
            key="t1_note_txt",
        )

    _render_test_email_panel(
        working_df,
        sheet_meta,
        payroll_period,
        use_random_password=use_random_password,
        custom_email_note=custom_email_note,
    )
    _render_dispatch_card(
        selected_df,
        audit_df,
        sheet_meta,
        payroll_period,
        dry_run=dry_run,
        use_random_password=use_random_password,
        send_delay_sec=float(send_delay_sec),
        custom_email_note=custom_email_note,
    )
    return working_df, selected_df


def render_dispatch_tab() -> PayrollContext:
    """Render Tab 1 (Payslip Dispatch) and return the active PayrollContext."""
    ctx = PayrollContext()
    step_bar_slot = st.empty()
    render_workflow_steps(step_bar_slot, has_file=False, has_results=st.session_state.processing_results is not None)

    with st.container(border=True):
        sec_heading("Bước 1 — Nạp dữ liệu bảng lương tháng", "folder-open")
        uploaded_file = st.file_uploader(
            "Chọn hoặc kéo thả file bảng lương Trần Lê (.xlsx / .csv)",
            type=["xlsx", "csv"],
            help="Hỗ trợ workbook Excel nhiều Sheet tháng và mẫu 'BẢNG THANH TOÁN LƯƠNG CHO CBCNV' nhiều dòng tiêu đề.",
        )

        selected_sheet = "CSV"
        if uploaded_file is not None:
            raw_file_bytes = uploaded_file.getvalue()
            try:
                sheet_list, default_sheet = cached_list_sheets(raw_file_bytes, uploaded_file.name)
                if len(sheet_list) > 1:
                    default_idx = sheet_list.index(default_sheet) if default_sheet in sheet_list else 0
                    with st.container(key="t1_sheet_sel"):
                        selected_sheet = st.selectbox(
                            f"Workbook có {len(sheet_list)} sheet — Chọn Sheet bảng lương cần xử lý",
                            options=sheet_list,
                            index=default_idx,
                            key=f"sheet_sel_{uploaded_file.name}_{len(raw_file_bytes)}",
                        )
                elif sheet_list:
                    selected_sheet = sheet_list[0]
            except Exception as e:
                st.error(f"Không đọc được danh sách sheet của file: {e}")
                uploaded_file = None

    if uploaded_file is not None:
        df = None
        sheet_meta: dict = {}
        try:
            df, sheet_meta = cached_load_payroll(uploaded_file.getvalue(), uploaded_file.name, selected_sheet)
        except Exception as e:
            st.error(f"Lỗi khi đọc file bảng lương: {e}")

        if df is not None:
            raw_bytes = uploaded_file.getvalue()
            file_sig = f"{uploaded_file.name}:{len(raw_bytes)}:{selected_sheet}"
            is_new_file = st.session_state.get("active_file_sig") != file_sig
            overrides = {} if is_new_file else (st.session_state.get("email_overrides") or {})
            if overrides:
                df = df.copy()
                for r_idx, new_mail in overrides.items():
                    if r_idx in df.index:
                        df.loc[r_idx, "Email"] = new_mail

            is_valid, validation_errors = validators.validate_excel_data(df, constants.REQUIRED_COLUMNS)

            if is_valid:
                if is_new_file:
                    if st.session_state.temp_dir:
                        cleanup_temp_dir(st.session_state.temp_dir)
                        st.session_state.temp_dir = None
                    st.session_state.processing_results = None
                    st.session_state.results_zip_bytes = b""
                    st.session_state.email_overrides = {}
                    st.session_state.patched_payroll_bytes = b""
                    st.session_state.patched_payroll_name = ""
                    st.session_state.retry_editor_rev = 0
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
                st.session_state.active_raw_bytes = raw_bytes
                st.session_state.active_file_name = uploaded_file.name
                st.session_state.active_sheet_name = selected_sheet

                if overrides and st.session_state.processing_results is None:
                    _render_patched_download_bar(
                        f"Đang áp dụng **{len(overrides)} địa chỉ Email đã chỉnh sửa** cho `{{name}}`.",
                        key="t1_step1_dl_updated_xlsx",
                    )

                render_workflow_steps(
                    step_bar_slot,
                    has_file=True,
                    has_results=st.session_state.processing_results is not None,
                )
                payroll_period = df["PayrollPeriod"].iloc[0] if "PayrollPeriod" in df.columns else "N/A"
                audit_sig = f"{file_sig}:{sorted(overrides.items())}" if overrides else file_sig
                audit_df = cached_audit_payroll(df, audit_sig)
                if is_new_file:
                    history_store.log_activity(
                        "Nạp bảng lương",
                        f"Nạp file {uploaded_file.name} (Sheet: {selected_sheet}) — {len(df)} nhân sự",
                        payroll_period=payroll_period,
                        detail=f"Lưu ý đối soát: {len(audit_df)} mục",
                    )
                warn_indices = set(audit_df["row_idx"].tolist()) if not audit_df.empty else set()
                working_df, selected_df = _render_loaded_workspace(
                    df, file_sig, payroll_period, sheet_meta, audit_df, warn_indices
                )
                ctx = PayrollContext(
                    loaded_valid=True,
                    working_df=working_df,
                    selected_df=selected_df,
                    sheet_meta=sheet_meta,
                    payroll_period=payroll_period,
                )
            else:
                st.error("Dữ liệu bảng lương chưa hợp lệ để xử lý!")
                for error in validation_errors:
                    st.error(f"• {error}")
                st.info(
                    "**Gợi ý khắc phục:** Kiểm tra xem bạn đã chọn đúng Sheet bảng lương tháng chưa, "
                    "hoặc tải biểu mẫu chuẩn ở thanh bên trái để đối chiếu cột dữ liệu."
                )

    _render_batch_results(ctx.payroll_period)
    return ctx
