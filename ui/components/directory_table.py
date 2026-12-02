"""Paginated interactive company contact directory component."""

from __future__ import annotations

import html

import pandas as pd
import streamlit as st

from ui.dialogs import (
    open_contact_form_dialog,
    open_delete_contacts_dialog,
    open_import_contacts_dialog,
)


def render_modern_directory(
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
        kw = st.text_input("Tìm nhanh nhân sự", placeholder="Tên, mã NV hoặc email...", key="bc_dir_kw").strip().lower()
    with f2:
        sel_depts = st.multiselect("Bộ phận", options=all_depts, default=[], placeholder="Tất cả bộ phận...", key="bc_dir_dept")
    with b_add:
        if st.button("Thêm email", type="primary", width="stretch", key="btn_open_add_dlg"):
            open_contact_form_dialog(mode="add", existing_emails=existing_mails)
    with b_imp:
        if st.button("Nhập Excel", width="stretch", key="btn_open_imp_dlg"):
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
        if act1.button("Chọn hết", width="stretch", key="bc_all_btn", disabled=not filtered_rows):
            for r in filtered_rows:
                st.session_state[f"bc_pick_{r['_row_key']}"] = True
            st.rerun()
        if act2.button("Bỏ chọn", width="stretch", key="bc_none_btn", disabled=not filtered_rows):
            for r in filtered_rows:
                st.session_state[f"bc_pick_{r['_row_key']}"] = False
            st.rerun()
        if act3.button(f"Xóa đã chọn ({len(checked_deletable)})", width="stretch", key="bc_del_sel_btn", disabled=not checked_deletable):
            open_delete_contacts_dialog(checked_deletable)
        act_info.caption(f"Hiển thị **{len(filtered_rows)}/{len(rows_all)}** liên hệ • Đang chọn gửi: **{len(checked_all)}**")
    else:
        act3, act_info = st.columns([1.4, 4.6], gap="small", vertical_alignment="center")
        if act3.button(f"Xóa đã chọn ({len(checked_deletable)})", width="stretch", key="bc_del_sel_btn", disabled=not checked_deletable):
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
        if pg1.button("Trang trước", disabled=cur_page <= 1, key="bc_pg_prev", width="stretch"):
            st.session_state.bc_dir_page = cur_page - 1
            st.rerun()
        pg2.caption(f"Trang **{cur_page}/{total_pages}** ({len(filtered_rows)} liên hệ)")
        if pg3.button("Trang sau", disabled=cur_page >= total_pages, key="bc_pg_next", width="stretch"):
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
            st.caption("*(Không có liên hệ nào phù hợp — bấm **Thêm email** hoặc **Nhập Excel** để bổ sung)*")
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
                    if st.button("", key=f"bc_edit_{r_key}", help=f"Sửa {r.get('Name')}", disabled=not has_db_id):
                        open_contact_form_dialog(mode="edit", contact=r, existing_emails=existing_mails)
                    if st.button("", key=f"bc_del_{r_key}", help=f"Xóa {r.get('Email')}", disabled=not has_db_id):
                        open_delete_contacts_dialog([r])

    return [r for r in rows_all if st.session_state.get(f"bc_pick_{r.get('_row_key')}", False)]
