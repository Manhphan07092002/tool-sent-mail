"""Fast interactive company contact directory component backed by a single data_editor."""

from __future__ import annotations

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
    """Render high-speed contact directory (single data_editor + toolbar Edit/Delete/Add/Import)."""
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

    if "bc_picked_set" not in st.session_state:
        st.session_state.bc_picked_set = set()
    picked_set: set[str] = set(st.session_state.bc_picked_set)

    filtered_rows: list[dict] = []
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

    filtered_keys = [r["_row_key"] for r in filtered_rows]
    sel_rev = int(st.session_state.get("bc_dir_sel_rev", 0))
    dir_rev = int(st.session_state.get("dir_rev", 0))
    table_key = f"bc_dir_editor_{dir_rev}_{sel_rev}_{'|'.join(sel_depts)}_{kw}_{int(selection_for_send)}"

    if filtered_rows:
        view_df = pd.DataFrame(
            {
                "Chọn": [r["_row_key"] in picked_set for r in filtered_rows],
                "Mã NV": [str(r.get("EmployeeNumber") or "—") for r in filtered_rows],
                "Họ và tên": [str(r.get("Name") or "—") for r in filtered_rows],
                "Bộ phận": [str(r.get("Department") or "—") for r in filtered_rows],
                "Email": [str(r.get("Email") or "") for r in filtered_rows],
            }
        )
        edited_df = st.data_editor(
            view_df,
            width="stretch",
            height=340,
            hide_index=True,
            disabled=["Mã NV", "Họ và tên", "Bộ phận", "Email"],
            column_config={
                "Chọn": st.column_config.CheckboxColumn("Chọn", width="small"),
                "Mã NV": st.column_config.TextColumn("Mã NV", width="small"),
                "Họ và tên": st.column_config.TextColumn("Họ và tên", width="medium"),
                "Bộ phận": st.column_config.TextColumn("Bộ phận", width="medium"),
                "Email": st.column_config.TextColumn("Email", width="large"),
            },
            key=table_key,
        )
        new_flags = edited_df["Chọn"].astype(bool).tolist()
        for r_key, is_checked in zip(filtered_keys, new_flags):
            if is_checked:
                picked_set.add(r_key)
            else:
                picked_set.discard(r_key)
        st.session_state.bc_picked_set = picked_set
    else:
        st.caption("*(Không có liên hệ nào phù hợp — bấm **Thêm email** hoặc **Nhập Excel** để bổ sung)*")

    checked_all = [r for r in rows_all if r["_row_key"] in picked_set]
    checked_deletable = [r for r in checked_all if pd.notna(r.get("id")) and r.get("id") is not None]

    if selection_for_send:
        act1, act2, act3, act4, act_info = st.columns([0.95, 0.95, 0.9, 1.25, 2.2], gap="small", vertical_alignment="center")
        if act1.button("Chọn hết", width="stretch", key="bc_all_btn", disabled=not filtered_rows):
            picked_set.update(filtered_keys)
            st.session_state.bc_picked_set = picked_set
            st.session_state.bc_dir_sel_rev = sel_rev + 1
            st.rerun(scope="fragment")
        if act2.button("Bỏ chọn", width="stretch", key="bc_none_btn", disabled=not filtered_rows):
            picked_set.difference_update(filtered_keys)
            st.session_state.bc_picked_set = picked_set
            st.session_state.bc_dir_sel_rev = sel_rev + 1
            st.rerun(scope="fragment")
        if act3.button("Sửa (1)", width="stretch", key="bc_edit_sel_btn", disabled=len(checked_deletable) != 1):
            open_contact_form_dialog(mode="edit", contact=checked_deletable[0], existing_emails=existing_mails)
        if act4.button(f"Xóa ({len(checked_deletable)})", width="stretch", key="bc_del_sel_btn", disabled=not checked_deletable):
            open_delete_contacts_dialog(checked_deletable)
        act_info.caption(f"Hiển thị **{len(filtered_rows)}/{len(rows_all)}** liên hệ • Đang chọn gửi: **{len(checked_all)}**")
    else:
        act3, act4, act_info = st.columns([0.95, 1.3, 3.75], gap="small", vertical_alignment="center")
        if act3.button("Sửa (1)", width="stretch", key="bc_edit_sel_btn", disabled=len(checked_deletable) != 1):
            open_contact_form_dialog(mode="edit", contact=checked_deletable[0], existing_emails=existing_mails)
        if act4.button(f"Xóa đã chọn ({len(checked_deletable)})", width="stretch", key="bc_del_sel_btn", disabled=not checked_deletable):
            open_delete_contacts_dialog(checked_deletable)
        act_info.caption(
            f"Hiển thị **{len(filtered_rows)}/{len(rows_all)}** liên hệ • "
            f"Chế độ Toàn công ty luôn gửi tất cả **{len(rows_all)}** người (tích `Chọn` để Sửa hoặc Xóa)"
        )

    return checked_all
