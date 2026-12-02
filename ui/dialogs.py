"""Modal dialogs for folder selection and bulk email dispatch confirmation."""

import re
import sqlite3
from pathlib import Path

import streamlit as st

from config.constants import APP_DIR
from ui.icons import sec_heading
from utils.excel_handler import load_contact_roster
from utils.history_store import (
    delete_company_contacts,
    log_activity,
    update_company_contacts,
    upsert_company_contacts,
)
from utils.validators import validate_email


def _set_browse_dir(target_path: str) -> None:
    st.session_state.browse_dir = str(Path(target_path))


@st.dialog("Chọn vị trí lưu file PDF", width="large")
def open_folder_picker_dialog() -> None:
    """In-browser folder explorer modal (works even when Streamlit runs headless/daemon)."""
    default_dir = APP_DIR / "payslips"
    default_dir.mkdir(parents=True, exist_ok=True)

    cur = Path(st.session_state.get("browse_dir") or st.session_state.get("output_directory") or default_dir)
    while not cur.exists() and cur.parent != cur:
        cur = cur.parent
    if not cur.exists() or not cur.is_dir():
        cur = default_dir
    st.session_state.browse_dir = str(cur)

    shortcuts = [("Mặc định", default_dir)]
    for label, name in [("Desktop", "Desktop"), ("Downloads", "Downloads"), ("Documents", "Documents")]:
        cand = Path.home() / name
        if cand.is_dir():
            shortcuts.append((label, cand))
    for drv in "CDEFGHIJ":
        drv_path = Path(f"{drv}:\\")
        if drv_path.exists():
            shortcuts.append((f"{drv}:\\", drv_path))

    sc_cols = st.columns(min(len(shortcuts), 8))
    for i, (label, target) in enumerate(shortcuts[:8]):
        with sc_cols[i]:
            st.button(label, key=f"sc_{i}", width="stretch", on_click=_set_browse_dir, args=(str(target),))

    path_col, up_col = st.columns([5, 1])
    with path_col:
        st.info(f"**Đang mở:** `{cur}`")
    with up_col:
        has_parent = cur.parent != cur
        st.button(
            "Lên cấp trên",
            key="dlg_up_dir",
            width="stretch",
            disabled=not has_parent,
            on_click=_set_browse_dir,
            args=(str(cur.parent),),
        )

    subdirs = []
    try:
        for item in cur.iterdir():
            if item.is_dir() and not item.name.startswith((".", "$")) and item.name.lower() != "system volume information":
                subdirs.append(item)
        subdirs.sort(key=lambda p: p.name.lower())
    except PermissionError:
        st.warning("Không có quyền truy cập thư mục này. Vui lòng chọn ổ đĩa hoặc thư mục khác.")

    with st.container(height=240, border=True):
        if not subdirs:
            st.caption("*(Thư mục này chưa có thư mục con)*")
        else:
            grid = st.columns(2)
            for idx, sub in enumerate(subdirs):
                with grid[idx % 2]:
                    st.button(
                        sub.name,
                        key=f"sub_{idx}_{sub.name}",
                        width="stretch",
                        on_click=_set_browse_dir,
                        args=(str(sub),),
                    )

    new_col, create_col = st.columns([4, 1])
    with new_col:
        new_folder = st.text_input(
            "Tạo thư mục mới tại đây",
            placeholder="Nhập tên thư mục mới (ví dụ: Luong_T10_2026)...",
            label_visibility="collapsed",
            key="new_subfolder_name",
        )
    with create_col:
        if st.button("Tạo mới", width="stretch", key="dlg_create_dir"):
            safe_name = re.sub(r'[\\/:*?"<>|]+', "_", (new_folder or "").strip()).strip("._ ")
            if safe_name:
                created = cur / safe_name
                created.mkdir(parents=True, exist_ok=True)
                st.session_state.browse_dir = str(created)
                st.session_state.output_directory = str(created)
                st.rerun()

    if st.button("Chọn thư mục đang mở này", type="primary", width="stretch", key="dlg_pick_dir"):
        st.session_state.output_directory = str(cur)
        st.rerun()


@st.dialog("Xác nhận Phát hành Phiếu lương qua Email", width="large")
def open_confirm_send_dialog(
    *,
    recipient_count: int,
    payroll_period: str,
    total_net_pay: float,
    smtp_from: str,
    use_random_password: bool,
    warning_count: int,
    custom_note: str,
) -> None:
    """Safety confirmation dialog before sending live payslip emails."""
    st.markdown(
        f"Bạn sắp phát hành email phiếu lương chính thức cho **{recipient_count} nhân sự** "
        f"thuộc kỳ **{payroll_period}**."
    )

    c1, c2 = st.columns(2)
    c1.metric("Số email sẽ gửi đi", f"{recipient_count} người")
    c2.metric("Tổng Thực lĩnh nhóm gửi", f"{total_net_pay:,.0f} VNĐ")

    pwd_status = "Có (mật khẩu ngẫu nhiên 6 ký tự riêng từng người)" if use_random_password else "Không đặt mật khẩu PDF"
    st.info(
        f"• **Địa chỉ gửi đi (From):** `{smtp_from}`\n"
        f"• **Bảo mật file PDF:** {pwd_status}"
        + (f"\n• **Lời nhắn đính kèm:** {custom_note.strip()}" if custom_note.strip() else "")
    )

    if warning_count > 0:
        st.warning(
            f"Bảng lương hiện có **{warning_count} cảnh báo đối soát** (không chặn gửi). "
            "Hãy chắc chắn bạn đã kiểm tra trước khi phát hành."
        )

    b_cancel, b_ok = st.columns([1, 2])
    with b_cancel:
        if st.button("Hủy bỏ", width="stretch"):
            st.rerun()
    with b_ok:
        if st.button(f"Xác nhận & Gửi ngay ({recipient_count} email)", type="primary", width="stretch", key="dlg_confirm_send"):
            st.session_state.confirmed_live_dispatch = True
            st.rerun()


@st.dialog("Xác nhận Gửi Email Thông báo Hàng loạt", width="large")
def open_confirm_broadcast_dialog(
    *,
    recipient_count: int,
    scope_label: str,
    subject: str,
    header_title: str,
    smtp_from: str,
    attachment_names: list[str],
) -> None:
    """Safety confirmation modal before sending custom bulk announcements."""
    st.markdown(f"Bạn sắp gửi email thông báo tới **{recipient_count} người nhận** ({scope_label}).")
    st.info(
        f"• **Địa chỉ gửi (From):** `{smtp_from}`\n"
        f"• **Header đầu thư:** {header_title}\n"
        f"• **Tiêu đề (Subject):** {subject}\n"
        + (f"• **File đính kèm ({len(attachment_names)}):** {', '.join(attachment_names)}" if attachment_names else "• **File đính kèm:** Không có")
    )
    b_cancel, b_ok = st.columns([1, 2])
    with b_cancel:
        if st.button("Hủy bỏ", width="stretch"):
            st.rerun()
    with b_ok:
        if st.button(f"Xác nhận & Gửi ngay ({recipient_count} email)", type="primary", width="stretch", key="dlg_confirm_bc"):
            st.session_state.confirmed_broadcast_send = True
            st.rerun()


@st.dialog("Thông tin Liên hệ Công ty")
def open_contact_form_dialog(
    *,
    mode: str = "add",
    contact: dict | None = None,
    existing_emails: set[str] | None = None,
) -> None:
    """Shared modal dialog for Adding a new contact or Editing an existing row."""
    cur = contact or {}
    is_edit = (mode == "edit" and cur.get("id") is not None)
    sec_heading(
        "Chỉnh sửa thông tin & Email" if is_edit else "Thêm Email mới vào Danh bạ",
        "customize-edit" if is_edit else "add",
    )

    c1, c2 = st.columns(2)
    with c1:
        emp_no = st.text_input("Mã nhân viên", value=str(cur.get("EmployeeNumber", "")), placeholder="VD: TLEC.39")
        dept = st.text_input("Bộ phận / Văn phòng", value=str(cur.get("Department", "")), placeholder="VD: Phòng Kỹ thuật")
    with c2:
        name = st.text_input("Họ và tên", value=str(cur.get("Name", "")), placeholder="VD: Nguyễn Văn A")
        email = st.text_input("Địa chỉ Email (*)", value=str(cur.get("Email", "")), placeholder="VD: an.nv@tranlecorp.com.vn")

    clean_mail = email.strip().lower()
    orig_mail = str(cur.get("Email", "")).strip().lower()
    b_cancel, b_save = st.columns([1, 2])
    if b_cancel.button("Hủy bỏ", width="stretch"):
        st.rerun()
    if b_save.button(
        "Lưu chỉnh sửa" if is_edit else "Thêm vào Danh bạ",
        type="primary",
        width="stretch",
        key="dlg_save_contact",
    ):
        if not clean_mail or not validate_email(clean_mail):
            st.error("Địa chỉ email không đúng định dạng.")
            return
        known = {m.lower() for m in (existing_emails or set())}
        if clean_mail in known and (not is_edit or clean_mail != orig_mail):
            st.error(f"Email `{clean_mail}` đã tồn tại trong Danh bạ.")
            return

        payload = {
            "id": cur.get("id"),
            "EmployeeNumber": emp_no.strip(),
            "Name": name.strip() or clean_mail.split("@")[0],
            "Department": dept.strip(),
            "Email": clean_mail,
        }
        try:
            if is_edit:
                update_company_contacts([payload])
                log_activity("Cập nhật danh bạ", f"Sửa liên hệ {payload['Name']} ({clean_mail})")
                st.session_state.bc_dir_ok = f"Đã cập nhật thông tin `{clean_mail}`."
            else:
                upsert_company_contacts([payload])
                log_activity("Cập nhật danh bạ", f"Thêm mới {payload['Name']} ({clean_mail})")
                st.session_state.bc_dir_ok = f"Đã thêm `{clean_mail}` vào Danh bạ Công ty."
        except sqlite3.IntegrityError:
            st.error(f"Email `{clean_mail}` đã tồn tại trong Danh bạ.")
            return
        st.session_state.dir_rev = st.session_state.get("dir_rev", 0) + 1
        st.rerun()


@st.dialog("Xác nhận Xóa Email khỏi Danh bạ")
def open_delete_contacts_dialog(contacts: list[dict]) -> None:
    """Confirm deletion of 1 or multiple selected directory contacts."""
    if len(contacts) == 1:
        c = contacts[0]
        st.warning(f"Bạn có chắc muốn xóa **{c.get('Name') or ''}** (`{c.get('Email')}`) khỏi Danh bạ Công ty?")
    else:
        preview = ", ".join(f"`{c.get('Email')}`" for c in contacts[:6])
        more = f" và {len(contacts) - 6} người khác" if len(contacts) > 6 else ""
        st.warning(f"Bạn có chắc muốn xóa **{len(contacts)} email** khỏi Danh bạ Công ty?\n\n{preview}{more}")

    ids = [int(c["id"]) for c in contacts if c.get("id") is not None]
    b_cancel, b_del = st.columns([1, 2])
    if b_cancel.button("Hủy bỏ", width="stretch"):
        st.rerun()
    if b_del.button(f"Xác nhận Xóa ({len(ids)})", type="primary", width="stretch", key="dlg_del_contacts"):
        deleted_n = delete_company_contacts(ids)
        picked_set = st.session_state.get("bc_picked_set")
        for cid in ids:
            st.session_state.pop(f"bc_pick_{cid}", None)
            if isinstance(picked_set, set):
                picked_set.discard(str(cid))
        st.session_state.dir_rev = st.session_state.get("dir_rev", 0) + 1
        log_activity("Cập nhật danh bạ", f"Xóa {deleted_n} email khỏi Danh bạ")
        st.session_state.bc_dir_ok = f"Đã xóa {deleted_n} email khỏi Danh bạ Công ty."
        st.rerun()


@st.dialog("Nhập Danh bạ từ Excel / CSV", width="large")
def open_import_contacts_dialog(tab1_records: list[dict] | None = None) -> None:
    """Modal dialog to append/update company contacts from Excel/CSV or Tab 1."""
    if tab1_records:
        st.info(f"Bảng lương đang mở ở Tab 1 có **{len(tab1_records)} nhân sự**.")
        if st.button(f"Đồng bộ {len(tab1_records)} nhân sự từ Tab 1 vào Danh bạ", width="stretch", key="dlg_sync_tab1"):
            cnt_sync = upsert_company_contacts(tab1_records)
            st.session_state.dir_rev = st.session_state.get("dir_rev", 0) + 1
            log_activity("Cập nhật danh bạ", f"Đồng bộ {cnt_sync} nhân sự từ Bảng lương Tab 1")
            st.session_state.bc_dir_ok = f"Đã đồng bộ {cnt_sync} nhân sự từ Tab 1 vào Danh bạ."
            st.rerun()
        st.divider()

    up_file = st.file_uploader(
        "Chọn file bảng lương hoặc danh sách nhân sự (.xlsx / .csv có cột Email)",
        type=["xlsx", "csv"],
        key=f"dlg_imp_{st.session_state.get('dir_rev', 0)}",
    )
    if up_file is not None:
        try:
            imp_df = load_contact_roster(up_file.getvalue(), up_file.name)
            imp_valid = imp_df[imp_df["Email"].map(validate_email)] if not imp_df.empty else imp_df
            if imp_valid.empty:
                st.warning("File tải lên chưa có cột `Email` hợp lệ.")
            else:
                st.success(f"Tìm thấy **{len(imp_valid)} email** hợp lệ trong `{up_file.name}`.")
                if st.button(f"Lưu {len(imp_valid)} liên hệ vào Danh bạ", type="primary", width="stretch", key="dlg_imp_save"):
                    cnt = upsert_company_contacts(imp_valid.to_dict("records"))
                    st.session_state.dir_rev = st.session_state.get("dir_rev", 0) + 1
                    log_activity("Cập nhật danh bạ", f"Nhập {cnt} email từ {up_file.name}")
                    st.session_state.bc_dir_ok = f"Đã nhập {cnt} email từ `{up_file.name}` vào Danh bạ."
                    st.rerun()
        except Exception as ex:
            st.error(f"Không đọc được file: {ex}")
