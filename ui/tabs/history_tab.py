"""Tab 4: SQLite audit log, PDF password lookup, and non-destructive resend unlock."""

from __future__ import annotations

from datetime import datetime
import html
from pathlib import Path

import streamlit as st

from ui.cache import (
    cached_activity_types,
    cached_history_periods,
    cached_query_activity_logs,
    cached_query_history,
    db_cache_sig,
)
from ui.icons import fi, sec_heading
from utils import history_store


@st.fragment
def _render_password_lookup_subtab(db_sig: tuple) -> None:
    periods_available = cached_history_periods(db_sig)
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
            "Hiện Mật khẩu PDF & Thực lĩnh",
            value=False,
            key="t4_reveal_tgl",
            help="Mặc định ẩn số tiền và mật khẩu trên màn hình để bảo mật khi làm việc nơi đông người.",
        )

    period_arg = "" if selected_hist_period == "Tất cả kỳ lương" else selected_hist_period
    hist_df = cached_query_history(
        hist_search,
        500,
        period_arg,
        selected_hist_mode,
        "",
        True,
        db_sig,
    )

    if hist_df.empty:
        st.caption("*(Chưa có dữ liệu phiếu lương / mật khẩu PDF nào khớp với bộ lọc hiện tại)*")
        return

    hist_view = hist_df.drop(columns=["id"]).copy()
    hist_view["dispatch_mode"] = hist_view["dispatch_mode"].map(
        lambda m: history_store.DISPATCH_MODE_LABELS.get(m, m)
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
            "Đang hiển thị tối đa 500 bản ghi gần nhất. Hãy chọn **Kỳ lương** hoặc **Hình thức** cụ thể để xem và xuất đầy đủ."
        )

    exp_label = (
        "Xuất Biên bản & Mật khẩu PDF đầy đủ (.csv)"
        if reveal_sensitive else
        "Xuất Biên bản (đã che mật khẩu & số tiền) (.csv)"
    )
    st.download_button(
        exp_label,
        data=lambda df_exp=hist_view: df_exp.to_csv(index=False).encode("utf-8-sig"),
        file_name="nhat_ky_phieu_luong_mat_khau.csv",
        mime="text/csv",
        key="t4_dl_hist_csv",
        on_click=lambda rev=reveal_sensitive: history_store.log_activity(
            "Xuất biên bản",
            f"Xuất biên bản lịch sử phiếu lương CSV ({'hiện mật khẩu' if rev else 'che mật khẩu'})",
        ),
    )

    locked_df = cached_query_history(
        hist_search,
        2000,
        period_arg,
        "live",
        "Đã gửi",
        True,
        db_sig,
    )
    with st.container(key="tl_exp_unlock"):
        with st.expander("Cấp quyền gửi lại bản đính chính (Giữ nguyên lịch sử mật khẩu cũ)", expanded=False):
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
                    f"Gỡ khóa gửi lại cho {len(picked_ids)} nhân sự đã chọn",
                    disabled=not picked_ids,
                    key="t4_btn_unlock",
                ):
                    unlocked_cnt = history_store.unlock_history_records(picked_ids)
                    unlocked_names = ", ".join(
                        f"{r['emp_no']} ({r['name']})"
                        for _, r in locked_df[locked_df["id"].isin(picked_ids)].iterrows()
                    )
                    history_store.log_activity(
                        "Gỡ khóa gửi lại",
                        f"Gỡ khóa chống gửi trùng cho {unlocked_cnt} bản ghi",
                        payroll_period=period_arg,
                        detail=unlocked_names[:300],
                    )
                    st.toast(f"Đã gỡ khóa {unlocked_cnt} bản ghi (mật khẩu cũ vẫn được bảo lưu trong CSDL).")
                    st.rerun()


@st.fragment
def _render_activity_log_subtab(db_sig: tuple) -> None:
    act_types = cached_activity_types(db_sig)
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
    act_df = cached_query_activity_logs(act_search, act_arg, 500, db_sig)
    if act_df.empty:
        st.caption("*(Chưa có nhật ký sử dụng nào khớp với bộ lọc hiện tại)*")
        return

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
        "Xuất Nhật ký Sử dụng (.csv)",
        data=lambda df_exp=act_view: df_exp.to_csv(index=False).encode("utf-8-sig"),
        file_name="nhat_ky_su_dung_he_thong.csv",
        mime="text/csv",
        key="t4_dl_act_csv",
    )


def render_history_tab(db_stats: dict) -> None:
    """Render Tab 4 (SQLite database stats, password lookup, and activity log)."""
    db_sig = db_cache_sig(db_stats)
    with st.container(border=True):
        top_title_col, top_bk_col = st.columns([3.6, 1.4], vertical_alignment="center")
        with top_title_col:
            sec_heading("Cơ sở dữ liệu SQLite — Tra cứu Mật khẩu PDF & Nhật ký Sử dụng", "database")
            st.markdown(
                f'<div style="font-size:12.5px;color:#64748b;margin:-6px 0 8px 0;" class="tl-inline-ico">'
                f'{fi("marker")}<span>File CSDL: <code>{html.escape(str(db_stats["db_path"]))}</code></span></div>',
                unsafe_allow_html=True,
            )
        with top_bk_col:
            has_db_file = Path(db_stats["db_path"]).is_file()
            st.download_button(
                "Sao lưu CSDL (.db)",
                data=history_store.snapshot_db_bytes,
                file_name=f"payslip_history_backup_{datetime.now().strftime('%Y%m%d_%H%M')}.db",
                mime="application/octet-stream",
                width="stretch",
                disabled=not has_db_file,
                key="t4_dl_db",
                on_click=lambda: history_store.log_activity("Sao lưu CSDL", "Tải bản sao lưu file payslip_history.db"),
            )

        m_c1, m_c2, m_c3, m_c4 = st.columns(4)
        m_c1.metric("Tổng phiếu lưu CSDL", f"{db_stats['total_records']:,}")
        m_c2.metric("Đã gửi chính thức", f"{db_stats['live_sent_count']:,}")
        m_c3.metric("Mật khẩu PDF lưu trữ", f"{db_stats['password_count']:,}")
        m_c4.metric("Nhật ký sử dụng", f"{db_stats['activity_count']:,}")

        with st.container(key="tl_hist_tabs"):
            sub_pwd, sub_act = st.tabs([
                "Tra cứu Mật khẩu PDF & Lịch sử Phiếu lương",
                "Nhật ký Hoạt động Phần mềm",
            ])

            with sub_pwd:
                _render_password_lookup_subtab(db_sig)
            with sub_act:
                _render_activity_log_subtab(db_sig)
