"""Tab 3: Live PDF preview and Executive Summary reports (PDF + Excel)."""

from __future__ import annotations

import re

import pandas as pd
import streamlit as st

from ui.cache import (
    cached_employee_pdf,
    cached_selected_zip,
    cached_summary_excel,
    cached_summary_pdf,
)
from ui.icons import sec_heading
from ui.state import PayrollContext, build_company_config, valid_logo_path
from utils import history_store


def _current_selected_df(fallback_df: pd.DataFrame) -> pd.DataFrame:
    df_full = st.session_state.get("df")
    state_df = st.session_state.get("editor_state_df")
    if df_full is not None and state_df is not None and len(df_full) == len(state_df):
        return df_full[state_df["Send"].astype(bool)]
    return fallback_df


@st.fragment
def _render_reports_workspace(
    working_df: pd.DataFrame,
    selected_df: pd.DataFrame,
    payroll_period: str,
    sheet_meta: dict,
) -> None:
    from utils.pdf_generator import _summarize_departments, has_unicode_pdf_font

    if not has_unicode_pdf_font():
        st.warning(
            "Hệ thống chưa tìm thấy font Unicode tiếng Việt (Arial / DejaVuSans). "
            "Hãy chép `DejaVuSans.ttf` vào thư mục `assets/` để tránh lỗi dấu trên PDF."
        )

    df_live = st.session_state.get("df")
    if df_live is not None and len(df_live) == len(working_df):
        working_df = df_live
    selected_df = _current_selected_df(selected_df)
    preview_cfg = build_company_config(sheet_meta)
    logo_valid = valid_logo_path(st.session_state.company_logo_path)

    with st.container(border=True):
        sec_heading("Xem & Tải Mặt phiếu lương nhân viên", "file-pdf")
        p_c1, p_c2, p_c3 = st.columns([3.5, 1.3, 1.5], vertical_alignment="bottom")
        with p_c1:
            prev_idx = st.selectbox(
                "Chọn nhân sự",
                options=list(range(len(working_df))),
                format_func=lambda i: f"{working_df.iloc[i].get('STT') or i + 1}. {working_df.iloc[i]['EmployeeNumber']} — {working_df.iloc[i]['Name']} ({working_df.iloc[i].get('Department') or 'Khối chung'})",
                key="live_preview_emp_idx",
            )
        prev_row_dict = working_df.iloc[prev_idx].to_dict()
        prev_emp_label = f"{prev_row_dict['EmployeeNumber']} — {prev_row_dict['Name']}"
        safe_emp_code = re.sub(r"[^0-9A-Za-z_-]+", "_", str(prev_row_dict.get("EmployeeNumber") or "NV"))
        with p_c2:
            st.download_button(
                "Tải phiếu này (.pdf)",
                data=lambda r=prev_row_dict, lg=logo_valid, cfg=preview_cfg: cached_employee_pdf(r, lg, cfg)[0],
                file_name=f"PhieuLuong_{safe_emp_code}.pdf",
                mime="application/pdf",
                width="stretch",
                key="t3_dl_emp_pdf",
                on_click=lambda lbl=prev_emp_label, per=payroll_period, fn=f"PhieuLuong_{safe_emp_code}.pdf": history_store.log_activity(
                    "Tải PDF trực tiếp",
                    f"Tải phiếu lương PDF cá nhân ({lbl})",
                    payroll_period=per,
                    detail=f"{fn} (bản xem trước không khóa)",
                ),
            )
        with p_c3:
            zip_records = selected_df.to_dict("records")
            zip_fname = f"PhieuLuong_{re.sub(r'[^0-9A-Za-z_-]+', '_', payroll_period)}.zip"
            st.download_button(
                f"Tải ZIP ({len(zip_records)} người)",
                data=lambda recs=zip_records, lg=logo_valid, cfg=preview_cfg: cached_selected_zip(recs, lg, cfg),
                file_name=zip_fname,
                mime="application/zip",
                width="stretch",
                disabled=selected_df.empty,
                key="t3_dl_emp_zip",
                on_click=lambda cnt=len(zip_records), per=payroll_period, fn=zip_fname: history_store.log_activity(
                    "Tải PDF trực tiếp",
                    f"Tải gói ZIP {cnt} phiếu lương",
                    payroll_period=per,
                    detail=f"{fn} (bản xem trước không khóa)",
                ),
            )

        if st.toggle("Hiển thị khung xem trực tiếp mặt phiếu PDF ngay trên trang", value=False, key="toggle_emp_pdf"):
            prev_bytes, _ = cached_employee_pdf(prev_row_dict, logo_valid, preview_cfg)
            st.pdf(prev_bytes, height=540)

    with st.container(border=True):
        sec_heading(f"Báo cáo Tổng hợp Quỹ lương theo Phòng ban — {payroll_period} (Trình ký BGĐ)", "chart-histogram")
        summary_rows, tot_gross, tot_emp_ins, _ = _summarize_departments(working_df)
        sum_table = pd.DataFrame(
            [
                {
                    "STT": r[0],
                    "Bộ phận / Văn phòng": r[1],
                    "Nhân sự": r[2],
                    "Lương chính": f"{r[3]:,.0f}",
                    "Tăng ca & KPI": f"{r[4]:,.0f}",
                    "Tổng thu nhập": f"{r[5]:,.0f}",
                    "BH DN (21.5%)": f"{r[6]:,.0f}",
                    "BH NLĐ (10.5%)": f"{r[7]:,.0f}",
                    "Thuế TNCN": f"{r[8]:,.0f}",
                    "Thực lĩnh CK": f"{r[9]:,.0f}",
                }
                for r in summary_rows
            ]
        )
        st.dataframe(sum_table, width="stretch", hide_index=True)
        st.caption(
            f"**Tổng chi phí lương & bảo hiểm doanh nghiệp (Tổng thu nhập + BH DN 21.5%):** "
            f"`{(tot_gross + tot_emp_ins):,.0f} VNĐ`"
        )

        safe_period = re.sub(r"[^0-9A-Za-z_-]+", "_", payroll_period)
        sum_pdf_name = f"TongHopQuyLuong_{safe_period}.pdf"
        sum_xlsx_name = f"TongHopQuyLuong_{safe_period}.xlsx"
        ex_c1, ex_c2 = st.columns(2)
        with ex_c1:
            st.download_button(
                "Tải PDF Báo cáo Tổng hợp (Trình ký BGĐ)",
                data=lambda df_w=working_df, per=payroll_period, lg=logo_valid, cfg=preview_cfg: cached_summary_pdf(df_w, per, lg, cfg)[0],
                file_name=sum_pdf_name,
                mime="application/pdf",
                type="primary",
                width="stretch",
                key="t3_dl_sum_pdf",
                on_click=lambda cnt=len(working_df), per=payroll_period, fn=sum_pdf_name: history_store.log_activity(
                    "Xuất báo cáo BGĐ",
                    f"Tải PDF Báo cáo Tổng hợp Quỹ lương ({cnt} nhân sự)",
                    payroll_period=per,
                    detail=fn,
                ),
            )
        with ex_c2:
            st.download_button(
                "Tải Excel Tổng hợp Quỹ lương (.xlsx)",
                data=lambda df_w=working_df, per=payroll_period, cfg=preview_cfg: cached_summary_excel(df_w, per, cfg)[0],
                file_name=sum_xlsx_name,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                width="stretch",
                key="t3_dl_sum_xlsx",
                on_click=lambda cnt=len(working_df), per=payroll_period, fn=sum_xlsx_name: history_store.log_activity(
                    "Xuất báo cáo BGĐ",
                    f"Tải Excel Tổng hợp Quỹ lương ({cnt} nhân sự)",
                    payroll_period=per,
                    detail=fn,
                ),
            )

        if st.toggle("Xem trực tiếp bản in PDF Báo cáo Tổng hợp", value=False, key="toggle_sum_pdf"):
            sum_pdf_bytes, _ = cached_summary_pdf(working_df, payroll_period, logo_valid, preview_cfg)
            st.pdf(sum_pdf_bytes, height=540)


def render_reports_tab(ctx: PayrollContext) -> None:
    """Render Tab 3 (Employee PDF preview, ZIP export, and Executive Summary PDF/Excel)."""
    if not ctx.loaded_valid:
        st.info(
            "Vui lòng tải file bảng lương hợp lệ tại tab **Phát hành Phiếu lương** "
            "để xem trước PDF và xuất báo cáo tổng hợp trình Ban Giám Đốc."
        )
        return

    _render_reports_workspace(
        ctx.working_df,
        ctx.selected_df,
        ctx.payroll_period,
        ctx.sheet_meta,
    )
