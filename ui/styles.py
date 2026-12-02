"""Corporate CSS styling and reusable HTML banners/cards for the Streamlit UI."""

import base64
import html
from pathlib import Path

import pandas as pd
import streamlit as st

from ui.icons import build_uicons_css, fi


@st.cache_data(show_spinner=False)
def logo_data_uri(logo_path: str | None) -> str:
    if not logo_path or not Path(logo_path).is_file():
        return ""
    ext = Path(logo_path).suffix.lower().lstrip(".") or "png"
    mime = "image/jpeg" if ext in ("jpg", "jpeg") else f"image/{ext}"
    b64 = base64.b64encode(Path(logo_path).read_bytes()).decode("ascii")
    return f"data:{mime};base64,{b64}"


def inject_corporate_theme() -> None:
    st.markdown(build_uicons_css(), unsafe_allow_html=True)
    st.markdown(
        """
<style>
    /* Hide Streamlit chrome clutter */
    [data-testid="stToolbarActionButton"],
    [data-testid="stAppDeployButton"],
    .stDeployButton,
    footer {
        display: none !important;
        visibility: hidden !important;
    }

    [data-testid="stHeader"] {
        background: transparent !important;
    }
    [data-testid="stMainBlockContainer"],
    .block-container {
        container-type: inline-size;
        container-name: tl-main;
        width: 100% !important;
        padding-top: 2.5rem !important;
        padding-bottom: 2.5rem !important;
        padding-left: clamp(0.85rem, 3vw, 2.75rem) !important;
        padding-right: clamp(0.85rem, 3vw, 2.75rem) !important;
        max-width: 1340px !important;
    }

    /* Sidebar polish */
    [data-testid="stSidebar"] {
        background: #ffffff !important;
        border-right: 1px solid #e2e8f0 !important;
    }
    [data-testid="stSidebar"] [data-testid="stExpander"] {
        background: #f8fafc !important;
        border: 1px solid #e2e8f0 !important;
        border-radius: 12px !important;
    }

    /* Modern card-like expanders & bordered containers */
    [data-testid="stExpander"] {
        background: #ffffff;
        border: 1px solid #e2e8f0 !important;
        border-radius: 14px !important;
        box-shadow: 0 1px 3px rgba(15, 23, 42, 0.03);
        margin-bottom: 0.65rem;
    }
    [data-testid="stExpander"] summary {
        font-weight: 600 !important;
        color: #0f172a !important;
    }
    [data-testid="stVerticalBlockBorderWrapper"] {
        background: #ffffff;
        border: 1px solid #e2e8f0 !important;
        border-radius: 14px !important;
        box-shadow: 0 2px 8px rgba(15, 23, 42, 0.03);
    }

    /* Top-level navigation tabs (wrap cleanly instead of clipping right tabs) */
    div[data-testid="stTabs"] div[role="tablist"],
    [data-testid="stTabs"] [data-baseweb="tab-list"] {
        display: flex !important;
        flex-wrap: wrap !important;
        height: auto !important;
        overflow: visible !important;
        gap: 6px !important;
        background: #ffffff;
        padding: 6px 8px;
        border-radius: 12px;
        border: 1px solid #e2e8f0;
        margin-bottom: 12px;
    }
    div[data-testid="stTabs"] button[role="tab"],
    [data-testid="stTabs"] [data-baseweb="tab"] {
        flex: 0 0 auto !important;
        height: 35px !important;
        border-radius: 8px;
        padding: 0 13px;
        font-weight: 600;
        font-size: 13.2px;
        white-space: nowrap;
    }
    [data-testid="stTabs"] [data-baseweb="tab-highlight"],
    [data-testid="stTabs"] [data-baseweb="tab-border"] {
        display: none !important;
    }
    [data-testid="stTabs"] [aria-selected="true"] {
        background: #fff7ed !important;
        color: #ea580c !important;
    }

    /* File uploader dropzone */
    [data-testid="stFileUploaderDropzone"] {
        background: linear-gradient(180deg, #fffaf5 0%, #ffffff 100%) !important;
        border: 1.5px dashed #fdba74 !important;
        border-radius: 12px !important;
        padding: 1.05rem 1.25rem !important;
        transition: all 0.2s ease;
    }
    [data-testid="stFileUploaderDropzone"]:hover {
        border-color: #ea580c !important;
        background: #fff7ed !important;
    }

    /* Primary CTA button gradient */
    button[kind="primary"] {
        background: linear-gradient(135deg, #ea580c 0%, #f97316 100%) !important;
        border: none !important;
        border-radius: 10px !important;
        font-weight: 600 !important;
        box-shadow: 0 4px 12px rgba(234, 88, 12, 0.22) !important;
    }
    button[kind="primary"]:hover:not(:disabled) {
        box-shadow: 0 6px 16px rgba(234, 88, 12, 0.32) !important;
        transform: translateY(-1px);
    }

    /* Hero banner */
    .tl-hero {
        background: #ffffff;
        border: 1px solid #e2e8f0;
        border-radius: 18px;
        padding: 20px 26px;
        margin-bottom: 14px;
        box-shadow: 0 8px 24px rgba(15, 23, 42, 0.04);
        display: flex;
        flex-wrap: wrap;
        align-items: center;
        justify-content: space-between;
        gap: 16px 20px;
    }
    .tl-hero-left {
        display: flex;
        align-items: center;
        gap: 18px;
        flex: 1 1 460px;
        min-width: 0;
    }
    .tl-hero-logo {
        height: 50px;
        width: auto;
        object-fit: contain;
        flex-shrink: 0;
    }
    .tl-divider {
        width: 1px;
        height: 46px;
        background: #e2e8f0;
        flex-shrink: 0;
    }
    .tl-eyebrow {
        font-size: 11.5px;
        font-weight: 700;
        letter-spacing: 0.07em;
        text-transform: uppercase;
        color: #ea580c;
        margin-bottom: 2px;
    }
    .tl-title {
        font-size: clamp(17.5px, 2.2cqi, 21px);
        font-weight: 800;
        color: #0f172a;
        margin: 0 0 4px 0;
        line-height: 1.28;
    }
    .tl-sub {
        font-size: 12.6px;
        color: #475569;
        margin: 0 !important;
        line-height: 1.45;
    }
    .tl-sub i.fi {
        color: #1e293b;
        font-size: 14px;
    }
    .tl-badges {
        display: flex;
        flex-direction: column;
        align-items: flex-end;
        gap: 6px;
        flex-shrink: 0;
    }
    .tl-pill {
        display: inline-flex;
        align-items: center;
        gap: 6px;
        padding: 5px 12px;
        border-radius: 999px;
        font-size: 12px;
        font-weight: 600;
        white-space: nowrap;
    }
    .tl-pill-ok {
        background: #ecfdf5;
        color: #047857;
        border: 1px solid #a7f3d0;
    }
    .tl-pill-ready {
        background: #eff6ff;
        color: #1d4ed8;
        border: 1px solid #bfdbfe;
    }
    .tl-pill-warn {
        background: #fff7ed;
        color: #c2410c;
        border: 1px solid #fed7aa;
    }
    .tl-pill-neutral {
        background: #f1f5f9;
        color: #334155;
        border: 1px solid #cbd5e1;
    }

    /* 3-Step workflow strip */
    .tl-steps {
        display: grid;
        grid-template-columns: repeat(3, 1fr);
        gap: 12px;
        margin-bottom: 14px;
    }
    .tl-step {
        background: #ffffff;
        border: 1px solid #e2e8f0;
        border-radius: 12px;
        padding: 10px 15px;
        display: flex;
        align-items: center;
        gap: 10px;
        font-size: 13px;
        color: #64748b;
    }
    .tl-step.active {
        border-color: #fdba74;
        background: #fffaf5;
        color: #0f172a;
        font-weight: 600;
    }
    .tl-step.done {
        border-color: #bbf7d0;
        background: #f0fdf4;
        color: #166534;
        font-weight: 600;
    }
    .tl-step-num {
        width: 24px;
        height: 24px;
        border-radius: 50%;
        display: inline-flex;
        align-items: center;
        justify-content: center;
        font-size: 12px;
        font-weight: 700;
        background: #e2e8f0;
        color: #475569;
        flex-shrink: 0;
    }
    .tl-step.active .tl-step-num {
        background: #ea580c;
        color: #ffffff;
    }
    .tl-step.done .tl-step-num {
        background: #16a34a;
        color: #ffffff;
    }

    /* 4 KPI Summary Cards */
    .tl-kpi-grid {
        display: grid;
        grid-template-columns: repeat(4, 1fr);
        gap: 14px;
        margin: 10px 0 14px 0;
    }
    .tl-kpi {
        background: #ffffff;
        border: 1px solid #e2e8f0;
        border-radius: 14px;
        padding: 14px 17px;
        box-shadow: 0 2px 8px rgba(15, 23, 42, 0.03);
    }
    .tl-kpi.highlight {
        background: linear-gradient(135deg, #fff7ed 0%, #ffffff 100%);
        border-color: #fdba74;
    }
    .tl-kpi-label {
        font-size: 11.5px;
        font-weight: 700;
        text-transform: uppercase;
        letter-spacing: 0.05em;
        color: #64748b;
        margin-bottom: 5px;
        display: flex;
        align-items: center;
        gap: 6px;
    }
    .tl-kpi-label i.fi {
        font-size: 14px;
        color: #ea580c;
    }
    .tl-kpi-val {
        font-size: 18.5px;
        font-weight: 800;
        color: #0f172a;
        line-height: 1.2;
        word-break: break-word;
    }
    .tl-kpi.highlight .tl-kpi-val {
        color: #ea580c;
    }
    .tl-kpi-sub {
        font-size: 12px;
        color: #64748b;
        margin-top: 4px;
    }

    /* Sidebar brand & SMTP status */
    .tl-sb-brand {
        background: linear-gradient(180deg, #fffaf5 0%, #ffffff 100%);
        border: 1px solid #fed7aa;
        border-radius: 14px;
        padding: 15px 14px 12px 14px;
        text-align: center;
        margin-bottom: 12px;
    }
    .tl-sb-brand img {
        max-height: 42px;
        max-width: 100%;
        object-fit: contain;
        margin-bottom: 7px;
    }
    .tl-sb-sub {
        font-size: 11px;
        font-weight: 700;
        letter-spacing: 0.07em;
        text-transform: uppercase;
        color: #9a3412;
    }
    .tl-sb-smtp {
        background: #f8fafc;
        border: 1px solid #e2e8f0;
        border-radius: 12px;
        padding: 10px 12px;
        margin-bottom: 10px;
        font-size: 12px;
        color: #334155;
    }

    /* Toolbar action buttons & checkbox vertical centering */
    [data-testid="stHorizontalBlock"] [data-testid="stCheckbox"] {
        min-height: 38px;
        display: flex;
        align-items: center;
    }
    [data-testid="stHorizontalBlock"] button[kind="secondary"] {
        white-space: nowrap;
    }

    /* Modern SaaS Directory Table (.st-key-tl_dir_table with sticky internal .st-key-tl_dir_head) */
    .st-key-tl_dir_table {
        border-radius: 12px !important;
        padding: 0 14px 6px 14px !important;
        background: #ffffff !important;
        overflow-x: auto !important;
    }
    .st-key-tl_dir_table [data-testid="stElementContainer"]:has(.st-key-tl_dir_head),
    .st-key-tl_dir_table [data-testid="stLayoutWrapper"]:has(.st-key-tl_dir_head),
    .st-key-tl_dir_head {
        position: sticky;
        top: 0;
        z-index: 6;
        background: #f8fafc;
    }
    .st-key-tl_dir_head {
        border-bottom: 1.5px solid #e2e8f0;
        margin: 0 -14px 2px -14px;
        padding: 9px 14px;
        font-size: 12px;
        font-weight: 700;
        color: #475569;
        min-width: 720px;
    }
    .st-key-tl_dir_table [data-testid="stHorizontalBlock"] {
        flex-wrap: nowrap !important;
        min-width: 720px;
    }
    .st-key-tl_dir_head [data-testid="stHorizontalBlock"] {
        min-width: 0 !important;
        border-bottom: none !important;
        padding: 0 !important;
    }
    .st-key-tl_dir_table [data-testid="stColumn"] {
        min-width: 0 !important;
        width: auto !important;
    }
    .st-key-tl_dir_table [data-testid="stHorizontalBlock"] {
        border-bottom: 1px solid #f1f5f9;
        padding: 4px 0;
        transition: background-color 0.12s ease;
    }
    .st-key-tl_dir_table [data-testid="stHorizontalBlock"] [data-testid="stHorizontalBlock"] {
        min-width: 0 !important;
        gap: 6px !important;
        border-bottom: none;
        padding: 0;
    }
    .st-key-tl_dir_table [data-testid="stHorizontalBlock"]:hover {
        background-color: #fffaf5;
    }
    .st-key-tl_dir_head [data-testid="stHorizontalBlock"]:hover {
        background-color: transparent !important;
    }
    .st-key-tl_dir_table [data-testid="stHorizontalBlock"]:last-child {
        border-bottom: none;
    }
    .st-key-tl_dir_table [data-testid="stCheckbox"] {
        min-height: 30px !important;
    }
    .st-key-tl_dir_table button[kind="secondary"] {
        width: 34px !important;
        min-width: 34px !important;
        max-width: 34px !important;
        height: 30px !important;
        min-height: 30px !important;
        padding: 0 !important;
        font-size: 13.5px !important;
        border-color: #e2e8f0 !important;
        display: inline-flex !important;
        align-items: center !important;
        justify-content: center !important;
    }
    .st-key-tl_dir_table button[kind="secondary"]:hover {
        border-color: #ea580c !important;
        background: #fff7ed !important;
    }
    .tl-tbl-code {
        font-family: Consolas, Monaco, monospace;
        font-size: 12px;
        font-weight: 600;
        background: #f1f5f9;
        color: #334155;
        padding: 2px 7px;
        border-radius: 6px;
        display: inline-block;
    }
    .tl-tbl-name {
        font-weight: 600;
        color: #0f172a;
        font-size: 13.3px;
    }
    .tl-tbl-dept {
        font-size: 12px;
        background: #fff7ed;
        color: #9a3412;
        border: 1px solid #fed7aa;
        padding: 2px 8px;
        border-radius: 999px;
        display: inline-block;
        max-width: 100%;
        overflow: hidden;
        text-overflow: ellipsis;
        white-space: nowrap;
    }
    .tl-tbl-mail {
        font-size: 12.8px;
        color: #334155;
        word-break: break-all;
    }

    /* Container-aware responsive breakpoints (tracks actual main area width, even with Sidebar open) */
    @container tl-main (max-width: 960px) {
        .tl-hero {
            padding: 18px 20px;
        }
        .tl-hero-left {
            flex: 1 1 100% !important;
        }
        .tl-badges {
            flex: 0 0 100% !important;
            width: 100% !important;
            flex-direction: row !important;
            flex-wrap: wrap !important;
            align-items: center !important;
            justify-content: flex-start !important;
        }
        .tl-steps {
            grid-template-columns: repeat(auto-fit, minmax(220px, 1fr));
        }
        .tl-kpi-grid {
            grid-template-columns: repeat(2, minmax(0, 1fr));
        }
    }

    @container tl-main (max-width: 840px) {
        /* Wrap multi-column Streamlit rows (3+ cols) below 840px into balanced 2-row groups (keep table rows intact) */
        [data-testid="stHorizontalBlock"]:not(.st-key-tl_dir_table [data-testid="stHorizontalBlock"]):has(> div:nth-child(3)) {
            flex-wrap: wrap !important;
            row-gap: 0.65rem !important;
        }
        [data-testid="stHorizontalBlock"]:not(.st-key-tl_dir_table [data-testid="stHorizontalBlock"]):has(> div:nth-child(3)) > div:nth-child(-n+2) {
            flex: 1 1 250px !important;
            min-width: 210px !important;
        }
        [data-testid="stHorizontalBlock"]:not(.st-key-tl_dir_table [data-testid="stHorizontalBlock"]):has(> div:nth-child(3)) > div:nth-child(n+3) {
            flex: 1 1 115px !important;
            min-width: 105px !important;
        }
    }

    @container tl-main (max-width: 600px) {
        .tl-hero {
            padding: 15px 16px;
            border-radius: 14px;
        }
        .tl-hero-left {
            flex-direction: column;
            align-items: flex-start;
            gap: 10px;
        }
        .tl-hero-logo {
            height: 40px;
        }
        .tl-divider {
            display: none;
        }
        .tl-steps,
        .tl-kpi-grid {
            grid-template-columns: 1fr;
        }
        div[data-testid="stTabs"] button[role="tab"],
        [data-testid="stTabs"] [data-baseweb="tab"] {
            flex: 1 1 calc(50% - 6px) !important;
            justify-content: center;
            font-size: 12.5px;
            padding: 0 8px;
        }
        [data-testid="stHorizontalBlock"]:not(.st-key-tl_dir_table [data-testid="stHorizontalBlock"]) {
            flex-wrap: wrap !important;
            row-gap: 0.5rem !important;
        }
        [data-testid="stHorizontalBlock"]:not(.st-key-tl_dir_table [data-testid="stHorizontalBlock"]) > div {
            flex: 1 1 100% !important;
            min-width: 100% !important;
        }
    }

    /* Fallback for narrow viewports */
    @media (max-width: 640px) {
        [data-testid="stMainBlockContainer"],
        .block-container {
            padding-left: 0.85rem !important;
            padding-right: 0.85rem !important;
        }
    }
</style>
""",
        unsafe_allow_html=True,
    )


def smtp_status_badge(config_loaded: bool, smtp_state: str) -> tuple[str, str]:
    """Return (sidebar_status_html, hero_pill_html) for current SMTP state ('verified' | 'untested' | 'failed')."""
    if not config_loaded:
        return (
            f'<span class="tl-inline-ico" style="color:#c2410c;">{fi("triangle-warning")}<span>Chưa cấu hình SMTP</span></span>',
            f'<span class="tl-pill tl-pill-warn">{fi("triangle-warning")}<span>Chưa nạp cấu hình SMTP</span></span>',
        )
    if smtp_state == "verified":
        return (
            f'<span class="tl-inline-ico" style="color:#047857;">{fi("check-circle")}<span>Đã xác thực SMTP</span></span>',
            f'<span class="tl-pill tl-pill-ok">{fi("check-circle")}<span>SMTP Đã xác thực sẵn sàng</span></span>',
        )
    if smtp_state == "failed":
        return (
            f'<span class="tl-inline-ico" style="color:#dc2626;">{fi("circle-xmark")}<span>Lỗi kết nối SMTP</span></span>',
            f'<span class="tl-pill tl-pill-warn">{fi("circle-xmark")}<span>Xác thực SMTP thất bại</span></span>',
        )
    return (
        f'<span class="tl-inline-ico" style="color:#1d4ed8;">{fi("plug-circle-check")}<span>Đã nạp tài khoản SMTP</span></span>',
        f'<span class="tl-pill tl-pill-ready">{fi("plug-circle-check")}<span>Đã nạp cấu hình SMTP</span></span>',
    )


def render_sidebar_header(active_logo_uri: str, smtp_dot: str, smtp_from: str, smtp_host_line: str) -> None:
    sb_logo_html = f'<img src="{active_logo_uri}" alt="Tran Le Logo">' if active_logo_uri else ""
    st.markdown(
        f"""
        <div class="tl-sb-brand">
            {sb_logo_html}
            <div class="tl-sb-sub">Hệ thống Quản trị Phiếu lương</div>
        </div>
        <div class="tl-sb-smtp">
            <div style="font-weight:700;margin-bottom:3px;">{smtp_dot}</div>
            <div style="font-family:monospace;font-size:11.5px;color:#475569;word-break:break-all;">{html.escape(smtp_from)}</div>
            <div style="font-size:11px;color:#64748b;margin-top:2px;">{html.escape(smtp_host_line)}</div>
        </div>
        """,
        unsafe_allow_html=True,
    )


def render_hero_banner(company_name: str, company_addr: str, active_logo_uri: str, smtp_pill_html: str) -> None:
    hero_logo_html = (
        f'<img src="{active_logo_uri}" class="tl-hero-logo" alt="Logo Công ty"><div class="tl-divider"></div>'
        if active_logo_uri else ""
    )
    st.markdown(
        f"""
        <div class="tl-hero">
            <div class="tl-hero-left">
                {hero_logo_html}
                <div>
                    <div class="tl-eyebrow">{html.escape(company_name)}</div>
                    <div class="tl-title">Hệ thống Tự động Xuất &amp; Phát hành Phiếu lương</div>
                    <p class="tl-sub">
                        <span class="tl-inline-ico">{fi("marker")}<span>{html.escape(company_addr)}</span></span>
                        &nbsp;•&nbsp;
                        <span class="tl-inline-ico">{fi("lock-alt")}<span>Mã hóa PDF 128&#8209;bit</span></span>
                        &nbsp;•&nbsp;
                        <span class="tl-inline-ico">{fi("shield-trust")}<span>Đối soát &amp; Chống gửi trùng kỳ lương</span></span>
                    </p>
                </div>
            </div>
            <div class="tl-badges">
                {smtp_pill_html}
                <span class="tl-pill tl-pill-neutral">{fi("computer")}<span>Chạy nội bộ an toàn (127.0.0.1)</span></span>
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )


def render_workflow_steps(slot, *, has_file: bool, has_results: bool) -> None:
    s1_cls = "done" if has_file else "active"
    s1_num = "✓" if has_file else "1"
    s2_cls = "done" if has_results else ("active" if has_file else "")
    s2_num = "✓" if has_results else "2"
    s3_cls = "done" if has_results else ""
    s3_num = "✓" if has_results else "3"
    slot.markdown(
        f"""
        <div class="tl-steps">
            <div class="tl-step {s1_cls}"><span class="tl-step-num">{s1_num}</span><span>Bước 1: Nạp bảng lương &amp; Chọn Sheet</span></div>
            <div class="tl-step {s2_cls}"><span class="tl-step-num">{s2_num}</span><span>Bước 2: Đối soát &amp; Kiểm duyệt danh sách</span></div>
            <div class="tl-step {s3_cls}"><span class="tl-step-num">{s3_num}</span><span>Bước 3: Gửi thử &amp; Phát hành hàng loạt</span></div>
        </div>
        """,
        unsafe_allow_html=True,
    )


def render_kpi_cards(slot, *, payroll_period: str, working_df: pd.DataFrame, selected_df: pd.DataFrame, dept_cnt: int) -> None:
    emp_ins_sum = float(selected_df["EmployerInsurance"].sum()) if "EmployerInsurance" in selected_df.columns else 0.0
    slot.markdown(
        f"""
        <div class="tl-kpi-grid">
            <div class="tl-kpi">
                <div class="tl-kpi-label">{fi("calendar-days")}<span>Kỳ thanh toán lương</span></div>
                <div class="tl-kpi-val">{html.escape(str(payroll_period))}</div>
                <div class="tl-kpi-sub">Đã tách hợp lệ {len(working_df)} nhân sự</div>
            </div>
            <div class="tl-kpi">
                <div class="tl-kpi-label">{fi("users-alt")}<span>Nhân sự đang chọn gửi</span></div>
                <div class="tl-kpi-val">{len(selected_df)} / {len(working_df)} người</div>
                <div class="tl-kpi-sub">Thuộc {max(1, dept_cnt)} bộ phận / văn phòng</div>
            </div>
            <div class="tl-kpi">
                <div class="tl-kpi-label">{fi("briefcase")}<span>Tổng thu nhập (Nhóm chọn)</span></div>
                <div class="tl-kpi-val">{float(selected_df['GrossIncome'].sum()):,.0f} VNĐ</div>
                <div class="tl-kpi-sub">BH DN 21.5%: {emp_ins_sum:,.0f} VNĐ</div>
            </div>
            <div class="tl-kpi highlight">
                <div class="tl-kpi-label">{fi("wallet")}<span>Thực lĩnh chuyển khoản</span></div>
                <div class="tl-kpi-val">{float(selected_df['NetPay'].sum()):,.0f} VNĐ</div>
                <div class="tl-kpi-sub">Số tiền thực nhận sau BH &amp; Thuế TNCN</div>
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )
