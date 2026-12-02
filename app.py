"""
Payslip Automation System - Enterprise Streamlit Application
Thin entrypoint orchestrating session setup, sidebar, hero banner, and workspace tabs.
"""

from pathlib import Path

import streamlit as st

import config.constants as constants

_FAVICON_PATH = str(constants.BUNDLE_DIR / "assets" / "favicon.png")
st.set_page_config(
    page_title="Cổng Phát hành Phiếu lương — Trần Lê",
    page_icon=_FAVICON_PATH if Path(_FAVICON_PATH).is_file() else "📧",
    layout="wide",
    initial_sidebar_state="expanded",
)

from ui.cache import init_temp_cleanup_once  # noqa: E402
from ui.sidebar import render_sidebar  # noqa: E402
from ui.state import init_session_state, valid_logo_path  # noqa: E402
from ui.styles import (  # noqa: E402
    inject_corporate_theme,
    logo_data_uri,
    render_hero_banner,
    smtp_status_badge,
)
from ui.tabs.broadcast_tab import render_broadcast_tab  # noqa: E402
from ui.tabs.dispatch_tab import render_dispatch_tab  # noqa: E402
from ui.tabs.history_tab import render_history_tab  # noqa: E402
from ui.tabs.reports_tab import render_reports_tab  # noqa: E402
from ui.tabs.settings_tab import render_settings_tab  # noqa: E402
from utils import history_store  # noqa: E402

init_temp_cleanup_once()
init_session_state()
inject_corporate_theme()

active_logo_uri = logo_data_uri(valid_logo_path(st.session_state.company_logo_path))
smtp_dot, smtp_pill_html = smtp_status_badge(
    bool(st.session_state.config_loaded),
    str(st.session_state.smtp_state),
)
tls_tag = "SSL/TLS" if st.session_state.smtp_secure else "STARTTLS"
smtp_host_line = (
    f"{st.session_state.smtp_server}:{st.session_state.smtp_port} ({tls_tag})"
    if st.session_state.get("smtp_server") else "Chưa cấu hình máy chủ"
)
smtp_user_line = str(st.session_state.smtp_from or st.session_state.smtp_email or "Chưa nạp tài khoản gửi")
if not st.session_state.get("_default_contacts_seeded"):
    history_store.seed_default_contacts()
    st.session_state._default_contacts_seeded = True
db_stats = history_store.get_db_stats()

render_sidebar(
    active_logo_uri=active_logo_uri,
    smtp_dot=smtp_dot,
    smtp_user_line=smtp_user_line,
    smtp_host_line=smtp_host_line,
    tls_tag=tls_tag,
    db_stats=db_stats,
)

render_hero_banner(
    st.session_state.company_name or constants.DEFAULT_COMPANY_NAME,
    st.session_state.company_address or constants.DEFAULT_COMPANY_ADDRESS,
    active_logo_uri,
    smtp_pill_html,
)

with st.container(key="tl_main_tabs"):
    tab_dispatch, tab_broadcast, tab_reports, tab_history, tab_settings = st.tabs([
        "Phát hành Phiếu lương",
        "Gửi Mail Thông báo",
        "Xem PDF & Báo cáo BGĐ",
        "Nhật ký & Tra cứu Mật khẩu",
        "Cấu hình Hệ thống",
    ])

with tab_dispatch:
    payroll_ctx = render_dispatch_tab()

with tab_broadcast:
    render_broadcast_tab(payroll_ctx)

with tab_reports:
    render_reports_tab(payroll_ctx)

with tab_history:
    render_history_tab(db_stats)

with tab_settings:
    render_settings_tab(active_logo_uri)
