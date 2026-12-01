"""
Payslip Automation System - Streamlit Application
Generate and email payslips automatically from Excel data
"""

import streamlit as st
import pandas as pd
import tempfile
import shutil
import zipfile
import io
import json
import re
import atexit
from pathlib import Path
from datetime import datetime

from utils.pdf_generator import create_payslip_pdf, generate_pdf_password
from utils.email_sender import EmailSender
from utils.validators import validate_email, validate_excel_data, test_smtp_connection, find_payroll_warnings
from utils.excel_handler import load_excel_file
from config.constants import (
    REQUIRED_COLUMNS, SMTP_SERVER, SMTP_PORT, SMTP_SECURE,
    SMTP_USER, SMTP_PASSWORD, SMTP_FROM_ADDRESS,
    DEFAULT_COMPANY_NAME, DEFAULT_COMPANY_ADDRESS, DEFAULT_FOOTER_TEXT,
    DEFAULT_DOCUMENT_ID, DEFAULT_EFFECTIVITY_DATE,
    DEFAULT_LOGO_PATH
)

# ---------- TEMP FILE CLEANUP ----------

def cleanup_old_temp_dirs():
    """Clean up old temporary directories created by this app"""
    try:
        temp_base = Path(tempfile.gettempdir())
        current_time = datetime.now()

        # Find all temp directories older than 24 hours
        for temp_dir in temp_base.glob("tmp*"):
            if temp_dir.is_dir():
                try:
                    # Check if directory is older than 24 hours
                    dir_mtime = datetime.fromtimestamp(temp_dir.stat().st_mtime)
                    age_hours = (current_time - dir_mtime).total_seconds() / 3600

                    # If older than 24 hours and contains payslip PDFs, clean it up
                    if age_hours > 24:
                        pdf_files = list(temp_dir.glob("PhieuLuong_*.pdf")) + list(temp_dir.glob("payslip_*.pdf"))
                        if pdf_files:  # Only delete if it looks like our temp dir
                            shutil.rmtree(temp_dir, ignore_errors=True)
                except (OSError, PermissionError):
                    # Skip directories we can't access
                    pass
    except Exception:
        # Don't fail app startup if cleanup fails
        pass

_ACTIVE_TEMP_DIRS: set[str] = set()


def _make_temp_dir() -> str:
    path = tempfile.mkdtemp()
    _ACTIVE_TEMP_DIRS.add(path)
    return path


def cleanup_temp_dir(temp_dir_path):
    """Safely cleanup a temporary directory"""
    if temp_dir_path:
        _ACTIVE_TEMP_DIRS.discard(str(temp_dir_path))
        if Path(temp_dir_path).exists():
            try:
                if str(Path(temp_dir_path).parent) == tempfile.gettempdir():
                    shutil.rmtree(temp_dir_path, ignore_errors=True)
            except Exception:
                pass


def _set_browse_dir(target_path: str) -> None:
    st.session_state.browse_dir = str(Path(target_path))


def _add_test_row(total_employees: int) -> None:
    nid = st.session_state.get("test_row_next_id", 1)
    st.session_state.test_row_next_id = nid + 1
    next_emp = min(len(st.session_state.test_send_rows), max(0, total_employees - 1))
    st.session_state[f"test_emp_{nid}"] = next_emp
    st.session_state.test_send_rows.append({"id": nid})


def _remove_test_row(rid: int) -> None:
    if len(st.session_state.test_send_rows) > 1:
        st.session_state.test_send_rows = [r for r in st.session_state.test_send_rows if r["id"] != rid]
        st.session_state.pop(f"test_emp_{rid}", None)
        st.session_state.pop(f"test_mail_{rid}", None)


@st.dialog("📂 Chọn vị trí lưu file PDF", width="large")
def open_folder_picker_dialog():
    """In-browser folder explorer modal (works even when Streamlit runs headless/daemon)."""
    default_dir = Path.cwd() / "payslips"
    default_dir.mkdir(parents=True, exist_ok=True)

    cur = Path(st.session_state.get("browse_dir") or st.session_state.get("output_directory") or default_dir)
    while not cur.exists() and cur.parent != cur:
        cur = cur.parent
    if not cur.exists() or not cur.is_dir():
        cur = default_dir
    st.session_state.browse_dir = str(cur)

    # Quick shortcuts + mounted drives
    shortcuts = [("🏠 Mặc định", default_dir)]
    for label, name in [("🖥️ Desktop", "Desktop"), ("📥 Downloads", "Downloads"), ("📄 Documents", "Documents")]:
        cand = Path.home() / name
        if cand.is_dir():
            shortcuts.append((label, cand))
    for drv in "CDEFGHIJ":
        drv_path = Path(f"{drv}:\\")
        if drv_path.exists():
            shortcuts.append((f"💾 {drv}:\\", drv_path))

    sc_cols = st.columns(min(len(shortcuts), 8))
    for i, (label, target) in enumerate(shortcuts[:8]):
        with sc_cols[i]:
            st.button(label, key=f"sc_{i}", width="stretch", on_click=_set_browse_dir, args=(str(target),))

    # Current path bar + Up button
    path_col, up_col = st.columns([5, 1])
    with path_col:
        st.info(f"📍 **Đang mở:** `{cur}`")
    with up_col:
        has_parent = cur.parent != cur
        st.button(
            "⬆️ Lên cấp trên",
            key="btn_up_dir",
            width="stretch",
            disabled=not has_parent,
            on_click=_set_browse_dir,
            args=(str(cur.parent),),
        )

    # Subfolder grid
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
                        f"📁 {sub.name}",
                        key=f"sub_{idx}_{sub.name}",
                        width="stretch",
                        on_click=_set_browse_dir,
                        args=(str(sub),),
                    )

    # Optional: create new subfolder right inside current folder
    new_col, create_col = st.columns([4, 1])
    with new_col:
        new_folder = st.text_input(
            "Tạo thư mục mới tại đây",
            placeholder="Nhập tên thư mục mới (ví dụ: Luong_T10_2026)...",
            label_visibility="collapsed",
            key="new_subfolder_name",
        )
    with create_col:
        if st.button("➕ Tạo mới", width="stretch"):
            safe_name = re.sub(r'[\\/:*?"<>|]+', "_", (new_folder or "").strip()).strip("._ ")
            if safe_name:
                created = cur / safe_name
                created.mkdir(parents=True, exist_ok=True)
                st.session_state.browse_dir = str(created)
                st.session_state.output_directory = str(created)
                st.rerun()

    if st.button("✅ Chọn thư mục đang mở này", type="primary", width="stretch"):
        st.session_state.output_directory = str(cur)
        st.rerun()

# Cleanup old temp directories on app startup
cleanup_old_temp_dirs()

# Register cleanup on exit
@atexit.register
def cleanup_on_exit():
    """Cleanup all temp directories created during this process"""
    for td in list(_ACTIVE_TEMP_DIRS):
        cleanup_temp_dir(td)

# ---------- PAGE CONFIGURATION ----------

st.set_page_config(
    page_title="Tự động Gửi Phiếu lương",
    page_icon="📧",
    layout="wide",
    initial_sidebar_state="expanded"
)

# ---------- HIDE STREAMLIT BRANDING ----------

st.markdown("""
<style>
    /* Hide Fork button and GitHub icon */
    [data-testid="stToolbarActionButton"] {
        display: none !important;
    }

    /* Hide footer */
    footer {
        visibility: hidden !important;
    }
</style>
""", unsafe_allow_html=True)

# ---------- COMPANY CONFIG HELPERS ----------

def parse_company_config_bytes(raw_bytes: bytes):
    """Parse company & SMTP configuration from raw JSON bytes."""
    try:
        try:
            text = raw_bytes.decode("utf-8-sig")
        except UnicodeDecodeError:
            text = raw_bytes.decode("utf-16")
        config_data = json.loads(text)

        smtp_config = config_data.get('smtp', {})
        smtp_user = str(smtp_config.get('user') or smtp_config.get('email') or SMTP_USER).strip()
        smtp_password = str(smtp_config.get('password') or SMTP_PASSWORD)
        if not smtp_user or not smtp_password:
            return False, None, "Cấu hình SMTP chưa đầy đủ. Cần có tài khoản (user/email) và mật khẩu."

        smtp_server = str(smtp_config.get('host') or smtp_config.get('server') or SMTP_SERVER).strip()
        try:
            smtp_port = int(smtp_config.get('port') or SMTP_PORT)
        except (TypeError, ValueError):
            return False, None, "Cổng SMTP không hợp lệ. Giá trị phải là số từ 1 đến 65535."
        if not (1 <= smtp_port <= 65535):
            return False, None, "Cổng SMTP không hợp lệ. Giá trị phải từ 1 đến 65535."

        raw_secure = smtp_config.get('secure')
        if raw_secure is None:
            smtp_secure = (smtp_port == 465)
        elif isinstance(raw_secure, bool):
            smtp_secure = raw_secure
        else:
            smtp_secure = str(raw_secure).strip().lower() in ("1", "true", "yes", "on")

        smtp_from = str(smtp_config.get('from_address') or SMTP_FROM_ADDRESS or smtp_user).strip()

        valid_config = {
            'company_name': config_data.get('company_name', DEFAULT_COMPANY_NAME),
            'company_address': config_data.get('company_address', DEFAULT_COMPANY_ADDRESS),
            'footer_text': config_data.get('footer_text', DEFAULT_FOOTER_TEXT),
            'document_id': config_data.get('document_id', DEFAULT_DOCUMENT_ID),
            'effectivity_date': config_data.get('effectivity_date', DEFAULT_EFFECTIVITY_DATE),
            'smtp_email': smtp_user,
            'smtp_password': smtp_password,
            'smtp_server': smtp_server,
            'smtp_port': smtp_port,
            'smtp_secure': smtp_secure,
            'smtp_from': smtp_from,
        }

        return True, valid_config, "Đã tải cấu hình thành công!"

    except json.JSONDecodeError:
        return False, None, "File JSON không hợp lệ. Vui lòng kiểm tra lại định dạng."
    except UnicodeDecodeError:
        return False, None, "Không đọc được bảng mã file. Vui lòng lưu lại file theo chuẩn UTF-8."
    except Exception as e:
        return False, None, f"Lỗi khi đọc cấu hình: {str(e)}"


def load_company_config(uploaded_file):
    """Load company configuration from uploaded JSON file"""
    return parse_company_config_bytes(uploaded_file.read())


@st.cache_data(show_spinner=False)
def _cached_load_payroll(raw_bytes: bytes, file_name: str):
    buf = io.BytesIO(raw_bytes)
    buf.name = file_name
    df = load_excel_file(buf)
    meta = dict(df.attrs.get("payroll_meta", {})) if hasattr(df, "attrs") else {}
    return df, meta


def _build_company_config(sheet_meta: dict) -> dict:
    return {
        'company_name': st.session_state.company_name or sheet_meta.get('company_name', ''),
        'company_address': st.session_state.company_address or sheet_meta.get('company_address', ''),
        'footer_text': st.session_state.footer_text,
        'document_id': st.session_state.document_id,
        'effectivity_date': st.session_state.effectivity_date,
    }


def _build_email_sender(comp_name: str) -> EmailSender:
    return EmailSender(
        st.session_state.smtp_email,
        st.session_state.smtp_password,
        st.session_state.smtp_server,
        st.session_state.smtp_port,
        st.session_state.smtp_secure,
        st.session_state.smtp_from,
        sender_name=f"Phòng HCNS - {comp_name}" if comp_name else "Phòng HCNS",
    )


def _build_zip_bytes(results_df: pd.DataFrame) -> bytes:
    existing = [
        r['PDF'] for _, r in results_df.iterrows()
        if r.get('PDF') and Path(r['PDF']).exists()
    ]
    if not existing:
        return b""
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, 'w', zipfile.ZIP_DEFLATED) as zf:
        for pdf_file in existing:
            zf.write(pdf_file, arcname=Path(pdf_file).name)
    return buf.getvalue()

# ---------- SESSION STATE INITIALIZATION ----------

def init_session_state():
    """Initialize session state variables (auto-loading .env / local company_config.json if present)"""
    defaults = {
        'df': None,
        'smtp_email': SMTP_USER,
        'smtp_password': SMTP_PASSWORD,
        'smtp_server': SMTP_SERVER,
        'smtp_port': SMTP_PORT,
        'smtp_secure': SMTP_SECURE,
        'smtp_from': SMTP_FROM_ADDRESS or SMTP_USER,
        'smtp_validated': False,
        'temp_dir': None,
        'processing_results': None,
        'results_zip_bytes': b"",
        'company_name': DEFAULT_COMPANY_NAME,
        'company_address': DEFAULT_COMPANY_ADDRESS,
        'footer_text': DEFAULT_FOOTER_TEXT,
        'document_id': DEFAULT_DOCUMENT_ID,
        'effectivity_date': DEFAULT_EFFECTIVITY_DATE,
        'company_logo_path': DEFAULT_LOGO_PATH,
        'config_loaded': False,
        'output_directory': str((Path.cwd() / "payslips").resolve()),
        'auto_bootstrapped': False,
        'test_send_rows': [{'id': 0}],
        'test_row_next_id': 1,
    }
    for k, v in defaults.items():
        if k not in st.session_state:
            st.session_state[k] = v

    if not st.session_state.auto_bootstrapped:
        st.session_state.auto_bootstrapped = True
        local_cfg = Path("company_config.json")
        if local_cfg.exists():
            ok, cfg, _ = parse_company_config_bytes(local_cfg.read_bytes())
            if ok:
                for k, v in cfg.items():
                    st.session_state[k] = v
                # Prefer .env overrides when set
                if SMTP_USER and SMTP_PASSWORD:
                    st.session_state.smtp_email = SMTP_USER
                    st.session_state.smtp_password = SMTP_PASSWORD
                    st.session_state.smtp_server = SMTP_SERVER
                    st.session_state.smtp_port = SMTP_PORT
                    st.session_state.smtp_secure = SMTP_SECURE
                    st.session_state.smtp_from = SMTP_FROM_ADDRESS or SMTP_USER

        if st.session_state.smtp_email and st.session_state.smtp_password:
            st.session_state.config_loaded = True
            smtp_ok, _ = test_smtp_connection(
                st.session_state.smtp_email,
                st.session_state.smtp_password,
                st.session_state.smtp_server,
                st.session_state.smtp_port,
                st.session_state.smtp_secure,
                st.session_state.smtp_from,
            )
            st.session_state.smtp_validated = smtp_ok

init_session_state()

# ---------- SIDEBAR ----------

with st.sidebar:
    st.title("Tự động Phiếu lương")

    # Templates Section
    with st.expander("📥 Tải file mẫu", expanded=False):
        # Company config template
        st.markdown("**Mẫu cấu hình công ty**")
        config_template_path = "templates/company_config.json"
        if Path(config_template_path).exists():
            with open(config_template_path, "rb") as template_file:
                st.download_button(
                    label="📄 Cấu hình công ty",
                    data=template_file,
                    file_name="company_config.json",
                    mime="application/json",
                    width='stretch',
                    help="Tải file mẫu để điền thông tin công ty và tài khoản gửi mail"
                )

        # Payroll template
        st.markdown("**Mẫu bảng lương Excel**")
        payroll_template_path = "templates/payroll_template.xlsx"
        if Path(payroll_template_path).exists():
            with open(payroll_template_path, "rb") as template_file:
                st.download_button(
                    label="📊 Bảng lương Excel",
                    data=template_file,
                    file_name="payroll_template.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    width='stretch',
                    help="Tải file Excel mẫu đúng chuẩn các cột dữ liệu lương"
                )

    # Combined Settings expander
    with st.expander("⚙️ Cài đặt", expanded=False):
        # Configuration Container
        with st.container(border=True):
            st.subheader("Cấu hình")

            # Show current config if loaded, otherwise show uploader
            if st.session_state.get('config_loaded', False):
                if st.session_state.company_name:
                    st.caption("**Công ty:** " + st.session_state.company_name)
                st.caption("**Tài khoản SMTP:** " + st.session_state.smtp_email)
                st.caption("**Địa chỉ gửi (From):** " + st.session_state.smtp_from)
                tls_label = "SSL/TLS" if st.session_state.smtp_secure else "STARTTLS"
                st.caption(f"**Máy chủ SMTP:** {st.session_state.smtp_server}:{st.session_state.smtp_port} ({tls_label})")
                status_badge = "✅ Đã xác thực" if st.session_state.smtp_validated else "❌ Chưa xác thực"
                st.caption(f"**Trạng thái:** {status_badge}")

                if st.button("🔄 Kiểm tra lại SMTP", width='stretch'):
                    with st.spinner("Đang kiểm tra kết nối SMTP..."):
                        smtp_ok, smtp_msg = test_smtp_connection(
                            st.session_state.smtp_email,
                            st.session_state.smtp_password,
                            st.session_state.smtp_server,
                            st.session_state.smtp_port,
                            st.session_state.smtp_secure,
                            st.session_state.smtp_from,
                        )
                        st.session_state.smtp_validated = smtp_ok
                        if smtp_ok:
                            st.success(f"✅ {smtp_msg}")
                        else:
                            st.error(f"❌ {smtp_msg}")

                if st.button("Xóa cấu hình", help="Xóa cấu hình hiện tại để tải file JSON khác", width='stretch'):
                    st.session_state.company_name = DEFAULT_COMPANY_NAME
                    st.session_state.company_address = DEFAULT_COMPANY_ADDRESS
                    st.session_state.footer_text = ""
                    st.session_state.document_id = ""
                    st.session_state.effectivity_date = ""
                    st.session_state.smtp_email = ""
                    st.session_state.smtp_password = ""
                    st.session_state.smtp_from = ""
                    st.session_state.smtp_server = SMTP_SERVER
                    st.session_state.smtp_port = SMTP_PORT
                    st.session_state.smtp_secure = SMTP_SECURE
                    st.session_state.smtp_validated = False
                    st.session_state.config_loaded = False
                    st.rerun()
            else:
                # Config file upload
                config_file = st.file_uploader(
                    "Tải file cấu hình (.json)",
                    type=['json'],
                    help="Tải lên file company_config.json của bạn (tải file mẫu ở mục trên)",
                    key="company_config_uploader"
                )

                # Load config if uploaded
                if config_file is not None:
                    success, config_data, message = load_company_config(config_file)
                    if success:
                        for k, v in config_data.items():
                            st.session_state[k] = v

                        # Auto-validate SMTP connection
                        with st.spinner("Đang kiểm tra kết nối SMTP..."):
                            smtp_success, smtp_message = test_smtp_connection(
                                config_data['smtp_email'],
                                config_data['smtp_password'],
                                config_data['smtp_server'],
                                config_data['smtp_port'],
                                config_data['smtp_secure'],
                                config_data['smtp_from'],
                            )
                            st.session_state.smtp_validated = smtp_success

                        st.session_state.config_loaded = True

                        # Show one-time message based on SMTP validation
                        if not smtp_success:
                            st.error(f"❌ Kiểm tra SMTP thất bại: {smtp_message}")
                            st.info("💡 Vui lòng kiểm tra lại thông tin SMTP trong file cấu hình")

                        st.rerun()
                    else:
                        st.error(f"❌ {message}")

        # Logo Container
        with st.container(border=True):
            st.subheader("Logo công ty")

            # Check if custom logo is uploaded
            has_custom_logo = (
                st.session_state.get('company_logo_path') and
                st.session_state.company_logo_path != DEFAULT_LOGO_PATH and
                Path(st.session_state.company_logo_path).exists()
            )

            if has_custom_logo:
                st.caption("**Trạng thái:** Đã tải logo tùy chỉnh")

                if st.button("Xóa logo", help="Gỡ bỏ logo tùy chỉnh", width='stretch'):
                    st.session_state.company_logo_path = DEFAULT_LOGO_PATH
                    st.rerun()
            else:
                company_logo = st.file_uploader(
                    "Tải logo công ty (tùy chọn)",
                    type=['png', 'jpg', 'jpeg'],
                    help="Hiển thị ở đầu mỗi phiếu lương PDF"
                )

                if company_logo:
                    # Ensure temp_dir exists
                    if not st.session_state.temp_dir:
                        st.session_state.temp_dir = _make_temp_dir()

                    # Save logo to temp location
                    logo_path = Path(st.session_state.temp_dir) / "custom_logo.png"
                    with open(logo_path, "wb") as f:
                        f.write(company_logo.getbuffer())
                    st.session_state.company_logo_path = str(logo_path)
                    st.rerun()

    # SMTP Configuration Guide
    with st.expander("ℹ️ Hướng dẫn cấu hình SMTP"):
        st.markdown("""
        **Cách 1: Tự động nạp từ `.env` / `company_config.json` tại thư mục dự án**
        - Điền `SMTP_HOST`, `SMTP_PORT`, `SMTP_SECURE`, `SMTP_USER`, `SMTP_PASSWORD`, `SMTP_FROM_ADDRESS` vào file `.env`
        - Cổng `465` (`SMTP_SECURE=true`) dùng kết nối **SSL/TLS trực tiếp**
        - Cổng `587` (`SMTP_SECURE=false`) dùng kết nối **STARTTLS**

        **Cách 2: Tải lên file `company_config.json` trong mục Cài đặt**
        - Hỗ trợ cả mail tên miền riêng (ví dụ `mail.tranlecorp.com.vn:465`) lẫn Gmail App Password (`smtp.gmail.com:587`)
        """)


# ---------- MAIN AREA ----------

st.title("📧 Tự động Gửi Phiếu lương")

# File Upload
uploaded_file = st.file_uploader(
    "Tải lên file bảng lương Trần Lê (.xlsx / .csv)",
    type=['xlsx', 'csv'],
    help="Hỗ trợ trực tiếp mẫu 'BẢNG THANH TOÁN LƯƠNG CHO CBCNV' nhiều dòng tiêu đề của Công ty Trần Lê (tự động lọc bỏ dòng tổng cộng và tiêu đề phòng ban)"
)

# Process uploaded file
if uploaded_file is not None:
    try:
        # Load and validate data (cached by file bytes & name)
        df, sheet_meta = _cached_load_payroll(uploaded_file.getvalue(), uploaded_file.name)
        is_valid, validation_errors = validate_excel_data(df, REQUIRED_COLUMNS)

        if is_valid:
            st.session_state.df = df
            st.success(f"✅ Đã đọc bảng lương thành công! Tách được {len(df)} nhân viên hợp lệ.")

            # Data Preview (collapsible)
            with st.expander("📊 Xem trước dữ liệu bảng lương", expanded=True):
                col1, col2, col3 = st.columns(3)
                with col1:
                    st.metric("Số nhân viên", len(df))
                with col2:
                    payroll_period = df['PayrollPeriod'].iloc[0] if 'PayrollPeriod' in df.columns else "N/A"
                    st.metric("Kỳ lương", payroll_period)
                with col3:
                    total_net = float(df['NetPay'].sum()) if 'NetPay' in df.columns else 0.0
                    st.metric("Tổng Thực lĩnh", f"{total_net:,.0f} VNĐ")

                preview_cols_map = {
                    'STT': 'STT',
                    'EmployeeNumber': 'Mã NV',
                    'Name': 'Họ và tên',
                    'Department': 'Bộ phận',
                    'Position': 'Chức vụ',
                    'Email': 'Email',
                    'WorkDays': 'Công chính',
                    'OTDays': 'Công thêm giờ',
                    'MainSalary': 'Lương chính',
                    'OvertimePay': 'Lương tăng ca',
                    'ProjectKPI': 'KPI Dự án',
                    'CommercialKPI': 'KPI Thương mại',
                    'FuelAllowance': 'Xăng xe',
                    'GrossIncome': 'Tổng thu nhập',
                    'TotalInsurance': 'BH NLĐ (10.5%)',
                    'PersonalIncomeTax': 'Thuế TNCN',
                    'NetPay': 'Thực lĩnh CK',
                    'Note': 'Ghi chú',
                }
                present_cols = [c for c in preview_cols_map if c in df.columns]
                df_display = df[present_cols].copy()

                currency_columns = [
                    'MainSalary', 'OvertimePay', 'ProjectKPI', 'CommercialKPI',
                    'FuelAllowance', 'GrossIncome', 'TotalInsurance',
                    'PersonalIncomeTax', 'NetPay',
                ]
                for col in currency_columns:
                    if col in df_display.columns:
                        df_display[col] = df_display[col].apply(lambda x: f"{x:,.0f}")

                df_display = df_display.rename(columns=preview_cols_map)
                st.dataframe(df_display, width='stretch', height=340)

            warnings_list = find_payroll_warnings(df)
            if warnings_list:
                preview_warnings = "\n".join(f"• {w}" for w in warnings_list[:6])
                extra = f"\n• ... và {len(warnings_list) - 6} cảnh báo khác" if len(warnings_list) > 6 else ""
                st.warning(f"⚠️ **Lưu ý kiểm tra dữ liệu bảng lương:**\n{preview_warnings}{extra}")

            # Send Options
            dry_run = st.checkbox(
                "🧪 Chạy thử (chỉ tạo file PDF, không gửi email)",
                value=False,
                help="Kiểm tra tạo file PDF trước mà không gửi email đi"
            )
            use_random_password = st.checkbox(
                "🔒 Đặt mật khẩu PDF ngẫu nhiên 6 ký tự và gửi kèm qua email",
                value=True,
                help="Tự sinh mật khẩu 6 ký tự riêng cho từng nhân viên và gửi kèm trong email. (Nếu gửi ra Gmail/mail ngoài bị bộ lọc virus chặn file PDF khóa mật khẩu, hãy bỏ tích mục này để kiểm tra)."
            )

            # Multi-row test email sender before bulk run
            with st.expander("📨 Gửi thử email kiểm tra trước khi gửi hàng loạt (1 hoặc nhiều người)", expanded=False):
                hdr_c1, hdr_c2, hdr_c3 = st.columns([5, 5, 1])
                hdr_c1.markdown("**Chọn nhân viên mẫu để xuất phiếu thử**")
                hdr_c2.markdown("**Nhập email nhận bản thử** *(cách nhau dấu `,` nếu gửi nhiều)*")
                hdr_c3.markdown(" ")

                emp_options = list(range(len(df)))
                for row_item in st.session_state.test_send_rows:
                    rid = row_item["id"]
                    emp_key = f"test_emp_{rid}"
                    mail_key = f"test_mail_{rid}"
                    if st.session_state.get(emp_key, 0) >= len(df):
                        st.session_state[emp_key] = 0

                    r_c1, r_c2, r_c3 = st.columns([5, 5, 1])
                    with r_c1:
                        st.selectbox(
                            "Nhân viên mẫu",
                            options=emp_options,
                            format_func=lambda i: f"{df.iloc[i].get('STT') or i + 1}. {df.iloc[i]['EmployeeNumber']} — {df.iloc[i]['Name']}",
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
                            "✕",
                            key=f"del_test_{rid}",
                            help="Xóa hàng này",
                            width='stretch',
                            disabled=len(st.session_state.test_send_rows) <= 1,
                            on_click=_remove_test_row,
                            args=(rid,),
                        )

                act_add_col, act_send_col = st.columns([1, 3])
                with act_add_col:
                    st.button(
                        "➕ Thêm hàng",
                        width='stretch',
                        help="Thêm 1 dòng nhân viên mẫu và người nhận thử mới",
                        on_click=_add_test_row,
                        args=(len(df),),
                    )
                with act_send_col:
                    send_test_clicked = st.button("📨 Gửi email thử theo danh sách trên", width='stretch')

                if send_test_clicked:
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
                            if not validate_email(addr):
                                input_errors.append(f"Hàng {row_no}: Email `{addr}` không đúng định dạng.")
                            else:
                                test_jobs.append((row_no, e_idx, addr))

                    if input_errors:
                        for err in input_errors:
                            st.error(f"❌ {err}")
                    elif not st.session_state.config_loaded or not st.session_state.smtp_validated:
                        st.error("❌ Chưa cấu hình hoặc xác thực SMTP thành công ở mục Cài đặt bên trái.")
                    else:
                        with st.spinner(f"Đang tạo PDF và gửi {len(test_jobs)} email thử..."):
                            test_company_cfg = _build_company_config(sheet_meta)
                            logo_p = st.session_state.company_logo_path
                            tester = _build_email_sender(test_company_cfg['company_name'])
                            conn_ok, conn_msg = tester.connect()
                            if not conn_ok:
                                st.error(f"❌ Không kết nối được máy chủ SMTP: {conn_msg}")
                            else:
                                with tempfile.TemporaryDirectory() as tmp_test_dir:
                                    for row_no, e_idx, target_addr in test_jobs:
                                        sample_row = df.iloc[e_idx]
                                        row_pwd = str(sample_row.get('PDFPassword', '')).strip()
                                        test_pwd = row_pwd or (generate_pdf_password(6) if use_random_password else None)
                                        test_pdf = create_payslip_pdf(
                                            sample_row,
                                            output_dir=tmp_test_dir,
                                            logo_path=logo_p if Path(logo_p).exists() else None,
                                            company_config=test_company_cfg,
                                            pdf_password=test_pwd,
                                        )
                                        send_ok, send_msg, _ = tester.send_payslip(
                                            sample_row,
                                            test_pdf,
                                            pdf_password=test_pwd,
                                            to_override=target_addr,
                                            is_test=True,
                                        )
                                        if send_ok:
                                            pwd_info = f" | Mật khẩu mở PDF: `{test_pwd}`" if test_pwd else ""
                                            st.success(
                                                f"✅ Hàng {row_no}: Đã gửi phiếu của **{sample_row['Name']}** tới **{target_addr}**{pwd_info}"
                                            )
                                        else:
                                            st.error(f"❌ Hàng {row_no} ({target_addr}): {send_msg}")
                                tester.disconnect()

            # Output directory picker for dry run
            if dry_run:
                st.markdown("**📁 Vị trí lưu file PDF**")
                dir_col, btn_col = st.columns([4, 1])
                with btn_col:
                    if st.button("📂 Chọn thư mục...", width='stretch', help="Mở trình duyệt chọn thư mục lưu ngay trên trang"):
                        st.session_state.browse_dir = st.session_state.output_directory
                        open_folder_picker_dialog()
                with dir_col:
                    current_dir_label = st.session_state.output_directory or "Chưa chọn thư mục"
                    st.info(f"📍 `{current_dir_label}`")

            # Validation before sending
            can_send = True
            missing_requirements = []

            if not dry_run and not st.session_state.config_loaded:
                missing_requirements.append("Tải lên file cấu hình ở thanh bên trái")

            if dry_run:
                if not st.session_state.output_directory:
                    missing_requirements.append("Vui lòng bấm '📂 Chọn thư mục...' để chọn nơi lưu file PDF")
                elif Path(st.session_state.output_directory).exists() and not Path(st.session_state.output_directory).is_dir():
                    missing_requirements.append(f"Đường dẫn đã chọn không phải là thư mục: {st.session_state.output_directory}")

            if not dry_run and not st.session_state.smtp_validated:
                missing_requirements.append("Kiểm tra kết nối SMTP thất bại - vui lòng kiểm tra lại file cấu hình")

            if missing_requirements:
                st.warning("⚠️ **Thiếu điều kiện bắt buộc:**")
                for req in missing_requirements:
                    st.warning(f"  • {req}")
                can_send = False

            # Send button
            if st.button("🚀 Bắt đầu xử lý", type="primary", width='stretch', disabled=not can_send):
                if dry_run:
                    pdf_output_dir = st.session_state.output_directory
                else:
                    if st.session_state.temp_dir is None:
                        st.session_state.temp_dir = _make_temp_dir()
                    pdf_output_dir = st.session_state.temp_dir

                logo_path = st.session_state.company_logo_path
                company_config = _build_company_config(sheet_meta)

                results = []
                progress_bar = st.progress(0)
                status_text = st.empty()

                email_sender = None
                if not dry_run:
                    email_sender = _build_email_sender(company_config['company_name'])
                    success, message = email_sender.connect()
                    if not success:
                        st.error(f"Không kết nối được tới máy chủ SMTP: {message}")
                        st.stop()

                # Process each employee
                quota_exceeded = False
                for idx, (_, row) in enumerate(df.iterrows()):
                    try:
                        # Update progress
                        progress = (idx + 1) / len(df)
                        progress_bar.progress(progress)
                        status_text.text(f"Đang xử lý {row['Name']} ({idx + 1}/{len(df)})")

                        row_pwd = str(row.get('PDFPassword', '')).strip()
                        pdf_password = row_pwd or (generate_pdf_password(6) if use_random_password else None)

                        # Generate PDF
                        pdf_path = create_payslip_pdf(
                            row,
                            output_dir=pdf_output_dir,
                            logo_path=logo_path if Path(logo_path).exists() else None,
                            company_config=company_config,
                            pdf_password=pdf_password
                        )

                        # Send email if not dry run
                        if not dry_run and email_sender:
                            success, message, quota_exceeded = email_sender.send_payslip(
                                row, pdf_path, pdf_password=pdf_password
                            )

                            # Check if quota was exceeded
                            if quota_exceeded:
                                results.append({
                                    'Employee': row['Name'],
                                    'Email': row['Email'],
                                    'PDFPassword': pdf_password or '',
                                    'Status': 'Vượt hạn mức',
                                    'Message': 'Đã chạm giới hạn gửi email của máy chủ - chưa gửi',
                                    'PDF': pdf_path
                                })
                                # Stop processing immediately
                                status_text.text(f"⚠️ Vượt hạn mức gửi email tại nhân viên {idx + 1}/{len(df)}")
                                break

                            results.append({
                                'Employee': row['Name'],
                                'Email': row['Email'],
                                'PDFPassword': pdf_password or '',
                                'Status': 'Đã gửi' if success else 'Thất bại',
                                'Message': message,
                                'PDF': pdf_path
                            })
                        else:
                            results.append({
                                'Employee': row['Name'],
                                'Email': row['Email'],
                                'PDFPassword': pdf_password or '',
                                'Status': 'Đã tạo PDF',
                                'Message': 'Đã tạo file PDF (chế độ chạy thử)',
                                'PDF': pdf_path
                            })

                    except Exception as e:
                        results.append({
                            'Employee': row.get('Name', 'Không rõ'),
                            'Email': row.get('Email', 'Không rõ'),
                            'PDFPassword': '',
                            'Status': 'Lỗi',
                            'Message': str(e),
                            'PDF': None
                        })

                # Cleanup email connection
                if email_sender:
                    email_sender.disconnect()

                # Clear progress
                progress_bar.empty()
                status_text.empty()

                # Store results and pre-build ZIP once in session state
                results_df_out = pd.DataFrame(results)
                st.session_state.processing_results = results_df_out
                st.session_state.results_zip_bytes = _build_zip_bytes(results_df_out)

                # Show completion message
                if quota_exceeded:
                    sent_count = len([r for r in results if r['Status'] == 'Đã gửi'])
                    remaining_count = len(df) - sent_count
                    st.error("⚠️ Đã chạm giới hạn gửi email của máy chủ SMTP!")
                    st.warning(f"📊 Đã gửi: {sent_count} | Còn lại: {remaining_count}")
                    st.info("💡 Vui lòng chờ hạn mức được mở lại hoặc lọc danh sách nhân viên còn lại sang file bảng lương mới.")
                elif dry_run:
                    st.success(f"✅ Hoàn tất chạy thử! File PDF đã lưu tại: {pdf_output_dir}")
                else:
                    st.success("✅ Đã hoàn tất xử lý!")
                st.rerun()

        else:
            st.error("❌ Dữ liệu file Excel không hợp lệ!")
            st.write("")  # Add spacing

            # Check if there are missing column errors
            has_missing_columns = any("Thiếu cột bắt buộc:" in error for error in validation_errors)

            if has_missing_columns:
                st.warning("**Phát hiện thiếu hoặc sai tên cột**")
                st.write("File Excel thiếu các cột bắt buộc. Tên cột phải khớp CHÍNH XÁC (phân biệt chữ hoa/thường).")
                st.write("")

            # Display errors
            for error in validation_errors:
                if "Thiếu cột bắt buộc:" in error:
                    # Extract column names from error message
                    missing_cols = error.replace("Thiếu cột bắt buộc: ", "")
                    st.error(f"**Các cột bị thiếu:** {missing_cols}")
                else:
                    st.error(f"• {error}")

            # Show helpful instructions
            if has_missing_columns:
                st.write("")
                st.info("💡 **Cách khắc phục:**\n"
                       "1. Tải file Excel mẫu từ thanh bên trái (📥 Tải file mẫu)\n"
                       "2. Đối chiếu tên các cột trong file của bạn với file mẫu\n"
                       "3. Đổi tên cột cho khớp hoàn toàn\n"
                       "4. Lưu ý phân biệt chữ hoa/thường (ví dụ: 'EmployeeNumber' chứ không phải 'Employee Number')")

            st.write("")

    except Exception as e:
        st.error(f"❌ Lỗi khi đọc file: {str(e)}")

# Display results if available
if st.session_state.processing_results is not None:
    results_df = st.session_state.processing_results

    # Results (collapsible)
    with st.expander("📋 Kết quả xử lý", expanded=True):
        # Results summary
        col1, col2, col3 = st.columns(3)
        with col1:
            success_count = len(results_df[results_df['Status'].isin(['Đã gửi', 'Đã tạo PDF'])])
            st.metric("✅ Thành công", success_count)
        with col2:
            failed_count = len(results_df[results_df['Status'] == 'Thất bại'])
            st.metric("❌ Thất bại", failed_count)
        with col3:
            error_count = len(results_df[results_df['Status'] == 'Lỗi'])
            st.metric("⚠️ Lỗi", error_count)

        # Display results without PDF path column
        res_cols = ['Employee', 'Email', 'PDFPassword', 'Status', 'Message']
        present_res_cols = [c for c in res_cols if c in results_df.columns]
        display_df = results_df[present_res_cols].rename(
            columns={
                'Employee': 'Nhân viên',
                'PDFPassword': 'Mật khẩu PDF',
                'Status': 'Trạng thái',
                'Message': 'Chi tiết',
            }
        )
        st.dataframe(display_df, width='stretch')

        # Download options
        col1, col2, col3 = st.columns(3)

        with col1:
            # Download results as CSV (UTF-8 BOM so Excel opens Vietnamese cleanly)
            csv_bytes = display_df.to_csv(index=False).encode("utf-8-sig")
            st.download_button(
                label="📄 Tải CSV",
                data=csv_bytes,
                file_name="payslip_results.csv",
                mime="text/csv",
                width='stretch'
            )

        with col2:
            zip_bytes = st.session_state.get("results_zip_bytes") or b""
            st.download_button(
                label="📦 Tải ZIP",
                data=zip_bytes,
                file_name="payslips.zip",
                mime="application/zip",
                width='stretch',
                disabled=not zip_bytes
            )

        with col3:
            # Clear results and temp files
            if st.button("🗑️ Xóa kết quả", width='stretch'):
                if st.session_state.temp_dir:
                    cleanup_temp_dir(st.session_state.temp_dir)
                    st.session_state.temp_dir = None

                st.session_state.processing_results = None
                st.session_state.results_zip_bytes = b""
                st.rerun()
