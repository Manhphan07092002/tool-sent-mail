"""Configuration constants for Tran Le payslip automation"""

import base64
import ctypes
import ctypes.wintypes
import json
import os
import re
import sys
from pathlib import Path


class _DataBlob(ctypes.Structure):
    _fields_ = [("cbData", ctypes.wintypes.DWORD), ("pbData", ctypes.POINTER(ctypes.c_char))]


def _dpapi_encrypt(plaintext: str) -> str:
    """Protect a secret on Windows using current-user DPAPI."""
    if not plaintext or os.name != "nt":
        return plaintext
    raw = plaintext.encode("utf-8")
    buf = ctypes.create_string_buffer(raw, len(raw))
    in_blob = _DataBlob(len(raw), ctypes.cast(buf, ctypes.POINTER(ctypes.c_char)))
    out_blob = _DataBlob()
    if not ctypes.windll.crypt32.CryptProtectData(
        ctypes.byref(in_blob), "PayslipAutomationSMTP", None, None, None, 0, ctypes.byref(out_blob)
    ):
        return plaintext
    try:
        protected = ctypes.string_at(out_blob.pbData, out_blob.cbData)
        return "dpapi:" + base64.b64encode(protected).decode("ascii")
    finally:
        ctypes.windll.kernel32.LocalFree(out_blob.pbData)


def _dpapi_decrypt(value: str) -> str:
    """Unprotect a `dpapi:`-prefixed secret created on the same Windows account."""
    if not value.startswith("dpapi:") or os.name != "nt":
        return value
    try:
        raw = base64.b64decode(value[6:].encode("ascii"))
    except Exception:
        return ""
    if not raw:
        return ""
    buf = ctypes.create_string_buffer(raw, len(raw))
    in_blob = _DataBlob(len(raw), ctypes.cast(buf, ctypes.POINTER(ctypes.c_char)))
    out_blob = _DataBlob()
    if not ctypes.windll.crypt32.CryptUnprotectData(
        ctypes.byref(in_blob), None, None, None, None, 0, ctypes.byref(out_blob)
    ):
        return ""
    try:
        return ctypes.string_at(out_blob.pbData, out_blob.cbData).decode("utf-8")
    finally:
        ctypes.windll.kernel32.LocalFree(out_blob.pbData)


def _is_dir_writable(path: Path) -> bool:
    probe = path / f".write_probe_{os.getpid()}"
    try:
        probe.write_bytes(b"")
        return True
    except OSError:
        return False
    finally:
        try:
            probe.unlink(missing_ok=True)
        except OSError:
            pass


def resolve_runtime_dirs() -> tuple[Path, Path]:
    """Return (bundle_dir, app_dir) for source runs, portable folders, and Program Files installs."""
    source_root = Path(__file__).resolve().parent.parent
    if getattr(sys, "frozen", False):
        exe_dir = Path(sys.executable).resolve().parent
        bundle_dir = Path(getattr(sys, "_MEIPASS", exe_dir)).resolve()
        if _is_dir_writable(exe_dir):
            return bundle_dir, exe_dir
        user_dir = Path(os.getenv("LOCALAPPDATA") or Path.home()) / "PayslipAutomation"
        user_dir.mkdir(parents=True, exist_ok=True)
        return bundle_dir, user_dir
    return source_root, source_root


BUNDLE_DIR, APP_DIR = resolve_runtime_dirs()


def _load_dotenv(dotenv_path: Path) -> None:
    if not dotenv_path.exists():
        return
    for raw_line in dotenv_path.read_text(encoding="utf-8-sig").splitlines():
        line = raw_line.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        key, val = line.split("=", 1)
        val = val.strip()
        if len(val) >= 2 and val[0] == val[-1] and val[0] in ('"', "'"):
            val = val[1:-1]
        else:
            val = re.split(r"\s+#", val, maxsplit=1)[0].strip()
        os.environ.setdefault(key.strip(), val)


def _parse_port(raw_val: str, default: int = 465) -> int:
    try:
        port = int(str(raw_val).strip())
        return port if 1 <= port <= 65535 else default
    except (TypeError, ValueError):
        return default


_load_dotenv(APP_DIR / ".env")

# Canonical columns mapped from Tran Le's payroll spreadsheet
REQUIRED_COLUMNS = [
    'EmployeeNumber', 'Name', 'Position', 'Email', 'PayrollPeriod',
    'AgreedSalary', 'InsuranceSalary',
    'StandardDays', 'WorkDays', 'OTDays',
    'MainSalary', 'OvertimePay', 'ProjectKPI', 'CommercialKPI',
    'UniformAllowance', 'MealAllowance', 'FuelAllowance',
    'GrossIncome',
    'PersonalDeduction', 'DependentsCount', 'DependentDeduction',
    'AssessableIncome',
    'BHXH', 'BHYT', 'BHTN', 'TotalInsurance',
    'TaxableIncome', 'PersonalIncomeTax',
    'TotalDeductions', 'NetPay',
]

STRING_COLUMNS = [
    'STT', 'EmployeeNumber', 'Name', 'Department',
    'Position', 'Email', 'PayrollPeriod', 'Note', 'PDFPassword',
]

NUMERIC_COLUMNS = [
    'AgreedSalary', 'InsuranceSalary',
    'StandardDays', 'WorkDays', 'OTDays',
    'MainSalary', 'OvertimePay', 'ProjectKPI', 'CommercialKPI',
    'UniformAllowance', 'MealAllowance', 'FuelAllowance',
    'GrossIncome',
    'PersonalDeduction', 'DependentsCount', 'DependentDeduction',
    'AssessableIncome',
    'BHXH', 'BHYT', 'BHTN', 'TotalInsurance', 'EmployerInsurance',
    'TaxableIncome', 'PersonalIncomeTax',
    'TotalDeductions', 'NetPay',
]

# SMTP Configuration (loaded from .env with Tran Le defaults)
SMTP_HOST = os.getenv("SMTP_HOST", "mail.tranlecorp.com.vn")
SMTP_SERVER = SMTP_HOST
SMTP_PORT = _parse_port(os.getenv("SMTP_PORT", "465"), default=465)
SMTP_SECURE = os.getenv("SMTP_SECURE", "true").strip().lower() in ("1", "true", "yes", "on")
SMTP_USER = os.getenv("SMTP_USER", "")
SMTP_PASSWORD = os.getenv("SMTP_PASSWORD", "")
SMTP_FROM_ADDRESS = os.getenv("SMTP_FROM_ADDRESS", "") or SMTP_USER

# Default Company Details
DEFAULT_COMPANY_NAME = os.getenv("COMPANY_NAME", "CÔNG TY CỔ PHẦN THIẾT BỊ ĐIỆN TRẦN LÊ")
DEFAULT_COMPANY_ADDRESS = os.getenv(
    "COMPANY_ADDRESS",
    "275-279 Diên Hồng, phường Hòa Xuân, thành phố Đà Nẵng",
)
DEFAULT_FOOTER_TEXT = ""
DEFAULT_DOCUMENT_ID = ""
DEFAULT_EFFECTIVITY_DATE = ""

# PDF Configuration
DEFAULT_LOGO_PATH = str(BUNDLE_DIR / "assets" / "logo.png")
LOCAL_CONFIG_PATH = APP_DIR / "company_config.json"


def resolve_smtp_endpoint(
    email: str,
    current_server: str = "",
    current_port: int = 0,
    current_secure: bool | None = None,
) -> tuple[str, int, bool]:
    """Resolve SMTP (server, port, secure) automatically for Tran Le / Gmail / Outlook or keep custom host."""
    domain = email.rsplit("@", 1)[-1].strip().lower() if "@" in email else ""
    if domain in ("gmail.com", "googlemail.com"):
        return "smtp.gmail.com", 587, False
    if domain in ("outlook.com", "hotmail.com", "live.com", "office365.com"):
        return "smtp.office365.com", 587, False
    if domain == "tranlecorp.com.vn":
        return "mail.tranlecorp.com.vn", 465, True

    cur_srv = current_server.strip()
    if cur_srv.lower() in ("smtp.gmail.com", "smtp.office365.com"):
        if SMTP_SERVER.strip().lower() not in ("smtp.gmail.com", "smtp.office365.com"):
            return SMTP_SERVER, SMTP_PORT, SMTP_SECURE
        return "mail.tranlecorp.com.vn", 465, True

    srv = cur_srv or SMTP_SERVER
    prt = int(current_port or SMTP_PORT)
    sec = (prt == 465) if current_secure is None else bool(current_secure)
    return srv, prt, sec


def parse_company_config_bytes(raw_bytes: bytes) -> tuple[bool, dict | None, str]:
    """Parse company & SMTP configuration from raw JSON bytes."""
    try:
        try:
            text = raw_bytes.decode("utf-8-sig")
        except UnicodeDecodeError:
            text = raw_bytes.decode("utf-16")
        config_data = json.loads(text)
        if not isinstance(config_data, dict):
            return False, None, "File JSON không hợp lệ. Vui lòng kiểm tra lại định dạng."

        smtp_config = config_data.get("smtp") or {}
        logged_out = bool(smtp_config.get("logged_out", False))
        explicit_user = str(smtp_config.get("user") or smtp_config.get("email") or "").strip()
        raw_pwd = str(smtp_config.get("password") or "")
        if raw_pwd.startswith("dpapi:"):
            raw_pwd = _dpapi_decrypt(raw_pwd)
        if logged_out:
            smtp_user = ""
            smtp_password = ""
        else:
            smtp_user = explicit_user or SMTP_USER.strip()
            if raw_pwd == "your-password-here":
                raw_pwd = ""
            if not raw_pwd and (not explicit_user or explicit_user.lower() == SMTP_USER.strip().lower()):
                raw_pwd = SMTP_PASSWORD
            smtp_password = raw_pwd

        smtp_server = str(smtp_config.get("host") or smtp_config.get("server") or SMTP_SERVER).strip()
        try:
            smtp_port = int(smtp_config.get("port") or SMTP_PORT)
        except (TypeError, ValueError):
            return False, None, "Cổng SMTP không hợp lệ. Giá trị phải là số từ 1 đến 65535."
        if not (1 <= smtp_port <= 65535):
            return False, None, "Cổng SMTP không hợp lệ. Giá trị phải từ 1 đến 65535."

        raw_secure = smtp_config.get("secure")
        if raw_secure is None:
            smtp_secure = smtp_port == 465
        elif isinstance(raw_secure, bool):
            smtp_secure = raw_secure
        else:
            smtp_secure = str(raw_secure).strip().lower() in ("1", "true", "yes", "on")

        smtp_from = "" if logged_out else str(smtp_config.get("from_address") or explicit_user or SMTP_FROM_ADDRESS or smtp_user).strip()

        raw_logo = str(config_data.get("logo_path") or "").strip()
        if raw_logo:
            logo_cand = (APP_DIR / Path(raw_logo).name).resolve()
            company_logo_path = (
                str(logo_cand)
                if logo_cand.is_file() and logo_cand.suffix.lower() in (".png", ".jpg", ".jpeg")
                else DEFAULT_LOGO_PATH
            )
        else:
            company_logo_path = DEFAULT_LOGO_PATH

        valid_config = {
            "company_name": str(config_data.get("company_name") or DEFAULT_COMPANY_NAME).strip(),
            "company_address": str(config_data.get("company_address") or DEFAULT_COMPANY_ADDRESS).strip(),
            "footer_text": str(config_data.get("footer_text") or DEFAULT_FOOTER_TEXT).strip(),
            "document_id": str(config_data.get("document_id") or DEFAULT_DOCUMENT_ID).strip(),
            "effectivity_date": str(config_data.get("effectivity_date") or DEFAULT_EFFECTIVITY_DATE).strip(),
            "company_logo_path": company_logo_path,
            "smtp_email": smtp_user,
            "smtp_password": smtp_password,
            "smtp_server": smtp_server,
            "smtp_port": smtp_port,
            "smtp_secure": smtp_secure,
            "smtp_from": smtp_from,
            "logged_out": logged_out,
        }
        return True, valid_config, "Đã tải cấu hình thành công!"

    except json.JSONDecodeError:
        return False, None, "File JSON không hợp lệ. Vui lòng kiểm tra lại định dạng."
    except UnicodeDecodeError:
        return False, None, "Không đọc được bảng mã file. Vui lòng lưu lại file theo chuẩn UTF-8."
    except Exception as e:
        return False, None, f"Lỗi khi đọc cấu hình: {str(e)}"


def serialize_company_config_bytes(cfg: dict, *, protect_password: bool = False) -> bytes:
    """Serialize normalized UI config dictionary into standard company_config.json UTF-8 bytes."""
    user = str(cfg.get("smtp_email", "")).strip()
    pwd = str(cfg.get("smtp_password", ""))
    if protect_password and pwd and not pwd.startswith("dpapi:"):
        pwd = _dpapi_encrypt(pwd)
    smtp_payload = {
        "host": str(cfg.get("smtp_server", SMTP_SERVER)).strip(),
        "port": int(cfg.get("smtp_port", SMTP_PORT)),
        "secure": bool(cfg.get("smtp_secure", SMTP_SECURE)),
        "user": user,
        "password": pwd,
        "from_address": str(cfg.get("smtp_from") or user).strip(),
    }
    if cfg.get("logged_out"):
        smtp_payload["logged_out"] = True
    payload = {
        "company_name": str(cfg.get("company_name", "")).strip(),
        "company_address": str(cfg.get("company_address", "")).strip(),
        "footer_text": str(cfg.get("footer_text", "")).strip(),
        "document_id": str(cfg.get("document_id", "")).strip(),
        "effectivity_date": str(cfg.get("effectivity_date", "")).strip(),
        "smtp": smtp_payload,
    }
    logo_val = str(cfg.get("company_logo_path") or "").strip()
    if logo_val and Path(logo_val).resolve() != Path(DEFAULT_LOGO_PATH).resolve():
        payload["logo_path"] = Path(logo_val).name
    return (json.dumps(payload, ensure_ascii=False, indent=2) + "\n").encode("utf-8")


def save_company_config_local(cfg: dict, target_path: Path = LOCAL_CONFIG_PATH) -> Path:
    """Atomically write company_config.json to disk."""
    target = Path(target_path)
    target.parent.mkdir(parents=True, exist_ok=True)
    tmp_path = target.with_suffix(".json.tmp")
    tmp_path.write_bytes(serialize_company_config_bytes(cfg, protect_password=True))
    tmp_path.replace(target)
    return target
