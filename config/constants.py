"""Configuration constants for Tran Le payslip automation"""

import os
import re
from pathlib import Path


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


_load_dotenv(Path(__file__).resolve().parent.parent / ".env")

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
    'BHXH', 'BHYT', 'BHTN', 'TotalInsurance',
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
DEFAULT_LOGO_PATH = "assets/logo.png"
