"""Regression and Tran Le payroll structure tests."""

import io
import os
import tempfile
import unicodedata
import unittest
from pathlib import Path
from unittest.mock import MagicMock, patch

import openpyxl
import pandas as pd

from config.constants import REQUIRED_COLUMNS, _load_dotenv, _parse_port
from utils.email_sender import EmailSender, open_smtp
from utils.excel_handler import load_excel_file
from utils.pdf_generator import create_payslip_pdf, generate_pdf_password
from utils.validators import find_payroll_warnings, validate_excel_data


def _sample_row(**overrides):
    data = {col: 0 for col in REQUIRED_COLUMNS}
    data.update({
        "STT": "1",
        "EmployeeNumber": "TLEC.01",
        "Name": "Nguyễn Văn Ánh",
        "Department": "Phòng Kỹ thuật",
        "Position": "Kỹ Thuật",
        "Email": "anh@tranlecorp.com.vn",
        "PayrollPeriod": "THÁNG 10/2026",
        "AgreedSalary": 9000000,
        "InsuranceSalary": 6300000,
        "StandardDays": 24.5,
        "WorkDays": 24.5,
        "OTDays": 1,
        "MainSalary": 9000000,
        "OvertimePay": 500000,
        "ProjectKPI": 0,
        "CommercialKPI": 1000000,
        "UniformAllowance": 400000,
        "MealAllowance": 1200000,
        "FuelAllowance": 500000,
        "GrossIncome": 11000000,
        "PersonalDeduction": 15500000,
        "DependentsCount": 1,
        "DependentDeduction": 6200000,
        "AssessableIncome": 9400000,
        "BHXH": 504000,
        "BHYT": 94500,
        "BHTN": 63000,
        "TotalInsurance": 661500,
        "TaxableIncome": 0,
        "PersonalIncomeTax": 0,
        "TotalDeductions": 661500,
        "NetPay": 10339000,
        "Note": "",
    })
    data.update(overrides)
    return data


def _flat_excel_bytes(rows, sheet_title="BangLuong"):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = sheet_title
    headers = list(rows[0].keys())
    ws.append(headers)
    for row in rows:
        ws.append([row.get(h) for h in headers])
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf


class PayslipAutomationTests(unittest.TestCase):
    def test_tranle_multirow_nfd_header_and_sections_parsing(self):
        # Simulate NFD decomposed Vietnamese headers + Roman department rows + scratch comparison col
        nfd = lambda s: unicodedata.normalize("NFD", s)
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Thang_11"
        ws.append(["CÔNG TY CỔ PHẦN THIẾT BỊ ĐIỆN TRẦN LÊ"])
        ws.append(["275-279 Diên Hồng, phường Hòa Xuân, thành phố Đà Nẵng"])
        ws.append(["BẢNG THANH TOÁN LƯƠNG CHO CBCNV"])
        ws.append(["THÁNG 11/2026"])
        ws.append(["", "", "", "Ngày công tiêu chuẩn:", "", "", "", "", "", "", 24.5])
        ws.append([
            "STT", "Mã NV", "Họ và tên", "Chức vụ", "Email",
            "Lương Thỏa Thuận", "Lương Đóng BHXH", "Công trong tháng", "",
            "Lương chính", "Phụ cấp", "", "", "Hỗ trợ", "", "",
            "Khấu trừ lũy tiến:1", "Tổng thu nhập", "Giảm trừ bản thân", "Giảm trừ NPT", "",
            "Tổng thu nhập chịu thuế",
            nfd("Các khoản trích tính vào chi phí DN"), "", "", "", "",
            nfd("Các khoản trích trừ vào lương NLĐ"), "", "", "",
            "Thu nhập tính thuế TNCN", "Các khoản giảm trừ", "Thực lĩnh\nChuyển khoản", "Ghi chú",
            "thay đổi so với bảng lương cũ", "Thực lĩnh\nChuyển khoản",
        ])
        ws.append([
            "", "", "", "", "", "", "",
            "Số công chính", "Số công làm thêm giờ", "",
            "Lương làm thêm giờ, tăng ca", "Thưởng  KPI Dự án", "Thưởng  KPI thương mại",
            "Trang phục", "Ăn ca", "Xăng xe", "", "", "",
            "Số người phụ thuộc", "Giảm trừ người phụ thuộc", "",
            "BHXH (17%)", "BHYT (3%)", "BHTN (1%)", "BHTNLĐ-BNN (0.5%)", nfd("Cộng"),
            "BHXH (8%)", "BHYT (1,5%)", "BHTN (1%)", nfd("Cộng"),
            "", "Thuế TNCN T11", "", "", "", "",
        ])
        # Department subtotal row (should set Department and not become an employee)
        ws.append(["VIII . VP HỒ CHÍ MINH", "", "", "", "", 18000000])
        # Synthetic employee row (note col 36 has an old comparison NetPay 99999999 that must be ignored!)
        ws.append([
            1, "TLEC.02", "Nguyễn Văn Mẫu", "Trưởng phòng", "nvmau@example.com",
            15000000, 8000000, 24.5, 0, 15000000, 0, 0, 20000000.0, 400000, 1200000, 0,
            1, 35000000.0, 15500000, 1, 6200000, 33400000.0,
            1360000, 240000, 80000, 40000, 1720000,
            640000, 120000, 80000, 840000,
            10860000.0, 660000.0, 33500000, "", -1000, 99999999,
        ])
        # Grand total + signature footer (must be skipped)
        ws.append(["", "", "Tổng cộng", "", "", 15000000])
        ws.append(["", "", "", "Người lập biểu"])

        buf = io.BytesIO()
        wb.save(buf)
        buf.seek(0)

        df = load_excel_file(buf)
        self.assertEqual(len(df), 1)
        self.assertEqual(df.loc[0, "Department"], "VP HỒ CHÍ MINH")
        self.assertEqual(df.loc[0, "PayrollPeriod"], "THÁNG 11/2026")
        self.assertEqual(df.loc[0, "StandardDays"], 24.5)
        self.assertEqual(df.loc[0, "BHXH"], 640000)
        self.assertEqual(df.loc[0, "TotalInsurance"], 840000)
        self.assertAlmostEqual(df.loc[0, "TaxableIncome"], 10860000.0, places=2)
        self.assertAlmostEqual(df.loc[0, "PersonalIncomeTax"], 660000.0, places=2)
        self.assertEqual(df.loc[0, "NetPay"], 33500000)
        self.assertEqual(find_payroll_warnings(df), [])

    def test_validate_excel_data_catches_blank_fields_and_duplicate_emails(self):
        r1 = _sample_row(EmployeeNumber="TLEC.01", Email="", Name="Trần A", NetPay="#REF!")
        r2 = _sample_row(EmployeeNumber="TLEC.02", Email="dup@tranlecorp.com.vn", Name="", PayrollPeriod="", NetPay=-500000)
        r3 = _sample_row(EmployeeNumber="TLEC.03", Email="dup@tranlecorp.com.vn", Name="Lê C")
        df = load_excel_file(_flat_excel_bytes([r1, r2, r3]))

        is_valid, errors = validate_excel_data(df, REQUIRED_COLUMNS)
        self.assertFalse(is_valid)
        joined = "\n".join(errors)
        self.assertIn("Thiếu địa chỉ email", joined)
        self.assertNotIn("Định dạng email không hợp lệ", joined)
        self.assertIn("Thiếu dữ liệu cột Name", joined)
        self.assertIn("Trùng địa chỉ email", joined)
        self.assertIn("Thiếu hoặc lỗi công thức cột Thực lĩnh", joined)
        self.assertIn("Thực lĩnh (NetPay) bị âm", joined)

    def test_semicolon_csv_and_dotenv_inline_comments(self):
        csv_lines = [
            "CÔNG TY CỔ PHẦN THIẾT BỊ ĐIỆN TRẦN LÊ;;;;;;;",
            "THÁNG 12/2026;;;;;;;",
            "STT;Mã NV;Họ và tên;Chức vụ;Email;Lương chính;Tổng thu nhập;Thực lĩnh Chuyển khoản",
            ";;;;;;;",
            "1;TLEC.99;Phạm Văn Minh;Kỹ Thuật;minhpv@tranlecorp.com.vn;10000000;10000000;10000000",
        ]
        csv_buf = io.BytesIO("\n".join(csv_lines).encode("utf-8-sig"))
        csv_buf.name = "bang_luong_vn.csv"
        df = load_excel_file(csv_buf)
        self.assertEqual(len(df), 1)
        self.assertEqual(df.loc[0, "Name"], "Phạm Văn Minh")
        self.assertEqual(df.loc[0, "PayrollPeriod"], "THÁNG 12/2026")
        self.assertEqual(df.loc[0, "NetPay"], 10000000)

        self.assertEqual(_parse_port("", default=465), 465)
        self.assertEqual(_parse_port("abc", default=465), 465)
        self.assertEqual(_parse_port("99999", default=465), 465)
        self.assertEqual(_parse_port("587", default=465), 587)

        with tempfile.TemporaryDirectory() as tmpdir:
            env_file = Path(tmpdir) / ".env"
            env_file.write_text(
                "TEST_PT_PORT=465 # implicit SSL\nTEST_PT_PWD=\"Pass#123\"\n",
                encoding="utf-8-sig",
            )
            os.environ.pop("TEST_PT_PORT", None)
            os.environ.pop("TEST_PT_PWD", None)
            _load_dotenv(env_file)
            self.assertEqual(os.environ.get("TEST_PT_PORT"), "465")
            self.assertEqual(os.environ.get("TEST_PT_PWD"), "Pass#123")
            os.environ.pop("TEST_PT_PORT", None)
            os.environ.pop("TEST_PT_PWD", None)

    def test_payroll_warnings_rounding_and_duplicate_emp_no(self):
        # 500 VND rounding difference is accepted without warning; duplicate Mã NV triggers warning (not error)
        r1 = _sample_row(STT="1", EmployeeNumber="TLEC.16", Name="Nguyễn Văn B", Email="nvb@example.com")
        r2 = _sample_row(STT="2", EmployeeNumber="TLEC.16", Name="Lê Văn C", Email="lvc@example.com")
        df = pd.DataFrame([r1, r2])
        is_valid, errors = validate_excel_data(df, REQUIRED_COLUMNS)
        self.assertTrue(is_valid, msg=errors)
        warnings = find_payroll_warnings(df)
        self.assertEqual(len(warnings), 1)
        self.assertIn("TLEC.16", warnings[0])

        bad_net_df = pd.DataFrame([_sample_row(NetPay=9000000)])
        self.assertTrue(any("Lệch thực lĩnh" in w for w in find_payroll_warnings(bad_net_df)))

    def test_create_payslip_pdf_unique_filenames_sanitization_and_encryption(self):
        r1 = pd.Series(_sample_row(STT="23", EmployeeNumber="../TLEC/16", Name="Nguyễn Văn B", PayrollPeriod="THÁNG 10:2026"))
        r2 = pd.Series(_sample_row(STT="24", EmployeeNumber="../TLEC/16", Name="Lê Văn C", PayrollPeriod="THÁNG 10:2026"))
        with tempfile.TemporaryDirectory() as tmpdir:
            p1 = Path(create_payslip_pdf(r1, output_dir=tmpdir))
            p2 = Path(create_payslip_pdf(r2, output_dir=tmpdir, pdf_password="secret"))
            self.assertNotEqual(p1.name, p2.name)
            self.assertTrue(p1.exists() and p2.exists())
            self.assertEqual(p1.parent.resolve(), Path(tmpdir).resolve())
            self.assertNotIn(b"/Encrypt", p1.read_bytes())
            self.assertIn(b"/Encrypt", p2.read_bytes())

    def test_template_workbook_validates_cleanly(self):
        template_path = Path(__file__).resolve().parent.parent / "templates" / "payroll_template.xlsx"
        df = load_excel_file(template_path)
        self.assertEqual(len(df), 3)
        is_valid, errors = validate_excel_data(df, REQUIRED_COLUMNS)
        self.assertTrue(is_valid, msg=f"Unexpected validation errors: {errors}")
        self.assertEqual(find_payroll_warnings(df), [])

    def test_smtp_ssl_vs_starttls_and_rfc5322_external_headers(self):
        with patch("utils.email_sender.smtplib.SMTP_SSL") as mock_ssl:
            open_smtp("mail.tranlecorp.com.vn", 465, secure=True, ehlo_domain="tranlecorp.com.vn")
            mock_ssl.assert_called_once_with(
                "mail.tranlecorp.com.vn", 465, local_hostname="tranlecorp.com.vn", timeout=15
            )

        with patch("utils.email_sender.smtplib.SMTP") as mock_tls:
            open_smtp("smtp.gmail.com", 587, secure=False, ehlo_domain="gmail.com")
            mock_tls.assert_called_once_with(
                "smtp.gmail.com", 587, local_hostname="gmail.com", timeout=15
            )
            mock_tls.return_value.starttls.assert_called_once()

        row = pd.Series(_sample_row())
        rand_pwd = generate_pdf_password(6)
        self.assertEqual(len(rand_pwd), 6)
        self.assertNotEqual(rand_pwd, generate_pdf_password(6))

        with tempfile.TemporaryDirectory() as tmpdir:
            pdf_path = create_payslip_pdf(row, output_dir=tmpdir, pdf_password=rand_pwd)
            sender = EmailSender(
                "smtp_login_user",
                "MockPass 2026",
                smtp_server="mail.tranlecorp.com.vn",
                smtp_port=465,
                smtp_secure=True,
                from_address="admin@tranlecorp.com.vn",
                sender_name="Phòng HCNS - Trần Lê",
            )
            self.assertEqual(sender.password, "MockPass 2026")
            sender.smtp = MagicMock()
            sender.smtp.send_message.return_value = {}

            ok, _, quota = sender.send_payslip(row, pdf_path, pdf_password=rand_pwd)
            self.assertTrue(ok)
            self.assertFalse(quota)

            sent_msg = sender.smtp.send_message.call_args[0][0]
            self.assertIn("admin@tranlecorp.com.vn", sent_msg["From"])
            self.assertEqual(sent_msg["Reply-To"], "admin@tranlecorp.com.vn")
            self.assertEqual(sent_msg["To"], "anh@tranlecorp.com.vn")
            self.assertIsNotNone(sent_msg["Date"])
            self.assertTrue(sent_msg["Message-ID"].endswith("@tranlecorp.com.vn>"))

            plain_part = sent_msg.get_body(preferencelist=("plain",)).get_content()
            html_part = sent_msg.get_body(preferencelist=("html",)).get_content()
            self.assertIn(rand_pwd, plain_part)
            self.assertIn(rand_pwd, html_part)

            # Verify test-email override routes ONLY to external Gmail recipient and reconnects on drop
            import smtplib as _smtplib
            sender.smtp.send_message.side_effect = [_smtplib.SMTPServerDisconnected("dropped"), {}]
            with patch.object(sender, "connect", return_value=(True, "ok")) as mock_reconn:
                ok_test, _, _ = sender.send_payslip(
                    row,
                    pdf_path,
                    pdf_password=rand_pwd,
                    to_override="qa.tester@gmail.com",
                    is_test=True,
                )
                self.assertTrue(ok_test)
                mock_reconn.assert_called_once()

            test_call = sender.smtp.send_message.call_args
            test_msg = test_call[0][0]
            self.assertEqual(test_msg["To"], "qa.tester@gmail.com")
            self.assertEqual(test_call[1]["from_addr"], "admin@tranlecorp.com.vn")
            self.assertEqual(test_call[1]["to_addrs"], ["qa.tester@gmail.com"])
            self.assertIn("(Bản kiểm tra)", test_msg["Subject"])


if __name__ == "__main__":
    unittest.main()
