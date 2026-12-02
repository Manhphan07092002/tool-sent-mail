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

from config.constants import (
    REQUIRED_COLUMNS,
    _load_dotenv,
    _parse_port,
    parse_company_config_bytes,
    resolve_runtime_dirs,
    resolve_smtp_endpoint,
    save_company_config_local,
)
from utils.email_sender import (
    EmailSender,
    open_smtp,
    run_custom_email_batch,
    run_payslip_batch,
    run_test_payslip_emails,
)
from utils.excel_handler import list_excel_sheets, load_contact_roster, load_excel_file
from utils.history_store import (
    delete_company_contacts,
    delete_history_records,
    export_db_bytes,
    get_db_stats,
    get_sent_emails_for_period,
    init_db,
    list_activity_types,
    list_history_periods,
    list_known_contacts,
    log_activity,
    query_activity_logs,
    query_history,
    record_sent,
    snapshot_db_bytes,
    unlock_history_records,
    update_company_contacts,
    upsert_company_contacts,
)
from utils.pdf_generator import (
    create_payslip_pdf,
    create_summary_excel_bytes,
    create_summary_pdf,
    generate_pdf_password,
)
from utils.temp_storage import build_zip_bytes, cleanup_temp_dir, make_temp_dir
from utils.validators import (
    audit_payroll_rows,
    dedupe_contacts,
    parse_manual_emails,
    validate_excel_data,
)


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
        self.assertEqual(df.loc[0, "EmployerInsurance"], 1720000)
        self.assertAlmostEqual(df.loc[0, "TaxableIncome"], 10860000.0, places=2)
        self.assertAlmostEqual(df.loc[0, "PersonalIncomeTax"], 660000.0, places=2)
        self.assertEqual(df.loc[0, "NetPay"], 33500000)
        self.assertTrue(audit_payroll_rows(df).empty)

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
        audit = audit_payroll_rows(df)
        self.assertEqual(set(audit["Category"].tolist()), {"Trùng Mã NV"})
        self.assertEqual(set(audit["EmployeeNumber"].tolist()), {"TLEC.16"})

        bad_net_df = pd.DataFrame([_sample_row(NetPay=9000000)])
        self.assertIn("Lệch thực lĩnh", set(audit_payroll_rows(bad_net_df)["Category"].tolist()))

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

    def test_uniform_and_meal_allowance_display_zero_on_pdf(self):
        from reportlab.pdfgen import canvas as rl_canvas

        row = pd.Series(_sample_row(UniformAllowance=400000, MealAllowance=1200000))
        drawn_left = []
        drawn_right = []
        orig_left = rl_canvas.Canvas.drawString
        orig_right = rl_canvas.Canvas.drawRightString

        def spy_left(self_c, x, y, text, *args, **kwargs):
            drawn_left.append((round(y, 1), text))
            return orig_left(self_c, x, y, text, *args, **kwargs)

        def spy_right(self_c, x, y, text, *args, **kwargs):
            drawn_right.append((round(x, 1), round(y, 1), text))
            return orig_right(self_c, x, y, text, *args, **kwargs)

        with tempfile.TemporaryDirectory() as tmpdir:
            with patch.object(rl_canvas.Canvas, "drawString", spy_left), patch.object(
                rl_canvas.Canvas, "drawRightString", spy_right
            ):
                create_payslip_pdf(row, output_dir=tmpdir)

        # Earnings table right-aligned amounts sit on the left half of A4 landscape (x < 450)
        earn_right_by_y = {y_val: txt for x_val, y_val, txt in drawn_right if x_val < 450}

        uniform_rows = [y for y, txt in drawn_left if "Hỗ trợ Trang phục" in txt]
        meal_rows = [y for y, txt in drawn_left if "Hỗ trợ Ăn ca" in txt]
        self.assertEqual(len(uniform_rows), 1)
        self.assertEqual(len(meal_rows), 1)
        self.assertEqual(earn_right_by_y[uniform_rows[0]], "0")
        self.assertEqual(earn_right_by_y[meal_rows[0]], "0")
        all_right_texts = [txt for _, _, txt in drawn_right]
        self.assertNotIn("(400,000)", all_right_texts)
        self.assertNotIn("(1,200,000)", all_right_texts)

    def test_template_workbook_validates_cleanly(self):
        template_path = Path(__file__).resolve().parent.parent / "templates" / "payroll_template.xlsx"
        df = load_excel_file(template_path)
        self.assertEqual(len(df), 3)
        is_valid, errors = validate_excel_data(df, REQUIRED_COLUMNS)
        self.assertTrue(is_valid, msg=f"Unexpected validation errors: {errors}")
        self.assertTrue(audit_payroll_rows(df).empty)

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

            # Verify custom monthly note is escaped in HTML and present in plain text
            sender.smtp.send_message.side_effect = None
            sender.smtp.send_message.return_value = {}
            ok_note, _, _ = sender.send_payslip(
                row,
                pdf_path,
                pdf_password=rand_pwd,
                custom_note="Phản hồi trước 05/11 <script>x</script>",
            )
            self.assertTrue(ok_note)
            note_msg = sender.smtp.send_message.call_args[0][0]
            self.assertIn("Phản hồi trước 05/11", note_msg.get_body(preferencelist=("plain",)).get_content())
            html_note = note_msg.get_body(preferencelist=("html",)).get_content()
            self.assertIn("&lt;script&gt;x&lt;/script&gt;", html_note)
            self.assertNotIn("<script>x</script>", html_note)

    def test_history_store_and_summary_pdf_and_print_note(self):
        r1 = _sample_row(STT="1", Department="Ban giám đốc", Note="Chính thức từ 27/10", PrintNote=True, EmployerInsurance=1354500)
        r2 = _sample_row(STT="2", EmployeeNumber="TLEC.02", Name="Lê Văn B", Department="Phòng Kỹ thuật", Email="lvb@example.com", EmployerInsurance=1354500)
        df = pd.DataFrame([r1, r2])

        with tempfile.TemporaryDirectory() as tmpdir:
            tmp = Path(tmpdir)
            emp_pdf = Path(create_payslip_pdf(df.iloc[0], output_dir=tmpdir))
            sum_pdf = Path(create_summary_pdf(df, output_path=str(tmp / "summary.pdf")))
            self.assertTrue(emp_pdf.exists() and emp_pdf.stat().st_size > 1000)
            self.assertTrue(sum_pdf.exists() and sum_pdf.stat().st_size > 1000)

            db_file = tmp / "test_history.db"
            self.assertEqual(get_sent_emails_for_period("THÁNG 10/2026", db_path=db_file), set())
            record_sent("THÁNG 10/2026", "TLEC.01", "Nguyễn Văn Ánh", "ANH@tranlecorp.com.vn", 10339000, "K9P4M2", db_path=db_file)
            self.assertEqual(get_sent_emails_for_period("THÁNG 10/2026", db_path=db_file), {"anh@tranlecorp.com.vn"})
            self.assertEqual(get_sent_emails_for_period("THÁNG 11/2026", db_path=db_file), set())

            hist = query_history("Ánh", db_path=db_file)
            self.assertEqual(len(hist), 1)
            self.assertEqual(hist.loc[0, "pdf_password"], "K9P4M2")

    def test_batch_quota_exceeded_preserves_remaining_rows_for_retry(self):
        rows = [
            _sample_row(STT="1", EmployeeNumber="TLEC.01", Name="Người 1", Email="n1@example.com", Department="Phòng Kỹ thuật & Thi công Dự án Điện Mặt Trời"),
            _sample_row(STT="2", EmployeeNumber="TLEC.02", Name="Người 2", Email="n2@example.com"),
            _sample_row(STT="3", EmployeeNumber="TLEC.03", Name="Người 3", Email="n3@example.com"),
        ]
        df = pd.DataFrame(rows, index=[10, 20, 30])

        with tempfile.TemporaryDirectory() as tmpdir:
            tmp = Path(tmpdir)
            db_file = tmp / "quota_history.db"
            sum_pdf = Path(create_summary_pdf(df, output_path=str(tmp / "long_dept_sum.pdf")))
            self.assertTrue(sum_pdf.exists() and sum_pdf.stat().st_size > 1000)

            mock_sender = MagicMock()
            mock_sender.connect.return_value = (True, "OK")
            mock_sender.send_payslip.side_effect = [
                (True, "Đã gửi", False),
                (False, "VƯỢT HẠN MỨC", True),
            ]

            res1, hit_quota, err1 = run_payslip_batch(
                df,
                dry_run=False,
                use_random_password=True,
                custom_note="Thông báo tháng 10",
                send_delay_sec=0.0,
                pdf_output_dir=str(tmp / "pdfs"),
                company_config={"company_name": "Trần Lê"},
                logo_path="",  # empty logo_path must not resolve to '.' directory
                email_sender=mock_sender,
                db_path=db_file,
            )
            self.assertEqual(err1, "")
            self.assertTrue(hit_quota)
            self.assertEqual(len(res1), 3)
            self.assertEqual([r["Status"] for r in res1], ["Đã gửi", "Vượt hạn mức", "Vượt hạn mức"])
            self.assertEqual([r["_row_idx"] for r in res1], [10, 20, 30])
            self.assertEqual(get_sent_emails_for_period("THÁNG 10/2026", db_path=db_file), {"n1@example.com"})
            mock_sender.disconnect.assert_called_once()

            # Simulate 1-click Retry on failed / quota-exceeded rows (both index 20 and 30)
            res_df = pd.DataFrame(res1)
            retry_idx = res_df.loc[res_df["Status"].isin(["Thất bại", "Lỗi", "Vượt hạn mức"]), "_row_idx"].tolist()
            self.assertEqual(retry_idx, [20, 30])

            mock_retry_sender = MagicMock()
            mock_retry_sender.connect.return_value = (True, "OK")
            mock_retry_sender.send_payslip.return_value = (True, "Đã gửi bù", False)

            res2, hit_quota2, err2 = run_payslip_batch(
                df.loc[retry_idx],
                dry_run=False,
                use_random_password=True,
                custom_note="Thông báo tháng 10",
                send_delay_sec=0.0,
                pdf_output_dir=str(tmp / "pdfs"),
                company_config={"company_name": "Trần Lê"},
                logo_path="",
                email_sender=mock_retry_sender,
                db_path=db_file,
            )
            self.assertEqual(err2, "")
            self.assertFalse(hit_quota2)
            self.assertEqual([r["Status"] for r in res2], ["Đã gửi", "Đã gửi"])
            self.assertEqual(
                get_sent_emails_for_period("THÁNG 10/2026", db_path=db_file),
                {"n1@example.com", "n2@example.com", "n3@example.com"},
            )

    def test_resolve_runtime_dirs_source_vs_frozen_onedir(self):
        import sys as _sys

        src_bundle, src_app = resolve_runtime_dirs()
        expected_root = Path(__file__).resolve().parent.parent
        self.assertEqual(src_bundle, expected_root)
        self.assertEqual(src_app, expected_root)

        with tempfile.TemporaryDirectory() as tmpdir:
            dist_dir = Path(tmpdir) / "PayslipAutomation"
            internal_dir = dist_dir / "_internal"
            internal_dir.mkdir(parents=True)
            fake_exe = dist_dir / "PayslipAutomation.exe"
            fake_exe.write_bytes(b"MZ")

            with patch.object(_sys, "frozen", True, create=True), patch.object(
                _sys, "_MEIPASS", str(internal_dir), create=True
            ), patch.object(_sys, "executable", str(fake_exe)):
                frozen_bundle, frozen_app = resolve_runtime_dirs()
                self.assertEqual(frozen_bundle, internal_dir.resolve())
                self.assertEqual(frozen_app, dist_dir.resolve())

            # Antivirus locking probe on unlink() must still treat writable directory as writable
            from config.constants import _is_dir_writable

            orig_unlink = Path.unlink
            with patch.object(Path, "unlink", side_effect=PermissionError("AV lock")):
                self.assertTrue(_is_dir_writable(dist_dir))
            for leftover in dist_dir.glob(".write_probe_*"):
                orig_unlink(leftover, missing_ok=True)

            # Read-only install folder (e.g. C:\Program Files) falls back to LOCALAPPDATA\PayslipAutomation
            local_appdata = Path(tmpdir) / "LocalAppData"
            with patch.object(_sys, "frozen", True, create=True), patch.object(
                _sys, "_MEIPASS", str(internal_dir), create=True
            ), patch.object(_sys, "executable", str(fake_exe)), patch(
                "config.constants._is_dir_writable", return_value=False
            ), patch.dict(os.environ, {"LOCALAPPDATA": str(local_appdata)}):
                ro_bundle, ro_app = resolve_runtime_dirs()
                self.assertEqual(ro_bundle, internal_dir.resolve())
                self.assertEqual(ro_app, (local_appdata / "PayslipAutomation").resolve())
                self.assertTrue(ro_app.is_dir())

    def test_multisheet_excel_detection_and_sheet_loading(self):
        wb = openpyxl.Workbook()
        ws_cover = wb.active
        ws_cover.title = "Bia_HuongDan"
        ws_cover.append(["Tài liệu hướng dẫn nội bộ"])

        ws_t10 = wb.create_sheet("Thang_10")
        r_t10 = _sample_row(PayrollPeriod="THÁNG 10/2026", Name="Nhân Sự T10")
        ws_t10.append(list(r_t10.keys()))
        ws_t10.append(list(r_t10.values()))

        ws_t11 = wb.create_sheet("Thang_11")
        r_t11 = _sample_row(PayrollPeriod="THÁNG 11/2026", Name="Nhân Sự T11")
        ws_t11.append(list(r_t11.keys()))
        ws_t11.append(list(r_t11.values()))

        ws_hidden = wb.create_sheet("Nhap_An")
        ws_hidden.sheet_state = "hidden"

        # Active sheet is cover -> auto-picks latest payroll sheet (Thang_11)
        wb.active = ws_cover
        buf1 = io.BytesIO()
        wb.save(buf1)
        sheets, default_sh = list_excel_sheets(buf1.getvalue(), file_name="luong_nam.xlsx")
        self.assertEqual(sheets, ["Bia_HuongDan", "Thang_10", "Thang_11"])
        self.assertEqual(default_sh, "Thang_11")

        # Active sheet is Thang_10 -> honors active payroll sheet
        wb.active = ws_t10
        buf2 = io.BytesIO()
        wb.save(buf2)
        _, default_sh2 = list_excel_sheets(buf2.getvalue(), file_name="luong_nam.xlsx")
        self.assertEqual(default_sh2, "Thang_10")

        df_t10 = load_excel_file(buf2.getvalue(), sheet_name="Thang_10")
        df_t11 = load_excel_file(buf2.getvalue(), sheet_name="Thang_11")
        self.assertEqual(df_t10.loc[0, "Name"], "Nhân Sự T10")
        self.assertEqual(df_t11.loc[0, "Name"], "Nhân Sự T11")

    def test_smart_payroll_audit_anomalies(self):
        r_over_days = _sample_row(EmployeeNumber="TLEC.10", Email="e1@example.com", WorkDays=26.0, StandardDays=24.5)
        r_zero_days = _sample_row(EmployeeNumber="TLEC.11", Email="e2@example.com", WorkDays=0.0, MainSalary=5000000)
        r_bad_ins = _sample_row(
            EmployeeNumber="TLEC.12",
            Email="e3@example.com",
            InsuranceSalary=8000000,
            TotalInsurance=500000,
            TotalDeductions=500000,
            NetPay=10500000,
        )
        df = pd.DataFrame([r_over_days, r_zero_days, r_bad_ins])
        audit_df = audit_payroll_rows(df)
        cats = set(audit_df["Category"].tolist())
        self.assertIn("Vượt công chuẩn", cats)
        self.assertIn("Công = 0 có lương", cats)
        self.assertIn("Lệch trích BHXH", cats)
        self.assertEqual(set(audit_df["row_idx"].tolist()), {0, 1, 2})

    def test_pdf_long_text_fitting_and_summary_excel_export(self):
        from reportlab.pdfbase import pdfmetrics as rl_metrics
        from reportlab.pdfgen import canvas as rl_canvas

        long_dept = "Phòng Kỹ thuật & Thi công Dự án Điện Mặt Trời Công Nghiệp Miền Trung"
        long_pos = "Kỹ sư Giám sát Trưởng Hiện Trường Cao Cấp"
        row = pd.Series(_sample_row(Department=long_dept, Position=long_pos, EmployerInsurance=1354500))

        drawn_left_table_widths = []
        orig_draw = rl_canvas.Canvas.drawString

        def spy_draw(self_c, x, y, text, *args, **kwargs):
            if 170 < x < 200 and y > 380:
                w = rl_metrics.stringWidth(text, self_c._fontname, self_c._fontsize)
                drawn_left_table_widths.append(x + w)
            return orig_draw(self_c, x, y, text, *args, **kwargs)

        with tempfile.TemporaryDirectory() as tmpdir:
            with patch.object(rl_canvas.Canvas, "drawString", spy_draw):
                create_payslip_pdf(row, output_dir=tmpdir)

        # Midpoint of A4 landscape (841.89 / 2 = 420.94); fitted text must never cross mid_x
        self.assertTrue(drawn_left_table_widths)
        for right_edge in drawn_left_table_widths:
            self.assertLess(right_edge, 420.0)

        xlsx_bytes = create_summary_excel_bytes(pd.DataFrame([row]))
        wb = openpyxl.load_workbook(io.BytesIO(xlsx_bytes), data_only=True)
        ws = wb["TongHopQuyLuong"]
        flat_vals = [cell for r in ws.iter_rows(values_only=True) for cell in r if cell is not None]
        self.assertIn("TỔNG CỘNG TOÀN CÔNG TY", flat_vals)

    def test_history_normalization_unicode_search_unlock_and_config_save(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            tmp = Path(tmpdir)
            db_file = tmp / "norm_hist.db"
            record_sent("THÁNG 10/2026", "TLEC.01", "Nguyễn Văn Ánh", "anh@tranlecorp.com.vn", 10339000, "P12345", db_path=db_file)
            record_sent("THÁNG 11/2026", "TLEC.02", "Trần Thị Bình", "binh@tranlecorp.com.vn", 9265000, "Q67890", db_path=db_file)

            # Case and extra whitespace differences still match period key
            self.assertEqual(get_sent_emails_for_period("tháng  10/2026", db_path=db_file), {"anh@tranlecorp.com.vn"})
            self.assertEqual(list_history_periods(db_path=db_file), ["THÁNG 11/2026", "THÁNG 10/2026"])

            # Lowercase Vietnamese search matches uppercase accented 'Ánh'
            found = query_history("ánh", db_path=db_file, include_id=True)
            self.assertEqual(len(found), 1)
            rec_id = int(found.loc[0, "id"])

            unlocked = unlock_history_records([rec_id], db_path=db_file)
            self.assertEqual(unlocked, 1)
            self.assertEqual(get_sent_emails_for_period("THÁNG 10/2026", db_path=db_file), set())
            self.assertTrue(export_db_bytes(db_file).startswith(b"SQLite format 3"))

            # Config save & parse round-trip
            cfg_path = tmp / "company_config.json"
            saved_cfg = {
                "company_name": "CÔNG TY TRẦN LÊ",
                "company_address": "Đà Nẵng",
                "footer_text": "Chân trang thử nghiệm",
                "document_id": "BM-01",
                "effectivity_date": "01/12/2026",
                "smtp_server": "mail.tranlecorp.com.vn",
                "smtp_port": 465,
                "smtp_secure": True,
                "smtp_email": "hr@tranlecorp.com.vn",
                "smtp_password": "Secret#Password",
                "smtp_from": "hr@tranlecorp.com.vn",
            }
            save_company_config_local(saved_cfg, cfg_path)
            ok, loaded_cfg, _ = parse_company_config_bytes(cfg_path.read_bytes())
            self.assertTrue(ok)
            self.assertEqual(loaded_cfg["company_name"], "CÔNG TY TRẦN LÊ")
            self.assertEqual(loaded_cfg["smtp_password"], "Secret#Password")

    def test_streamlit_app_boots_cleanly_without_blocking_smtp_call(self):
        from streamlit.testing.v1 import AppTest

        app_file = str(Path(__file__).resolve().parent.parent / "app.py")
        with tempfile.TemporaryDirectory() as tmpdir:
            temp_db = Path(tmpdir) / "boot_test.db"
            record_sent(
                "THÁNG 10/2026", "TLEC.01", "Nguyễn Văn Ánh", "anh@tranlecorp.com.vn", 10339000, "K9P4M2", db_path=temp_db
            )
            log_activity("Nạp bảng lương", "Nạp file mẫu — 3 nhân sự", payroll_period="THÁNG 10/2026", db_path=temp_db)
            with patch("utils.history_store.DEFAULT_DB_PATH", temp_db), patch(
                "utils.validators.test_smtp_connection", side_effect=AssertionError("Must not block startup!")
            ):
                at = AppTest.from_file(app_file, default_timeout=15)
                at.run()
                self.assertEqual(len(at.exception), 0, msg=f"AppTest exceptions: {at.exception}")
                self.assertGreaterEqual(len(at.tabs), 4)
                self.assertTrue(temp_db.is_file())
                # Exercise password reveal branch in Tab 3
                reveal_toggles = [t for t in at.toggle if "Hiện Mật khẩu PDF" in t.label]
                self.assertEqual(len(reveal_toggles), 1)
                reveal_toggles[0].set_value(True).run()
                self.assertEqual(len(at.exception), 0, msg=f"AppTest reveal exceptions: {at.exception}")

    def test_launcher_port_file_reuse_and_proxy_bypass(self):
        from http.server import BaseHTTPRequestHandler, HTTPServer
        import threading
        import launcher

        class _HealthHandler(BaseHTTPRequestHandler):
            def do_GET(self):
                self.send_response(200)
                self.end_headers()
                self.wfile.write(b"ok")

            def log_message(self, *args):
                pass

        srv = HTTPServer(("127.0.0.1", 0), _HealthHandler)
        srv_port = srv.server_address[1]
        t = threading.Thread(target=srv.handle_request, daemon=True)
        t.start()
        try:
            # Even with a broken HTTP_PROXY set, _is_streamlit_alive connects directly to 127.0.0.1
            with patch.dict(os.environ, {"HTTP_PROXY": "http://127.0.0.1:1", "http_proxy": "http://127.0.0.1:1"}):
                self.assertTrue(launcher._is_streamlit_alive(srv_port))
        finally:
            srv.server_close()

        with tempfile.TemporaryDirectory() as tmpdir:
            port_file = Path(tmpdir) / ".server_port"

            # No .server_port -> never hijacks unrelated service on 8501
            self.assertIsNone(launcher._read_active_instance_port(port_file))

            # Active port 8502 -> reused cleanly
            launcher._register_port_file(port_file, 8502)
            with patch.object(launcher, "_is_streamlit_alive", side_effect=lambda p: p == 8502):
                self.assertEqual(launcher._read_active_instance_port(port_file), 8502)

            # Stale port file after crash -> auto-deleted and returns None
            with patch.object(launcher, "_is_streamlit_alive", return_value=False):
                self.assertIsNone(launcher._read_active_instance_port(port_file))
                self.assertFalse(port_file.exists())

    def test_sidebar_account_switching_and_persistence(self):
        from streamlit.testing.v1 import AppTest
        import config.constants as _const

        self.assertEqual(resolve_smtp_endpoint("ketoan@tranlecorp.com.vn"), ("mail.tranlecorp.com.vn", 465, True))
        self.assertEqual(resolve_smtp_endpoint("hr.test@gmail.com"), ("smtp.gmail.com", 587, False))
        self.assertEqual(resolve_smtp_endpoint("user@outlook.com"), ("smtp.office365.com", 587, False))
        self.assertEqual(
            resolve_smtp_endpoint("hr@customcorp.vn", "mail.customcorp.vn", 465, True),
            ("mail.customcorp.vn", 465, True),
        )
        self.assertEqual(
            resolve_smtp_endpoint("back@tranlecorp.com.vn", "smtp.gmail.com", 587, False),
            ("mail.tranlecorp.com.vn", 465, True),
        )

        # Explicit JSON user without from_address must not inherit .env's SMTP_FROM_ADDRESS
        with patch.object(_const, "SMTP_FROM_ADDRESS", "admin@tranlecorp.com.vn"):
            ok, parsed, _ = parse_company_config_bytes(
                b'{"smtp": {"user": "ketoan@tranlecorp.com.vn", "password": "NewPass#1"}}'
            )
            self.assertTrue(ok)
            self.assertEqual(parsed["smtp_from"], "ketoan@tranlecorp.com.vn")

        app_file = str(Path(__file__).resolve().parent.parent / "app.py")
        with tempfile.TemporaryDirectory() as tmpdir:
            temp_cfg = Path(tmpdir) / "company_config.json"
            temp_db = Path(tmpdir) / "sidebar_test.db"
            save_company_config_local(
                {
                    "company_name": "CÔNG TY TRẦN LÊ",
                    "smtp_server": "mail.tranlecorp.com.vn",
                    "smtp_port": 465,
                    "smtp_secure": True,
                    "smtp_email": "admin@tranlecorp.com.vn",
                    "smtp_password": "OldPassword",
                    "smtp_from": "admin@tranlecorp.com.vn",
                },
                temp_cfg,
            )

            with patch("utils.history_store.DEFAULT_DB_PATH", temp_db), patch.object(
                _const, "LOCAL_CONFIG_PATH", temp_cfg
            ), patch.object(
                _const, "SMTP_USER", "admin@tranlecorp.com.vn"
            ), patch.object(_const, "SMTP_PASSWORD", "EnvPassword"):
                at = AppTest.from_file(app_file, default_timeout=15)
                at.run()
                self.assertEqual(at.session_state["smtp_email"], "admin@tranlecorp.com.vn")

                # Click "🔑 Đổi tài khoản / Mật khẩu" in sidebar settings
                switch_btns = [b for b in at.sidebar.button if "Đổi tài khoản" in b.label]
                self.assertEqual(len(switch_btns), 1)
                switch_btns[0].click().run()
                self.assertTrue(at.session_state["editing_smtp"])

                # 1) Wrong password -> error shown, existing account & file preserved
                with patch("utils.validators.test_smtp_connection", return_value=(False, "Sai mật khẩu")):
                    at.sidebar.text_input[0].set_value("ketoan@tranlecorp.com.vn")
                    at.sidebar.text_input[1].set_value("wrong-pass")
                    login_btns = [b for b in at.sidebar.button if "Đăng nhập" in b.label]
                    login_btns[0].click().run()
                    self.assertEqual(at.session_state["smtp_email"], "admin@tranlecorp.com.vn")
                    self.assertTrue(at.session_state["editing_smtp"])

                # 2) Valid Gmail account -> updates email, password, From, host/port & saves to disk
                with patch("utils.validators.test_smtp_connection", return_value=(True, "Kết nối thành công")) as m_smtp:
                    at.sidebar.text_input[0].set_value("hr.test@gmail.com")
                    at.sidebar.text_input[1].set_value("abcd efgh ijkl mnop")
                    login_btns = [b for b in at.sidebar.button if "Đăng nhập" in b.label]
                    login_btns[0].click().run()
                    m_smtp.assert_called_once_with(
                        "hr.test@gmail.com",
                        "abcd efgh ijkl mnop",
                        "smtp.gmail.com",
                        587,
                        False,
                        "hr.test@gmail.com",
                    )

                self.assertEqual(at.session_state["smtp_email"], "hr.test@gmail.com")
                self.assertEqual(at.session_state["smtp_from"], "hr.test@gmail.com")
                self.assertEqual(at.session_state["smtp_server"], "smtp.gmail.com")
                self.assertEqual(at.session_state["smtp_port"], 587)
                self.assertFalse(at.session_state["smtp_secure"])
                self.assertEqual(at.session_state["smtp_state"], "verified")

                # 3) Fresh app session reloads saved account instead of reverting to .env SMTP_USER
                at_reloaded = AppTest.from_file(app_file, default_timeout=15)
                at_reloaded.run()
                self.assertEqual(at_reloaded.session_state["smtp_email"], "hr.test@gmail.com")
                self.assertEqual(at_reloaded.session_state["smtp_from"], "hr.test@gmail.com")

                # 4) Clicking "Xóa cấu hình" wipes password on disk and stays logged out across reload
                clear_btns = [b for b in at_reloaded.sidebar.button if b.label == "Xóa cấu hình"]
                self.assertEqual(len(clear_btns), 1)
                clear_btns[0].click().run()
                self.assertFalse(at_reloaded.session_state["config_loaded"])
                self.assertNotIn("abcd efgh ijkl mnop", temp_cfg.read_text(encoding="utf-8"))

                at_after_logout = AppTest.from_file(app_file, default_timeout=15)
                at_after_logout.run()
                self.assertFalse(at_after_logout.session_state["config_loaded"])
                self.assertEqual(at_after_logout.session_state["smtp_email"], "")

                # Verify SMTP login/fail actions were recorded in SQLite activity_logs
                act_logs = query_activity_logs(db_path=temp_db)
                self.assertGreaterEqual(len(act_logs), 2)

    def test_sqlite_dry_run_test_passwords_activity_logs_and_non_destructive_unlock(self):
        import sqlite3

        with tempfile.TemporaryDirectory(ignore_cleanup_errors=True) as tmpdir:
            tmp = Path(tmpdir)
            db_file = tmp / "full_sqlite.db"

            # 1) Simulate legacy DB without dispatch_mode/status/detail and verify auto-migration
            from contextlib import closing

            with closing(sqlite3.connect(db_file)) as conn, conn:
                conn.execute(
                    """
                    CREATE TABLE send_history (
                        id INTEGER PRIMARY KEY AUTOINCREMENT,
                        payroll_period TEXT NOT NULL,
                        emp_no TEXT NOT NULL,
                        name TEXT NOT NULL,
                        email TEXT NOT NULL,
                        net_pay REAL NOT NULL,
                        pdf_password TEXT NOT NULL,
                        sent_at TEXT NOT NULL
                    )
                    """
                )
                conn.execute(
                    "INSERT INTO send_history (payroll_period, emp_no, name, email, net_pay, pdf_password, sent_at) "
                    "VALUES ('THÁNG 09/2026', 'TLEC.01', 'Nguyễn Văn Ánh', 'anh@tranlecorp.com.vn', 10000000, 'OLD999', '2026-09-30 10:00:00')"
                )
            init_db(db_file)
            self.assertEqual(get_sent_emails_for_period("THÁNG 09/2026", db_path=db_file), {"anh@tranlecorp.com.vn"})

            # 2) Dry-run PDF generation saves random 6-char PDF password without blocking live send
            df = pd.DataFrame([_sample_row(PayrollPeriod="THÁNG 12/2026")])
            res_dry, _, err_dry = run_payslip_batch(
                df,
                dry_run=True,
                use_random_password=True,
                custom_note="",
                send_delay_sec=0.0,
                pdf_output_dir=str(tmp / "dry_pdfs"),
                company_config={"company_name": "Trần Lê"},
                db_path=db_file,
            )
            self.assertEqual(err_dry, "")
            dry_pwd = res_dry[0]["PDFPassword"]
            self.assertEqual(len(dry_pwd), 6)
            self.assertEqual(get_sent_emails_for_period("THÁNG 12/2026", db_path=db_file), set())

            dry_hist = query_history(mode="dry_run", period="THÁNG 12/2026", db_path=db_file)
            self.assertEqual(len(dry_hist), 1)
            self.assertEqual(dry_hist.loc[0, "pdf_password"], dry_pwd)
            self.assertEqual(dry_hist.loc[0, "status"], "Đã tạo PDF")

            # 3) Test email send saves password without blocking live send
            record_sent(
                "THÁNG 12/2026",
                "TLEC.01",
                "Nguyễn Văn Ánh",
                "qa.tester@gmail.com",
                10339000,
                "TST123",
                db_path=db_file,
                dispatch_mode="test",
                status="Đã gửi",
                detail="Phiếu mẫu gửi thử",
            )
            self.assertEqual(get_sent_emails_for_period("THÁNG 12/2026", db_path=db_file), set())

            # 4) Live send locks duplicate-send; non-destructive unlock frees resend while preserving password!
            record_sent(
                "THÁNG 12/2026",
                "TLEC.01",
                "Nguyễn Văn Ánh",
                "anh@tranlecorp.com.vn",
                10339000,
                "LIV777",
                db_path=db_file,
                dispatch_mode="live",
                status="Đã gửi",
            )
            self.assertEqual(get_sent_emails_for_period("THÁNG 12/2026", db_path=db_file), {"anh@tranlecorp.com.vn"})

            live_rows = query_history("Nguyen Van Anh", mode="live", period="THÁNG 12/2026", db_path=db_file, include_id=True)
            self.assertEqual(len(live_rows), 1)
            live_id = int(live_rows.loc[0, "id"])

            unlocked = unlock_history_records([live_id], db_path=db_file)
            self.assertEqual(unlocked, 1)
            self.assertEqual(get_sent_emails_for_period("THÁNG 12/2026", db_path=db_file), set())

            # Old password is STILL preserved in history after unlock!
            after_unlock = query_history("Nguyen Van Anh", mode="live", period="THÁNG 12/2026", db_path=db_file)
            self.assertEqual(len(after_unlock), 1)
            self.assertEqual(after_unlock.loc[0, "pdf_password"], "LIV777")
            self.assertIn("Đã gỡ khóa", after_unlock.loc[0, "status"])

            # 5) Usage activity logs & DB stats
            log_activity("Xuất PDF chạy thử", "Xuất 1 file PDF chạy thử", payroll_period="THÁNG 12/2026", db_path=db_file)
            log_activity("Xuất báo cáo BGĐ", "Tải PDF Báo cáo Tổng hợp", payroll_period="THÁNG 12/2026", db_path=db_file)
            self.assertEqual(list_activity_types(db_path=db_file), ["Xuất PDF chạy thử", "Xuất báo cáo BGĐ"])
            self.assertEqual(len(query_activity_logs("bao cao bgd", db_path=db_file)), 1)

            stats = get_db_stats(db_path=db_file)
            self.assertEqual(stats["total_records"], 4)
            self.assertEqual(stats["live_sent_count"], 1)  # only THÁNG 09 remains locked live
            self.assertEqual(stats["password_count"], 4)
            self.assertEqual(stats["activity_count"], 2)

            # 6) Safe SQLite online backup snapshot produces an intact restorable DB
            snap_bytes = snapshot_db_bytes(db_file)
            restored_db = tmp / "restored.db"
            restored_db.write_bytes(snap_bytes)
            restored_stats = get_db_stats(restored_db)
            self.assertEqual(restored_stats["total_records"], 4)
            self.assertEqual(restored_stats["activity_count"], 2)

            # 7) DB lock after email sent must preserve Status='Đã gửi' and PDFPassword (no duplicate resend)
            mock_sender = MagicMock()
            mock_sender.connect.return_value = (True, "OK")
            mock_sender.send_payslip.return_value = (True, "Đã gửi tới anh@tranlecorp.com.vn", False)
            with patch("utils.email_sender.record_sent", side_effect=sqlite3.OperationalError("database is locked")):
                res_lock, _, err_lock = run_payslip_batch(
                    df,
                    dry_run=False,
                    use_random_password=True,
                    custom_note="",
                    send_delay_sec=0.0,
                    pdf_output_dir=str(tmp / "lock_pdfs"),
                    company_config={"company_name": "Trần Lê"},
                    email_sender=mock_sender,
                    db_path=db_file,
                )
            self.assertEqual(err_lock, "")
            self.assertEqual(res_lock[0]["Status"], "Đã gửi")
            self.assertEqual(len(res_lock[0]["PDFPassword"]), 6)
            self.assertIn("Lỗi ghi CSDL", res_lock[0]["Message"])

    def test_custom_broadcast_email_tokens_attachments_quota_and_contacts(self):
        sender = EmailSender("admin@tranlecorp.com.vn", "pw", "mail.tranlecorp.com.vn", 465, True)
        sender.smtp = MagicMock()
        sender.smtp.send_message.return_value = {}

        ok, msg, hit_q = sender.send_custom_email(
            to_email="an@example.com",
            recipient_name="Nguyễn Văn An",
            subject="Thông báo nghỉ lễ — {name}",
            header_title="THÔNG BÁO NỘI BỘ CHO {name}",
            body_text="Kính gửi {name},\n\nVui lòng xem <file> đính kèm.\nEmail: {email}",
            attachments=[("Lich_Nghi.txt", b"Nghi 30/4")],
        )
        self.assertTrue(ok, msg)
        self.assertFalse(hit_q)
        sent_msg = sender.smtp.send_message.call_args[0][0]
        self.assertEqual(sent_msg["Subject"], "Thông báo nghỉ lễ — Nguyễn Văn An")
        html_part = sent_msg.get_body(preferencelist=("html",)).get_content()
        self.assertIn("THÔNG BÁO NỘI BỘ CHO Nguyễn Văn An", html_part)
        self.assertIn("&lt;file&gt;", html_part)
        self.assertNotIn("<file>", html_part)
        self.assertEqual([att.get_filename() for att in sent_msg.iter_attachments()], ["Lich_Nghi.txt"])

        # Batch quota-exceeded must preserve remaining company recipients for retry
        batch_sender = EmailSender("admin@tranlecorp.com.vn", "pw", "mail.tranlecorp.com.vn", 465, True)
        batch_sender.connect = MagicMock(return_value=(True, "OK"))
        batch_sender.disconnect = MagicMock()
        batch_sender.send_custom_email = MagicMock(side_effect=[
            (True, "Đã gửi tới u1@example.com", False),
            (False, "VƯỢT HẠN MỨC", True),
        ])
        res, hit_q2, conn_err = run_custom_email_batch(
            [
                {"Name": "U1", "Email": "u1@example.com"},
                {"Name": "U2", "Email": "u2@example.com"},
                {"Name": "U3", "Email": "u3@example.com"},
            ],
            subject="Test",
            header_title="Header",
            body_text="Body",
            send_delay_sec=0.0,
            email_sender=batch_sender,
        )
        self.assertEqual(conn_err, "")
        self.assertTrue(hit_q2)
        self.assertEqual([r["Status"] for r in res], ["Đã gửi", "Vượt hạn mức", "Vượt hạn mức"])
        batch_sender.disconnect.assert_called_once()

        with tempfile.TemporaryDirectory() as tmpdir:
            db_file = Path(tmpdir) / "contacts.db"
            record_sent("T10", "TLEC.01", "Nguyễn Văn An", "an@tranlecorp.com.vn", 1000, db_path=db_file)
            record_sent("T11", "TLEC.01", "Nguyễn Văn An", "AN@tranlecorp.com.vn", 2000, db_path=db_file)
            contacts = list_known_contacts(db_path=db_file)
            self.assertEqual(len(contacts), 1)
            self.assertEqual(contacts.loc[0, "Name"], "Nguyễn Văn An")

            # Persistent company_contacts CRUD: Add -> Edit -> Delete
            added = upsert_company_contacts([
                {"EmployeeNumber": "TLEC.01", "Name": "Nguyễn Văn An", "Department": "Kỹ thuật", "Email": "an@tranlecorp.com.vn"},
                {"EmployeeNumber": "TLEC.02", "Name": "Trần Thị Bình", "Department": "HCNS", "Email": "binh@tranlecorp.com.vn"},
            ], db_path=db_file)
            self.assertEqual(added, 2)
            dir_df = list_known_contacts(db_path=db_file)
            self.assertEqual(len(dir_df), 2)

            first_id = int(dir_df.loc[0, "id"])
            second_id = int(dir_df.loc[1, "id"])
            upd = update_company_contacts([{
                "id": first_id,
                "EmployeeNumber": "TLEC.01",
                "Name": "Nguyễn Văn An (Sửa)",
                "Department": "Ban Giám đốc",
                "Email": "an.new@tranlecorp.com.vn",
            }], db_path=db_file)
            self.assertEqual(upd, 1)
            dir_after_edit = list_known_contacts(db_path=db_file)
            self.assertEqual(dir_after_edit.loc[0, "Email"], "an.new@tranlecorp.com.vn")
            self.assertEqual(dir_after_edit.loc[0, "Name"], "Nguyễn Văn An (Sửa)")

            del_n = delete_company_contacts([second_id], db_path=db_file)
            self.assertEqual(del_n, 1)
            dir_after_del = list_known_contacts(db_path=db_file)
            self.assertEqual(len(dir_after_del), 1)
            self.assertEqual(dir_after_del.loc[0, "id"], first_id)

        # Newlines in Name inside Subject must be sanitized (no EmailMessage ValueError)
        ok_nl, msg_nl, _ = sender.send_custom_email(
            to_email="nl@example.com",
            recipient_name="Trần Văn\nBình",
            subject="Thông báo — {name}",
            header_title="Header",
            body_text="Xin chào {name}",
        )
        self.assertTrue(ok_nl, msg_nl)
        self.assertEqual(sender.smtp.send_message.call_args[0][0]["Subject"], "Thông báo — Trần Văn Bình")

        # Per-recipient exception must not crash subsequent recipients in run_custom_email_batch
        iso_sender = EmailSender("admin@tranlecorp.com.vn", "pw", "mail.tranlecorp.com.vn", 465, True)
        iso_sender.connect = MagicMock(return_value=(True, "OK"))
        iso_sender.disconnect = MagicMock()
        iso_sender.send_custom_email = MagicMock(side_effect=[
            RuntimeError("unexpected attachment failure"),
            (True, "Đã gửi tới r2@example.com", False),
        ])
        iso_res, _, iso_err = run_custom_email_batch(
            [{"Name": "R1", "Email": "r1@example.com"}, {"Name": "R2", "Email": "r2@example.com"}],
            subject="Subj",
            header_title="Hdr",
            body_text="Body",
            send_delay_sec=0.0,
            email_sender=iso_sender,
        )
        self.assertEqual(iso_err, "")
        self.assertEqual([r["Status"] for r in iso_res], ["Lỗi", "Đã gửi"])

        # load_contact_roster handles both Tran Le Excel workbooks and simple Vietnamese semicolon CSVs
        tpl_bytes = Path("templates/payroll_template.xlsx").read_bytes()
        r_xlsx = load_contact_roster(tpl_bytes, "Bang_luong_test.xlsx")
        self.assertEqual(len(r_xlsx), 3)
        self.assertIn("Nguyễn Văn An", r_xlsx["Name"].tolist())

        csv_bytes = "Họ tên;Bộ phận;Email\nLê Thị Hoa;Phòng HCNS;hoa@tranlecorp.com.vn\n".encode("utf-8-sig")
        r_csv = load_contact_roster(csv_bytes, "contacts.csv")
        self.assertEqual(len(r_csv), 1)
        self.assertEqual(r_csv.loc[0, "Name"], "Lê Thị Hoa")
        self.assertEqual(r_csv.loc[0, "Email"], "hoa@tranlecorp.com.vn")

    def test_extracted_temp_storage_contacts_and_test_email_runner(self):
        import zipfile

        valid, invalid = parse_manual_emails("a@tranlecorp.com.vn, bad-mail; B@GMAIL.COM\n")
        self.assertEqual([r["Email"] for r in valid], ["a@tranlecorp.com.vn", "B@GMAIL.COM"])
        self.assertEqual(invalid, ["bad-mail"])

        deduped = dedupe_contacts([
            {"Name": "", "Email": "A@tranlecorp.com.vn"},
            {"Name": "Duplicate", "Email": "a@tranlecorp.com.vn"},
            {"Name": "Invalid", "Email": "not-an-email"},
        ])
        self.assertEqual(len(deduped), 1)
        self.assertEqual(deduped[0]["Name"], "A")
        self.assertEqual(deduped[0]["_row_idx"], 0)

        td = make_temp_dir()
        self.assertTrue(Path(td).is_dir())
        sample_pdf = Path(td) / "sample.pdf"
        sample_pdf.write_bytes(b"%PDF-1.4\n")
        z_bytes = build_zip_bytes([sample_pdf, Path(td) / "missing.pdf"])
        with zipfile.ZipFile(io.BytesIO(z_bytes)) as zf:
            self.assertEqual(zf.namelist(), ["sample.pdf"])
        cleanup_temp_dir(td)
        self.assertFalse(Path(td).exists())

        df = pd.DataFrame([_sample_row(PayrollPeriod="THÁNG 11/2026")])
        fail_sender = MagicMock()
        fail_sender.connect.return_value = (False, "Auth failed")
        outcomes_err, ok_err, _, err_msg = run_test_payslip_emails(
            df, [(1, 0, "qa@example.com")],
            use_random_password=True,
            custom_note="",
            logo_path=None,
            company_config={"company_name": "Trần Lê"},
            email_sender=fail_sender,
        )
        self.assertEqual(outcomes_err, [])
        self.assertEqual(ok_err, 0)
        self.assertEqual(err_msg, "Auth failed")

        with tempfile.TemporaryDirectory() as tmpdir:
            db_file = Path(tmpdir) / "test_mail.db"
            ok_sender = MagicMock()
            ok_sender.connect.return_value = (True, "OK")
            ok_sender.send_payslip.return_value = (True, "Sent", False)
            outcomes, ok_cnt, targets, conn_err = run_test_payslip_emails(
                df, [(1, 0, "qa@example.com")],
                use_random_password=True,
                custom_note="Kiểm tra",
                logo_path=None,
                company_config={"company_name": "Trần Lê"},
                email_sender=ok_sender,
                db_path=db_file,
            )
            self.assertEqual(conn_err, "")
            self.assertEqual(ok_cnt, 1)
            self.assertEqual(targets, ["qa@example.com"])
            self.assertEqual(len(outcomes[0]["test_pwd"]), 6)
            ok_sender.disconnect.assert_called_once()
            hist = query_history(mode="test", period="THÁNG 11/2026", db_path=db_file)
            self.assertEqual(len(hist), 1)
            self.assertEqual(hist.loc[0, "email"], "qa@example.com")

            # Per-row exception in test email runner must not abort subsequent test jobs
            iso_sender = MagicMock()
            iso_sender.connect.return_value = (True, "OK")
            iso_sender.send_payslip.side_effect = [
                RuntimeError("pdf attach crash"),
                (True, "Sent 2", False),
            ]
            iso_outcomes, iso_ok, iso_targets, iso_err = run_test_payslip_emails(
                df, [(1, 0, "fail@example.com"), (2, 0, "ok2@example.com")],
                use_random_password=True,
                custom_note="",
                logo_path=None,
                company_config={"company_name": "Trần Lê"},
                email_sender=iso_sender,
                db_path=db_file,
            )
            self.assertEqual(iso_err, "")
            self.assertEqual(iso_ok, 1)
            self.assertEqual(iso_targets, ["fail@example.com", "ok2@example.com"])
            self.assertFalse(iso_outcomes[0]["send_ok"])
            self.assertIn("pdf attach crash", iso_outcomes[0]["send_msg"])
            self.assertTrue(iso_outcomes[1]["send_ok"])
            iso_sender.disconnect.assert_called_once()


class LauncherLifecycleTests(unittest.TestCase):
    def test_configure_console_redirects_none_streams_in_gui_mode(self):
        import sys
        import launcher

        with tempfile.TemporaryDirectory() as tmpdir:
            tmp_path = Path(tmpdir)
            orig_log = launcher._LOG_STREAM
            try:
                with patch.object(sys, "stdout", None), patch.object(sys, "stderr", None):
                    launcher._configure_console_utf8(log_dir=tmp_path)
                    self.assertIsNotNone(sys.stdout)
                    self.assertIsNotNone(sys.stderr)
                    print("silent-mode-check")
                    sys.stdout.flush()
            finally:
                if launcher._LOG_STREAM is not None and launcher._LOG_STREAM is not orig_log:
                    try:
                        launcher._LOG_STREAM.close()
                    except Exception:
                        pass
                launcher._LOG_STREAM = orig_log

            log_file = tmp_path / "launcher.log"
            self.assertTrue(log_file.is_file())
            self.assertIn("silent-mode-check", log_file.read_text(encoding="utf-8"))

    def test_open_when_ready_survives_edge_relaunch_and_waits_for_sessions(self):
        import launcher

        with tempfile.TemporaryDirectory() as tmpdir:
            port_file = Path(tmpdir) / ".server_port"
            port_file.write_text("8512", encoding="utf-8")
            fake_proc = MagicMock()
            # Simulate: waiting for browser -> connected -> brief F5 refresh (0) -> reconnected (1) -> closed (0, 0, 0)
            session_counts = iter([0, 1, 0, 1, 0, 0, 0])

            orig_wait = launcher._wait_for_ui_close
            with (
                patch.object(launcher, "_is_streamlit_alive", return_value=True),
                patch.object(launcher, "_find_edge_executable", return_value=r"C:\Edge\msedge.exe"),
                patch.object(launcher.subprocess, "Popen", return_value=fake_proc) as popen_mock,
                patch.object(launcher, "_active_session_count", side_effect=lambda: next(session_counts, 0)),
                patch.object(
                    launcher,
                    "_wait_for_ui_close",
                    wraps=lambda: orig_wait(
                        connect_timeout_sec=1.0,
                        disconnect_grace_sec=0.02,
                        poll_interval_sec=0.01,
                    ),
                ) as wait_mock,
                patch.object(launcher, "_shutdown_server") as shutdown_mock,
            ):
                launcher._open_when_ready(8512, True, port_file, auto_exit=True)

            popen_args = popen_mock.call_args[0][0]
            self.assertEqual(popen_args[0], r"C:\Edge\msedge.exe")
            self.assertIn("--app=http://127.0.0.1:8512", popen_args)
            self.assertTrue(any(arg.startswith("--user-data-dir=") for arg in popen_args))
            self.assertIn("--disable-background-mode", popen_args)
            fake_proc.wait.assert_not_called()
            wait_mock.assert_called_once()
            shutdown_mock.assert_called_once_with(port_file, 8512)

            launcher._cleanup_port_file(port_file, 9999)
            self.assertTrue(port_file.is_file())
            launcher._cleanup_port_file(port_file, 8512)
            self.assertFalse(port_file.exists())

    def test_launcher_keeps_heavy_imports_lazy_for_fast_startup(self):
        import subprocess
        import sys

        out = subprocess.check_output(
            [
                sys.executable,
                "-c",
                "import sys, launcher; "
                "heavy = [m for m in ('streamlit', 'pandas', 'pyarrow', 'openpyxl', 'reportlab', 'PIL') if m in sys.modules]; "
                "print(','.join(heavy))",
            ],
            text=True,
        ).strip()
        self.assertEqual(out, "")


class AuditRegressionTests(unittest.TestCase):
    def test_deliver_message_quota_vs_user_unknown(self):
        import smtplib
        from email.message import EmailMessage

        sender = EmailSender("hr@example.com", "secret", smtp_server="smtp.example.com", smtp_port=465, smtp_secure=True)
        msg = EmailMessage()

        with patch.object(sender, "_send_with_retry", side_effect=smtplib.SMTPDataError(554, b"5.4.5 Daily user sending quota exceeded")):
            ok, detail, quota = sender._deliver_message(msg, "a@example.com")
            self.assertFalse(ok)
            self.assertTrue(quota)
            self.assertIn("VƯỢT HẠN MỨC", detail)

        with patch.object(sender, "_send_with_retry", side_effect=smtplib.SMTPDataError(550, b"5.1.1 User unknown")):
            ok, detail, quota = sender._deliver_message(msg, "bad@example.com")
            self.assertFalse(ok)
            self.assertFalse(quota)
            self.assertIn("550", detail)

        with patch.object(sender, "_send_with_retry", side_effect=smtplib.SMTPRecipientsRefused({"bad@example.com": (550, b"5.1.1 User unknown")})):
            ok, _, quota = sender._deliver_message(msg, "bad@example.com")
            self.assertFalse(ok)
            self.assertFalse(quota)

    def test_case_insensitive_duplicate_email_and_nan_netpay_record(self):
        from utils.validators import validate_excel_data

        dup_df = pd.DataFrame([
            {
                "EmployeeNumber": "NV01", "Name": "Nguyễn A", "Email": "User@TranLe.vn",
                "WorkDays": 26, "BaseSalary": 10000000, "GrossIncome": 10000000,
                "TotalDeductions": 0, "NetPay": 10000000,
            },
            {
                "EmployeeNumber": "NV02", "Name": "Nguyễn B", "Email": " user@tranle.vn ",
                "WorkDays": 26, "BaseSalary": 10000000, "GrossIncome": 10000000,
                "TotalDeductions": 0, "NetPay": 10000000,
            },
        ])
        ok, errs = validate_excel_data(dup_df, REQUIRED_COLUMNS)
        self.assertFalse(ok)
        self.assertTrue(any("Trùng địa chỉ email" in e for e in errs))

        with tempfile.TemporaryDirectory() as tmpdir:
            db_file = Path(tmpdir) / "nan_netpay.db"
            batch_df = pd.DataFrame([{
                "PayrollPeriod": "THÁNG 12/2026",
                "EmployeeNumber": "NV99",
                "Name": "Test NaN",
                "Department": "IT",
                "Position": "Dev",
                "Email": "nan@example.com",
                "WorkDays": 26.0,
                "BaseSalary": 0.0,
                "GrossIncome": 0.0,
                "TotalInsurance": 0.0,
                "PersonalIncomeTax": 0.0,
                "TotalDeductions": 0.0,
                "NetPay": float("nan"),
                "PrintNote": False,
                "Note": "",
            }])
            fake_sender = MagicMock()
            fake_sender.connect.return_value = (True, "OK")
            fake_sender.send_payslip.return_value = (True, "Sent", False)
            res_list, quota_hit, err_msg = run_payslip_batch(
                batch_df,
                dry_run=True,
                use_random_password=True,
                custom_note="",
                send_delay_sec=0.0,
                pdf_output_dir=tmpdir,
                company_config={"company_name": "Trần Lê"},
                logo_path=None,
                email_sender=fake_sender,
                db_path=db_file,
            )
            self.assertEqual(err_msg, "")
            self.assertFalse(quota_hit)
            self.assertNotIn("Lỗi ghi CSDL", res_list[0]["Message"])
            hist = query_history(mode="dry_run", period="THÁNG 12/2026", db_path=db_file)
            self.assertEqual(len(hist), 1)
            self.assertEqual(float(hist.loc[0, "net_pay"]), 0.0)

    def test_vietnamese_float_contact_roster_no_emp_no_and_zip_dedupe(self):
        from utils.excel_handler import _to_float
        from utils.temp_storage import build_zip_bytes
        import zipfile

        self.assertEqual(_to_float("15.000.000"), 15000000.0)
        self.assertEqual(_to_float("10.5"), 10.5)

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "DanhBa"
        ws.append(["Họ và tên", "Phòng ban", "Email"])
        ws.append(["Trần Văn A", "Kinh doanh", "a@tranlecorp.com.vn"])
        ws.append(["Lê Thị B", "Kế toán", "b@tranlecorp.com.vn"])
        bio = io.BytesIO()
        wb.save(bio)
        roster = load_contact_roster(bio.getvalue(), "contacts.xlsx")
        self.assertEqual(len(roster), 2)
        self.assertEqual(roster["Email"].tolist(), ["a@tranlecorp.com.vn", "b@tranlecorp.com.vn"])
        self.assertEqual(roster["Department"].tolist(), ["Kinh doanh", "Kế toán"])

        with tempfile.TemporaryDirectory() as tmpdir:
            d1 = Path(tmpdir) / "sub1"
            d2 = Path(tmpdir) / "sub2"
            d1.mkdir()
            d2.mkdir()
            p1 = d1 / "NV01.pdf"
            p2 = d2 / "NV01.pdf"
            p1.write_bytes(b"%PDF-1.4 A")
            p2.write_bytes(b"%PDF-1.4 B")
            zbytes = build_zip_bytes([p1, p2])
            with zipfile.ZipFile(io.BytesIO(zbytes)) as zf:
                self.assertEqual(sorted(zf.namelist()), ["NV01.pdf", "NV01_2.pdf"])
                self.assertEqual(zf.read("NV01.pdf"), b"%PDF-1.4 A")
                self.assertEqual(zf.read("NV01_2.pdf"), b"%PDF-1.4 B")

    def test_dpapi_config_roundtrip_and_frozen_cache_modules(self):
        import importlib
        import inspect
        import ui.cache
        import ui.icons
        import ui.styles

        with tempfile.TemporaryDirectory() as tmpdir:
            cfg_path = Path(tmpdir) / "company_config.json"
            secret_pwd = "TopSecret!2026#"
            save_company_config_local(
                {
                    "company_name": "Trần Lê",
                    "company_address": "Đà Nẵng",
                    "footer_text": "Bảo mật",
                    "document_id": "BM-01",
                    "effectivity_date": "01/01/2026",
                    "smtp_email": "hr@tranlecorp.com.vn",
                    "smtp_password": secret_pwd,
                    "smtp_server": "mail.tranlecorp.com.vn",
                    "smtp_port": 465,
                    "smtp_secure": True,
                },
                target_path=cfg_path,
            )
            disk_text = cfg_path.read_text(encoding="utf-8")
            if os.name == "nt":
                self.assertNotIn(secret_pwd, disk_text)
                self.assertIn("dpapi:", disk_text)
            ok, parsed, msg = parse_company_config_bytes(cfg_path.read_bytes())
            self.assertTrue(ok, msg)
            self.assertEqual(parsed["smtp_password"], secret_pwd)

        with patch.object(inspect, "getsource", side_effect=OSError("could not get source code")):
            importlib.reload(ui.icons)
            importlib.reload(ui.cache)
            importlib.reload(ui.styles)
            self.assertIn("rocket-lunch", ui.icons.UICONS)
            self.assertTrue(callable(ui.cache.cached_known_contacts))
            self.assertTrue(callable(ui.styles.inject_corporate_theme))
            self.assertTrue(callable(ui.styles.logo_data_uri))

    def test_default_contacts_seed_once_on_fresh_db_and_respect_deletes(self):
        from utils.history_store import DEFAULT_CONTACTS_PATH, seed_default_contacts

        self.assertTrue(DEFAULT_CONTACTS_PATH.is_file())
        with tempfile.TemporaryDirectory() as tmpdir:
            db_file = Path(tmpdir) / "fresh_pc.db"
            seeded = seed_default_contacts(db_path=db_file)
            self.assertGreaterEqual(seeded, 38)
            roster = list_known_contacts(db_path=db_file)
            self.assertEqual(len(roster), seeded)
            self.assertIn("xuantt@tranlecorp.com.vn", roster["Email"].tolist())

            # Second seed call is idempotent, even if user deletes all contacts later
            self.assertEqual(seed_default_contacts(db_path=db_file), 0)
            delete_company_contacts(roster["id"].tolist(), db_path=db_file)
            self.assertEqual(len(list_known_contacts(db_path=db_file)), 0)
            self.assertEqual(seed_default_contacts(db_path=db_file), 0)
            self.assertEqual(len(list_known_contacts(db_path=db_file)), 0)


if __name__ == "__main__":
    unittest.main()
