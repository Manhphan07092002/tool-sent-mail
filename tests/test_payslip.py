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
    unlock_history_records,
    update_company_contacts,
    upsert_company_contacts,
    vn_matches,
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
        import ssl

        with patch("utils.email_sender.smtplib.SMTP_SSL") as mock_ssl:
            open_smtp("mail.tranlecorp.com.vn", 465, secure=True, ehlo_domain="tranlecorp.com.vn")
            self.assertEqual(mock_ssl.call_count, 1)
            ssl_args, ssl_kwargs = mock_ssl.call_args
            self.assertEqual(ssl_args, ("mail.tranlecorp.com.vn", 465))
            self.assertEqual(ssl_kwargs["local_hostname"], "tranlecorp.com.vn")
            self.assertEqual(ssl_kwargs["timeout"], 15)
            self.assertEqual(ssl_kwargs["context"].verify_mode, ssl.CERT_REQUIRED)
            self.assertTrue(ssl_kwargs["context"].check_hostname)

        with patch("utils.email_sender.smtplib.SMTP") as mock_tls:
            open_smtp("smtp.gmail.com", 587, secure=False, ehlo_domain="gmail.com")
            mock_tls.assert_called_once_with(
                "smtp.gmail.com", 587, local_hostname="gmail.com", timeout=15
            )
            self.assertEqual(mock_tls.return_value.starttls.call_count, 1)
            tls_ctx = mock_tls.return_value.starttls.call_args.kwargs["context"]
            self.assertEqual(tls_ctx.verify_mode, ssl.CERT_REQUIRED)
            self.assertTrue(tls_ctx.check_hostname)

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
            snap_bytes = export_db_bytes(db_file)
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
        import socket
        import ssl
        from email.message import EmailMessage
        from utils.email_sender import format_smtp_connect_error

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
            self.assertIn("không tồn tại", detail)
            self.assertIn("550", detail)

        with patch.object(
            sender,
            "_send_with_retry",
            side_effect=smtplib.SMTPRecipientsRefused({"thienndd@tranlecorp.com.vn": (550, b"No Such User Here")}),
        ):
            ok, detail, quota = sender._deliver_message(msg, "thienndd@tranlecorp.com.vn")
            self.assertFalse(ok)
            self.assertFalse(quota)
            self.assertEqual(
                detail,
                "Hộp thư 'thienndd@tranlecorp.com.vn' không tồn tại trên máy chủ mail (mã 550: No Such User Here)",
            )

        # Recipient inbox full ("blocks limit exceeded") must NOT falsely trigger sender quota halt
        with patch.object(
            sender,
            "_send_with_retry",
            side_effect=smtplib.SMTPRecipientsRefused({"full@tranlecorp.com.vn": (552, b"5.2.2 Mailbox is full / blocks limit exceeded")}),
        ):
            ok, detail, quota = sender._deliver_message(msg, "full@tranlecorp.com.vn")
            self.assertFalse(ok)
            self.assertFalse(quota)
            self.assertIn("đã đầy bộ nhớ", detail)

        with patch.object(
            sender,
            "_send_with_retry",
            side_effect=smtplib.SMTPRecipientsRefused({"bad@domain.invalid": (550, b"Unrouteable address")}),
        ):
            ok, detail, quota = sender._deliver_message(msg, "bad@domain.invalid")
            self.assertFalse(ok)
            self.assertFalse(quota)
            self.assertIn("Tên miền email người nhận", detail)

        # Partial/dict refused return path AND words containing "rate"/"limit" ("corporate", "Hop count limit") must NOT trigger quota halt
        with patch.object(
            sender,
            "_send_with_retry",
            return_value={"tuanqq@tranlecorp.com.vn": (550, b"No Such User Here")},
        ):
            ok, detail, quota = sender._deliver_message(msg, "tuanqq@tranlecorp.com.vn")
            self.assertFalse(ok)
            self.assertFalse(quota)
            self.assertIn("không tồn tại", detail)

        for non_quota_err in (
            smtplib.SMTPRecipientsRefused({"ext@partner.vn": (550, b"5.7.1 Rejected by corporate mail policy")}),
            smtplib.SMTPDataError(550, b"5.4.6 Hop count limit exceeded"),
        ):
            with patch.object(sender, "_send_with_retry", side_effect=non_quota_err):
                ok, detail, quota = sender._deliver_message(msg, "ext@partner.vn")
                self.assertFalse(ok)
                self.assertFalse(quota, msg=f"False quota trigger on: {detail}")

        # open_smtp closes TCP socket if starttls fails; connect() closes any previous session first
        with patch("utils.email_sender.smtplib.SMTP") as mock_plain_smtp:
            mock_plain_smtp.return_value.starttls.side_effect = ssl.SSLError("TLS handshake failed")
            with self.assertRaises(ssl.SSLError):
                open_smtp("mail.tranlecorp.com.vn", 465, secure=False)
            mock_plain_smtp.return_value.close.assert_called_once()

        old_sock = MagicMock()
        sender.smtp = old_sock
        with patch("utils.email_sender.open_smtp") as mock_open:
            new_sock = MagicMock()
            mock_open.return_value = new_sock
            ok_c, _ = sender.connect()
            self.assertTrue(ok_c)
            old_sock.quit.assert_called_once()
            self.assertIs(sender.smtp, new_sock)

        self.assertIn("sai tài khoản hoặc mật khẩu", format_smtp_connect_error(smtplib.SMTPAuthenticationError(535, b"Incorrect authentication data"), "mail.tranlecorp.com.vn", 465))
        self.assertIn("Không tìm thấy máy chủ", format_smtp_connect_error(socket.gaierror(11001, "getaddrinfo failed"), "bad.host", 465))
        self.assertIn("SSL/TLS", format_smtp_connect_error(ssl.SSLError("WRONG_VERSION_NUMBER"), "mail.tranlecorp.com.vn", 587))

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
        import json
        from utils.history_store import seed_default_contacts

        with tempfile.TemporaryDirectory() as tmpdir:
            tmp = Path(tmpdir)
            db_file = tmp / "fresh_pc.db"
            missing_seed = tmp / "missing.json"
            self.assertEqual(seed_default_contacts(db_path=db_file, seed_path=missing_seed), 0)

            seed_file = tmp / "seed_contacts.json"
            seed_file.write_text(
                json.dumps(
                    [
                        {"EmployeeNumber": "TLEC.01", "Name": "Nguyễn Văn Mẫu", "Department": "Ban giám đốc", "Email": "mau1@example.com"},
                        {"EmployeeNumber": "TLEC.02", "Name": "Trần Thị Thử", "Department": "Phòng kế toán", "Email": "mau2@example.com"},
                    ],
                    ensure_ascii=False,
                ),
                encoding="utf-8",
            )
            seeded = seed_default_contacts(db_path=db_file, seed_path=seed_file)
            self.assertEqual(seeded, 2)
            roster = list_known_contacts(db_path=db_file)
            self.assertEqual(len(roster), 2)
            self.assertIn("mau1@example.com", roster["Email"].tolist())

            # Second seed call is idempotent, even if user deletes all contacts later
            self.assertEqual(seed_default_contacts(db_path=db_file, seed_path=seed_file), 0)
            delete_company_contacts(roster["id"].tolist(), db_path=db_file)
            self.assertEqual(len(list_known_contacts(db_path=db_file)), 0)
            self.assertEqual(seed_default_contacts(db_path=db_file, seed_path=seed_file), 0)
            self.assertEqual(len(list_known_contacts(db_path=db_file)), 0)

    def test_audit_fixes_numbers_period_config_logo_nan_pdf_temp_and_tab_sync(self):
        import config.constants as _const
        import launcher
        from ui.icons import build_uicons_css
        from utils.excel_handler import _to_float

        # 1) Formatted numbers & Vietnamese decimal commas (including 3-decimal work/OT days)
        self.assertEqual(_to_float("15,000,000"), 15000000.0)
        self.assertEqual(_to_float("15.000.000"), 15000000.0)
        self.assertEqual(_to_float("24,5"), 24.5)
        self.assertEqual(_to_float("1,5"), 1.5)
        self.assertEqual(_to_float("0,500"), 0.5)
        self.assertEqual(_to_float("0,375"), 0.375)
        self.assertEqual(_to_float("1234,567"), 1234.567)
        self.assertIsNone(_to_float(float("inf")))

        csv_text = (
            "CÔNG TY TRẦN LÊ;;;;;;;\n"
            ";;;Lương T11/2026;;;;\n"
            ";;;Ngày công tiêu chuẩn: 24,5;;;;\n"
            "STT;Mã NV;Họ và tên;Chức vụ;Email;Lương chính;Tổng thu nhập;Thực lĩnh Chuyển khoản\n"
            "1;TLEC.88;Trần Thanh Xuân;Giám đốc;xuan@example.com;15,000,000;16.500.000;15,500,000\n"
        )
        csv_buf = io.BytesIO(csv_text.encode("utf-8-sig"))
        csv_buf.name = "luong_t11.csv"
        df_csv = load_excel_file(csv_buf)
        self.assertEqual(df_csv.loc[0, "PayrollPeriod"], "Lương T11/2026")
        self.assertEqual(df_csv.loc[0, "StandardDays"], 24.5)
        self.assertEqual(df_csv.loc[0, "MainSalary"], 15000000.0)
        self.assertEqual(df_csv.loc[0, "GrossIncome"], 16500000.0)
        self.assertEqual(df_csv.loc[0, "NetPay"], 15500000.0)
        self.assertTrue(vn_matches(df_csv.loc[0, "Name"], "tran thanh xuan"))

        # Missing period is flagged by validator instead of silently inventing "Kỳ lương hiện tại"
        no_period_buf = io.BytesIO(
            "STT;Mã NV;Họ và tên;Chức vụ;Email;Lương chính;Tổng thu nhập;Thực lĩnh\n"
            "1;TLEC.01;A;NV;a@example.com;1000;1000;1000\n".encode("utf-8-sig")
        )
        no_period_buf.name = "no_period.csv"
        df_no_per = load_excel_file(no_period_buf)
        ok_np, errs_np = validate_excel_data(df_no_per, REQUIRED_COLUMNS)
        self.assertFalse(ok_np)
        self.assertTrue(any("PayrollPeriod" in e for e in errs_np))

        # 2) Password-less JSON config export/import round-trip + custom logo persistence + no .env password leak
        with tempfile.TemporaryDirectory() as tmpdir:
            tmp = Path(tmpdir)
            logo_file = tmp / "custom_logo_test.png"
            logo_file.write_bytes(Path(_const.DEFAULT_LOGO_PATH).read_bytes())
            with patch.object(_const, "APP_DIR", tmp), patch.object(
                _const, "SMTP_USER", "admin@tranlecorp.com.vn"
            ), patch.object(_const, "SMTP_PASSWORD", "AdminEnvSecret"):
                exported = _const.serialize_company_config_bytes(
                    {
                        "company_name": "CÔNG TY MỚI",
                        "company_logo_path": str(logo_file),
                        "smtp_server": "mail.tranlecorp.com.vn",
                        "smtp_port": 465,
                        "smtp_secure": True,
                        "smtp_email": "ketoan@tranlecorp.com.vn",
                        "smtp_password": "",
                    }
                )
                ok_cfg, parsed_cfg, _ = _const.parse_company_config_bytes(exported)
                self.assertTrue(ok_cfg)
                self.assertEqual(parsed_cfg["company_name"], "CÔNG TY MỚI")
                self.assertEqual(parsed_cfg["smtp_email"], "ketoan@tranlecorp.com.vn")
                self.assertEqual(parsed_cfg["smtp_password"], "")
                self.assertEqual(Path(parsed_cfg["company_logo_path"]).resolve(), logo_file.resolve())

                # Re-importing a password-less backup JSON for the same logged-in account preserves saved password
                import streamlit as _st
                import ui.state as _ui_state

                saved_cfg_path = tmp / "company_config.json"
                with patch.object(_const, "LOCAL_CONFIG_PATH", saved_cfg_path), patch.object(
                    _const, "SMTP_USER", ""
                ), patch.object(_const, "SMTP_PASSWORD", ""), patch(
                    "utils.validators.test_smtp_connection", return_value=(True, "OK")
                ), patch("utils.history_store.DEFAULT_DB_PATH", tmp / "cfg_act.db"), patch.object(_st, "rerun"):
                    _st.session_state["smtp_email"] = "ketoan@tranlecorp.com.vn"
                    _st.session_state["smtp_password"] = "KeToanSaved#2026"
                    fake_up = io.BytesIO(exported)
                    fake_up.name = "company_config.json"
                    _ui_state.handle_json_config_upload(fake_up, flash_ok_key="ok_k", flash_err_key="err_k")
                    self.assertEqual(_st.session_state["smtp_password"], "KeToanSaved#2026")
                    _, disk_parsed, _ = _const.parse_company_config_bytes(saved_cfg_path.read_bytes())
                    self.assertEqual(disk_parsed["smtp_password"], "KeToanSaved#2026")

            # 3) PDF generator handles NaN DependentsCount/NetPay AND corrupted logo without crashing
            nan_row = pd.Series(_sample_row(DependentsCount=float("nan"), NetPay=float("nan")))
            nan_pdf = Path(create_payslip_pdf(nan_row, output_dir=tmp, logo_path=str(logo_file)))
            self.assertTrue(nan_pdf.is_file() and nan_pdf.stat().st_size > 1000)

            bad_logo = tmp / "corrupted_logo.png"
            bad_logo.write_bytes(b"not-a-valid-png")
            fallback_pdf = Path(create_payslip_pdf(nan_row, output_dir=tmp / "bad_logo_out", logo_path=str(bad_logo)))
            self.assertTrue(fallback_pdf.is_file() and fallback_pdf.stat().st_size > 1000)
            fallback_sum = Path(create_summary_pdf(pd.DataFrame([nan_row]), output_path=str(tmp / "bad_sum.pdf"), logo_path=str(bad_logo)))
            self.assertTrue(fallback_sum.is_file() and fallback_sum.stat().st_size > 1000)

            # Outside-APP_DIR or non-image logo_path in JSON falls back safely to DEFAULT_LOGO_PATH
            with patch.object(_const, "APP_DIR", tmp):
                (tmp / "history.db").write_bytes(b"sqlite")
                ok_trav, cfg_trav, _ = _const.parse_company_config_bytes(
                    b'{"logo_path": "../outside.png", "smtp": {"user": "hr@abc.vn", "password": "", "logged_out": false}}'
                )
                self.assertTrue(ok_trav)
                self.assertEqual(cfg_trav["company_logo_path"], _const.DEFAULT_LOGO_PATH)
                self.assertEqual(cfg_trav["smtp_email"], "hr@abc.vn")
                ok_db_logo, cfg_db_logo, _ = _const.parse_company_config_bytes(b'{"logo_path": "history.db"}')
                self.assertTrue(ok_db_logo)
                self.assertEqual(cfg_db_logo["company_logo_path"], _const.DEFAULT_LOGO_PATH)

            # Direct record_sent coerces NaN net_pay to 0.0 without SQLite IntegrityError
            nan_db = tmp / "direct_nan.db"
            record_sent("THÁNG 11/2026", "TLEC.01", "A", "a@example.com", float("nan"), db_path=nan_db)
            self.assertEqual(float(query_history(db_path=nan_db).loc[0, "net_pay"]), 0.0)

            # 4) Launcher _shutdown_server cleans tracked temp dirs before os._exit
            tracked_td = Path(make_temp_dir())
            (tracked_td / "secret.pdf").write_bytes(b"%PDF-1.4")
            port_f = tmp / ".server_port"
            port_f.write_text("8599", encoding="utf-8")
            with patch.object(launcher.os, "_exit") as mock_exit:
                launcher._shutdown_server(port_f, 8599)
                mock_exit.assert_called_once_with(0)
            self.assertFalse(tracked_td.exists())
            self.assertFalse(port_f.exists())

            # 5) Directory Edit/Delete button text is not hidden by icon-only CSS
            css_txt = build_uicons_css()
            self.assertNotIn('[class*="st-key-bc_edit_"]', css_txt)
            self.assertNotIn('[class*="st-key-bc_del_"]', css_txt)
            self.assertIn(".st-key-bc_edit_sel_btn button::before", css_txt)

            # 6) UI buttons: Tab 2 "Đồng bộ thêm từ Tab 1" & Tab 1 Dry-Run Retry execute cleanly
            from streamlit.testing.v1 import AppTest

            db_sync = tmp / "sync_ui.db"
            upsert_company_contacts(
                [{"EmployeeNumber": "TLEC.01", "Name": "Cũ", "Department": "HCNS", "Email": "cu@example.com"}],
                db_path=db_sync,
            )

            def _sync_harness():
                import pandas as _pd
                import streamlit as _st
                from ui.state import PayrollContext, init_session_state
                from ui.tabs.broadcast_tab import render_broadcast_tab

                init_session_state()
                df_t1 = _pd.DataFrame(
                    [
                        {
                            "EmployeeNumber": "TLEC.99",
                            "Name": "Nhân Sự Mới",
                            "Department": "Kỹ thuật",
                            "Email": "moi@example.com",
                            "NetPay": 10000000.0,
                        }
                    ]
                )
                render_broadcast_tab(
                    PayrollContext(loaded_valid=True, working_df=df_t1, selected_df=df_t1, payroll_period="T11/2026")
                )

            with patch("utils.history_store.DEFAULT_DB_PATH", db_sync), patch.object(
                _const, "LOCAL_CONFIG_PATH", tmp / "no_cfg.json"
            ):
                at_sync = AppTest.from_function(_sync_harness, default_timeout=15)
                at_sync.run()
                at_sync.radio(key="bc_scope_radio").set_value("Gửi Toàn công ty").run()
                at_sync.button(key="bc_sync_tab1").click().run()
                self.assertEqual(len(at_sync.exception), 0, msg=f"Sync button exceptions: {at_sync.exception}")
                self.assertIn("moi@example.com", list_known_contacts(db_path=db_sync)["Email"].tolist())

            dry_out = tmp / "dry_retry_out"

            def _dry_retry_harness(row_dict, out_dir):
                import pandas as _pd
                import streamlit as _st
                from ui.state import init_session_state
                from ui.tabs.dispatch_tab import _render_batch_results

                init_session_state()
                if "seeded_retry" not in _st.session_state:
                    _st.session_state.seeded_retry = True
                    _st.session_state.df = _pd.DataFrame([row_dict])
                    _st.session_state.last_dry_run = True
                    _st.session_state.last_output_dir = out_dir
                    _st.session_state.processing_results = _pd.DataFrame(
                        [
                            {
                                "_row_idx": 0,
                                "Employee": "Nguyễn Văn Ánh",
                                "Email": "anh@tranlecorp.com.vn",
                                "PDFPassword": "",
                                "Status": "Lỗi",
                                "Message": "Locked file",
                                "PDF": None,
                            }
                        ]
                    )
                _render_batch_results("THÁNG 11/2026")

            with patch("utils.history_store.DEFAULT_DB_PATH", db_sync), patch.object(
                _const, "LOCAL_CONFIG_PATH", tmp / "no_cfg.json"
            ), patch("ui.cache.build_email_sender", side_effect=AssertionError("Dry-run retry must not build EmailSender!")):
                at_retry = AppTest.from_function(
                    _dry_retry_harness,
                    args=(_sample_row(PayrollPeriod="THÁNG 11/2026"), str(dry_out)),
                    default_timeout=15,
                )
                at_retry.run()
                self.assertIn("Xuất lại PDF", at_retry.button(key="t1_btn_retry").label)
                at_retry.button(key="t1_btn_retry").click().run()
                self.assertEqual(len(at_retry.exception), 0, msg=f"Dry-run retry exceptions: {at_retry.exception}")
                self.assertEqual(at_retry.session_state["processing_results"].loc[0, "Status"], "Đã tạo PDF")

    def test_edit_failed_email_resend_and_update_excel_preserving_formulas(self):
        from openpyxl.styles import Font
        from streamlit.testing.v1 import AppTest
        from utils.excel_handler import export_contacts_excel_bytes, update_payroll_emails_bytes
        from utils.history_store import replace_contact_email

        # 1) Multi-row Tran Le Excel with formula + merged header + bold email cell
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Thang_09"
        ws.append(["CÔNG TY CỔ PHẦN THIẾT BỊ ĐIỆN TRẦN LÊ"])
        ws.merge_cells("A1:E1")
        ws.append(["THÁNG 09/2026"])
        ws.append(["STT", "Mã NV", "Họ và tên", "Chức vụ", "Email", "Lương chính", "Tổng thu nhập", "Thực lĩnh Chuyển khoản"])
        ws.append([1, "TLEC.01", "Trần Thanh Xuân", "Giám đốc", "xuantt@tranlecorp.com.vn", 18000000, "=F4", 18000000])
        ws.append([2, "TLEC.34", "Nguyễn Đoàn Đức Thiện", "Kinh doanh", "thienndd@tranlecorp.com.vn", 9000000, "=F5", 9000000])
        ws["E5"].font = Font(bold=True, name="Arial")

        xbuf = io.BytesIO()
        wb.save(xbuf)
        orig_xlsx = xbuf.getvalue()

        xbuf_read = io.BytesIO(orig_xlsx)
        xbuf_read.name = "BangLuong_T09.xlsx"
        df_loaded = load_excel_file(xbuf_read, sheet_name="Thang_09")
        meta = dict(df_loaded.attrs["payroll_meta"])

        patched_xlsx = update_payroll_emails_bytes(
            orig_xlsx, "BangLuong_T09.xlsx", "Thang_09", meta, {1: "thien.fixed@gmail.com"}
        )
        wb_after = openpyxl.load_workbook(io.BytesIO(patched_xlsx), data_only=False)
        ws_after = wb_after["Thang_09"]
        self.assertEqual(ws_after["E5"].value, "thien.fixed@gmail.com")
        self.assertEqual(ws_after["G5"].value, "=F5")  # formula intact
        self.assertTrue(ws_after["E5"].font.bold)  # styling intact
        self.assertIn("A1:E1", [str(r) for r in ws_after.merged_cells.ranges])  # merged header intact
        wb_after.close()

        # 2) Semicolon CSV with blank lines patches exact row
        raw_csv = (
            "CÔNG TY TRẦN LÊ;;;;;;;\r\n"
            "\r\n"
            "THÁNG 09/2026;;;;;;;\r\n"
            "STT;Mã NV;Họ và tên;Chức vụ;Email;Lương chính;Tổng thu nhập;Thực lĩnh\r\n"
            "1;TLEC.36;Quan Quốc Tuấn;KD;tuanqq@tranlecorp.com.vn;9000000;9000000;9000000\r\n"
        ).encode("utf-8-sig")
        cbuf = io.BytesIO(raw_csv)
        cbuf.name = "luong.csv"
        cdf = load_excel_file(cbuf)
        patched_csv = update_payroll_emails_bytes(
            raw_csv, "luong.csv", "CSV", cdf.attrs["payroll_meta"], {0: "tuan.fixed@gmail.com"}
        )
        cbuf2 = io.BytesIO(patched_csv)
        cbuf2.name = "luong.csv"
        self.assertEqual(load_excel_file(cbuf2).loc[0, "Email"], "tuan.fixed@gmail.com")

        # 3) SQLite contact replacement (including UNIQUE collision safety) + directory Excel export
        with tempfile.TemporaryDirectory() as tmpdir:
            tmp = Path(tmpdir)
            db_f = tmp / "fix_mail.db"
            upsert_company_contacts(
                [
                    {"EmployeeNumber": "TLEC.01", "Name": "Trần Thanh Xuân", "Department": "BGĐ", "Email": "xuantt@tranlecorp.com.vn"},
                    {"EmployeeNumber": "TLEC.34", "Name": "Nguyễn Đoàn Đức Thiện", "Department": "HCM", "Email": "thienndd@tranlecorp.com.vn"},
                    {"EmployeeNumber": "TLEC.36", "Name": "Quan Quốc Tuấn", "Department": "HCM", "Email": "tuanqq@tranlecorp.com.vn"},
                ],
                db_path=db_f,
            )
            self.assertEqual(replace_contact_email("thienndd@tranlecorp.com.vn", "thien.fixed@gmail.com", db_path=db_f), 1)
            # Replacing with an already-existing email removes the stale duplicate without IntegrityError
            self.assertEqual(replace_contact_email("tuanqq@tranlecorp.com.vn", "thien.fixed@gmail.com", db_path=db_f), 1)
            known_df = list_known_contacts(db_path=db_f)
            self.assertEqual(sorted(known_df["Email"].tolist()), ["thien.fixed@gmail.com", "xuantt@tranlecorp.com.vn"])
            exported_dir = export_contacts_excel_bytes(known_df, "TRẦN LÊ")
            self.assertEqual(len(load_contact_roster(exported_dir, "danh_ba.xlsx")), 2)

            # 4) End-to-end UI flow in Tab 1: edit failed email -> click retry -> resends to new email & produces updated Excel
            upsert_company_contacts(
                [{"EmployeeNumber": "TLEC.34", "Name": "Nguyễn Đoàn Đức Thiện", "Department": "HCM", "Email": "thienndd@tranlecorp.com.vn"}],
                db_path=db_f,
            )
            df_init = pd.DataFrame([
                _sample_row(STT="1", EmployeeNumber="TLEC.01", Name="Trần Thanh Xuân", Email="xuantt@tranlecorp.com.vn", PayrollPeriod="THÁNG 09/2026"),
                _sample_row(STT="2", EmployeeNumber="TLEC.34", Name="Nguyễn Đoàn Đức Thiện", Email="thienndd@tranlecorp.com.vn", PayrollPeriod="THÁNG 09/2026"),
            ])

            def _live_fix_harness(init_df, raw_x, x_meta):
                import pandas as _pd
                import streamlit as _st
                from ui.state import init_session_state
                from ui.tabs.dispatch_tab import _render_batch_results

                init_session_state()
                if "seeded_live_fix" not in _st.session_state:
                    _st.session_state.seeded_live_fix = True
                    _st.session_state.df = init_df.copy()
                    _st.session_state.last_dry_run = False
                    _st.session_state.last_sheet_meta = x_meta
                    _st.session_state.active_raw_bytes = raw_x
                    _st.session_state.active_file_name = "BangLuong_T09.xlsx"
                    _st.session_state.active_sheet_name = "Thang_09"
                    _st.session_state.processing_results = _pd.DataFrame([
                        {
                            "_row_idx": 0,
                            "Employee": "Trần Thanh Xuân",
                            "Email": "xuantt@tranlecorp.com.vn",
                            "PDFPassword": "AAA111",
                            "Status": "Đã gửi",
                            "Message": "Đã gửi tới xuantt@tranlecorp.com.vn",
                            "PDF": None,
                        },
                        {
                            "_row_idx": 1,
                            "Employee": "Nguyễn Đoàn Đức Thiện",
                            "Email": "thienndd@tranlecorp.com.vn",
                            "PDFPassword": "BBB222",
                            "Status": "Thất bại",
                            "Message": "Hộp thư 'thienndd@tranlecorp.com.vn' không tồn tại trên máy chủ mail (mã 550: No Such User Here)",
                            "PDF": None,
                        },
                    ])
                _render_batch_results("THÁNG 09/2026")

            import config.constants as _const

            fake_sender = MagicMock()
            fake_sender.connect.return_value = (True, "OK")
            sent_to_addrs: list[str] = []

            def _fake_send_payslip(row_s, pdf_p, **kwargs):
                sent_to_addrs.append(row_s["Email"])
                return True, f"Đã gửi tới {row_s['Email']}", False

            fake_sender.send_payslip.side_effect = _fake_send_payslip

            with patch("utils.history_store.DEFAULT_DB_PATH", db_f), patch.object(
                _const, "LOCAL_CONFIG_PATH", tmp / "no_cfg.json"
            ), patch("ui.cache.build_email_sender", return_value=fake_sender):
                at_fix = AppTest.from_function(
                    _live_fix_harness,
                    args=(df_init, orig_xlsx, meta),
                    default_timeout=15,
                )
                at_fix.run()
                self.assertEqual(len(at_fix.exception), 0, msg=f"Init exceptions: {at_fix.exception}")

                # Edit failed email in data_editor and trigger rerun so button enters "Cập nhật 1 Email & Gửi lại"
                ed_payload = {
                    "edited_rows": {0: {"Email": "thien.new@tranlecorp.com.vn"}},
                    "added_rows": [],
                    "deleted_rows": [],
                }
                at_fix.session_state["t1_failed_editor_0_1"] = ed_payload
                at_fix.run()
                self.assertIn("Cập nhật 1 Email & Gửi lại", at_fix.button(key="t1_btn_retry").label)

                at_fix.session_state["t1_failed_editor_0_1"] = ed_payload
                at_fix.button(key="t1_btn_retry").click().run()
                self.assertEqual(len(at_fix.exception), 0, msg=f"Retry exceptions: {at_fix.exception}")
                self.assertEqual(sent_to_addrs, ["thien.new@tranlecorp.com.vn"])

                final_res = at_fix.session_state["processing_results"]
                self.assertEqual(final_res.loc[1, "Status"], "Đã gửi")
                self.assertEqual(final_res.loc[1, "Email"], "thien.new@tranlecorp.com.vn")

                # Patched Excel bytes in session_state contain the updated email while keeping formulas
                out_xlsx = at_fix.session_state["patched_payroll_bytes"]
                self.assertTrue(len(out_xlsx) > 500)
                wb_check = openpyxl.load_workbook(io.BytesIO(out_xlsx), data_only=False)
                self.assertEqual(wb_check["Thang_09"]["E5"].value, "thien.new@tranlecorp.com.vn")
                self.assertEqual(wb_check["Thang_09"]["G5"].value, "=F5")
                wb_check.close()

                # SQLite company_contacts was also updated automatically
                self.assertIn("thien.new@tranlecorp.com.vn", list_known_contacts(db_path=db_f)["Email"].tolist())
                self.assertNotIn("thienndd@tranlecorp.com.vn", list_known_contacts(db_path=db_f)["Email"].tolist())

            # 5) Tab 2 broadcast quota halt keeps distinct _row_idx, and unchecking a half-edited row does not block or overwrite it
            q_sender = MagicMock()
            q_sender.connect.return_value = (True, "OK")
            q_sender.send_custom_email.side_effect = [
                (False, "VƯỢT HẠN MỨC", True),
            ]
            bc_recs = [
                {"Name": "Người 1", "Email": "n1_old@tranlecorp.com.vn"},
                {"Name": "Người 2", "Email": "n2_stay@tranlecorp.com.vn"},
                {"Name": "Người 3", "Email": "n3_stay@tranlecorp.com.vn"},
            ]
            bc_out, bc_q, _ = run_custom_email_batch(
                bc_recs,
                subject="TB",
                header_title="HD",
                body_text="ND",
                send_delay_sec=0.0,
                email_sender=q_sender,
            )
            self.assertTrue(bc_q)
            self.assertEqual([r["_row_idx"] for r in bc_out], [0, 1, 2])

            def _bc_retry_harness(init_bc_list, init_recs):
                import pandas as _pd
                import streamlit as _st
                from ui.state import init_session_state
                from ui.tabs.broadcast_tab import _render_broadcast_results

                init_session_state()
                if "seeded_bc_retry" not in _st.session_state:
                    _st.session_state.seeded_bc_retry = True
                    _st.session_state.broadcast_results = _pd.DataFrame(init_bc_list)
                    _st.session_state.broadcast_params = {
                        "recipients": [dict(x) for x in init_recs],
                        "subject": "TB",
                        "header_title": "HD",
                        "body_text": "ND",
                        "sender_label": "HCNS",
                        "attachments": [],
                        "send_delay_sec": 0.0,
                    }
                _render_broadcast_results("TRẦN LÊ")

            bc_retry_sender = MagicMock()
            bc_retry_sender.connect.return_value = (True, "OK")
            bc_sent_addrs: list[str] = []

            def _fake_bc_send(**kwargs):
                bc_sent_addrs.append(kwargs["to_email"])
                return True, f"Đã gửi tới {kwargs['to_email']}", False

            bc_retry_sender.send_custom_email.side_effect = _fake_bc_send

            with patch("utils.history_store.DEFAULT_DB_PATH", db_f), patch.object(
                _const, "LOCAL_CONFIG_PATH", tmp / "no_cfg.json"
            ), patch("ui.cache.build_email_sender", return_value=bc_retry_sender):
                at_bc = AppTest.from_function(
                    _bc_retry_harness,
                    args=(bc_out, bc_recs),
                    default_timeout=15,
                )
                at_bc.run()
                # Fix row 0, type invalid draft in row 1 & uncheck Retry on rows 1 and 2
                bc_ed_payload = {
                    "edited_rows": {
                        0: {"Email": "n1_fixed@gmail.com", "Retry": True},
                        1: {"Email": "draft-without-domain", "Retry": False},
                        2: {"Retry": False},
                    },
                    "added_rows": [],
                    "deleted_rows": [],
                }
                at_bc.session_state["bc_failed_editor_0_3"] = bc_ed_payload
                at_bc.button(key="btn_bc_retry").click().run()
                self.assertEqual(len(at_bc.exception), 0, msg=f"BC retry exceptions: {at_bc.exception}")
                self.assertEqual(bc_sent_addrs, ["n1_fixed@gmail.com"])
                bc_final = at_bc.session_state["broadcast_results"]
                self.assertEqual(bc_final.loc[0, "Name"], "Người 1")
                self.assertEqual(bc_final.loc[0, "Email"], "n1_fixed@gmail.com")
                self.assertEqual(bc_final.loc[0, "Status"], "Đã gửi")
                # Unchecked rows 1 and 2 must remain intact (not overwritten or corrupted)
                self.assertEqual(bc_final.loc[1, "Name"], "Người 2")
                self.assertEqual(bc_final.loc[1, "Email"], "n2_stay@tranlecorp.com.vn")
                self.assertEqual(bc_final.loc[2, "Name"], "Người 3")
                self.assertEqual(bc_final.loc[2, "Email"], "n3_stay@tranlecorp.com.vn")

            from ui.tabs.dispatch_tab import default_payslip_note_example

            self.assertEqual(
                default_payslip_note_example("THÁNG 11/2026"),
                "Anh/chị vui lòng kiểm tra phiếu lương và phản hồi về Phòng Kế toán trước 17h00 ngày 05/12/2026.",
            )
            self.assertIn("05/01/2027", default_payslip_note_example("THÁNG 12/2026"))


if __name__ == "__main__":
    unittest.main()
