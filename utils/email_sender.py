"""Email sending functionality for payslips (RFC 5322 & external-deliverability compliant)."""

import html
import smtplib
from email.message import EmailMessage
from email.utils import formataddr, formatdate, make_msgid
from pathlib import Path
from typing import Optional, Tuple


def open_smtp(
    server: str,
    port: int,
    secure: Optional[bool] = None,
    timeout: int = 15,
    ehlo_domain: str = "",
):
    """Open an SMTP_SSL (port 465) or STARTTLS (port 587) session with a valid FQDN EHLO."""
    fqdn = ehlo_domain.strip() or (server.strip() if "." in server else "localhost.localdomain")
    use_ssl = (port == 465) if secure is None else bool(secure)
    if use_ssl:
        return smtplib.SMTP_SSL(server, port, local_hostname=fqdn, timeout=timeout)
    smtp = smtplib.SMTP(server, port, local_hostname=fqdn, timeout=timeout)
    smtp.starttls()
    return smtp


def normalize_smtp_password(password: str, smtp_server: str) -> str:
    """Strip visual spaces only for Gmail App Passwords; preserve custom SMTP passwords."""
    return password.replace(" ", "") if "gmail.com" in smtp_server.lower() else password


class EmailSender:
    """Handle SMTP/SMTPS email sending for payslips."""

    def __init__(
        self,
        email: str,
        password: str,
        smtp_server: str = "mail.tranlecorp.com.vn",
        smtp_port: int = 465,
        smtp_secure: Optional[bool] = None,
        from_address: Optional[str] = None,
        sender_name: str = "Phòng HCNS",
    ):
        self.email = email
        self.smtp_server = smtp_server
        self.smtp_port = smtp_port
        self.smtp_secure = (smtp_port == 465) if smtp_secure is None else bool(smtp_secure)
        self.from_address = (from_address or email).strip()
        self.sender_name = sender_name.strip() or "Phòng HCNS"
        self.sender_domain = (
            self.from_address.split("@", 1)[1]
            if "@" in self.from_address
            else smtp_server
        )
        self.password = normalize_smtp_password(password, smtp_server)
        self.smtp = None

    def connect(self) -> Tuple[bool, str]:
        """Establish SMTP/SMTPS connection and authenticate."""
        try:
            self.smtp = open_smtp(
                self.smtp_server,
                self.smtp_port,
                self.smtp_secure,
                ehlo_domain=self.sender_domain,
            )
            self.smtp.login(self.email, self.password)
            return True, "Kết nối thành công"
        except smtplib.SMTPAuthenticationError:
            return False, "Xác thực thất bại. Vui lòng kiểm tra tài khoản và mật khẩu SMTP."
        except smtplib.SMTPException as e:
            return False, f"Lỗi SMTP: {str(e)}"
        except Exception as e:
            return False, f"Lỗi kết nối: {str(e)}"

    def disconnect(self):
        """Close SMTP connection."""
        if self.smtp:
            try:
                self.smtp.quit()
            except Exception:
                pass
            self.smtp = None

    def _send_with_retry(self, msg: EmailMessage, to_email: str) -> dict:
        try:
            return self.smtp.send_message(msg, from_addr=self.from_address, to_addrs=[to_email])
        except smtplib.SMTPServerDisconnected:
            ok, err = self.connect()
            if not ok:
                raise smtplib.SMTPServerDisconnected(err)
            return self.smtp.send_message(msg, from_addr=self.from_address, to_addrs=[to_email])

    def send_payslip(
        self,
        row,
        pdf_path: str,
        pdf_password: Optional[str] = None,
        to_override: Optional[str] = None,
        is_test: bool = False,
    ) -> Tuple[bool, str, bool]:
        """
        Send payslip email with RFC 5322 headers, multipart HTML+text body, and PDF attachment.

        Returns:
            Tuple[bool, str, bool]: (success, message, quota_exceeded)
        """
        try:
            if not Path(pdf_path).exists():
                return False, f"Không tìm thấy file PDF: {pdf_path}", False

            if not self.smtp:
                return False, "Chưa kết nối tới máy chủ SMTP", False

            to_email = (to_override or row["Email"]).strip()
            name = str(row["Name"]).strip()
            period = str(row["PayrollPeriod"]).strip()
            clean_pwd = str(pdf_password).strip() if pdf_password else ""

            suffix = " (Bản kiểm tra)" if is_test else ""
            msg = EmailMessage()
            msg["Subject"] = f"Phiếu lương kỳ {period} - {name}{suffix}"
            msg["From"] = formataddr((self.sender_name, self.from_address))
            msg["To"] = to_email
            msg["Reply-To"] = self.from_address
            msg["Date"] = formatdate(localtime=True)
            msg["Message-ID"] = make_msgid(domain=self.sender_domain)

            pwd_text = (
                f"Mật khẩu mở file PDF đính kèm của bạn là: {clean_pwd}\n\n"
                if clean_pwd else ""
            )
            plain_body = (
                f"Kính gửi {name},\n\n"
                f"Phòng Hành chính Nhân sự gửi bạn phiếu lương kỳ {period} trong file PDF đính kèm.\n\n"
                f"{pwd_text}"
                "Vui lòng kiểm tra kỹ thông tin; nếu có thắc mắc hoặc sai sót, hãy phản hồi lại email này "
                "hoặc liên hệ Phòng Hành chính Nhân sự.\n\n"
                "Trân trọng,\n"
                f"{self.sender_name}"
            )
            msg.set_content(plain_body)

            esc_name = html.escape(name)
            esc_period = html.escape(period)
            esc_sender = html.escape(self.sender_name)
            pwd_html = (
                f'<p style="margin:12px 0;padding:10px 14px;background:#fff7ed;border-left:4px solid #ea680c;">'
                f'Mật khẩu mở file PDF đính kèm: <strong style="font-family:monospace;font-size:15px;">{html.escape(clean_pwd)}</strong>'
                f'</p>'
                if clean_pwd else ""
            )
            html_body = (
                '<!DOCTYPE html><html><body style="font-family:Arial,sans-serif;font-size:14px;color:#1f2937;line-height:1.6;">'
                f'<p>Kính gửi <strong>{esc_name}</strong>,</p>'
                f'<p>Phòng Hành chính Nhân sự gửi bạn phiếu lương kỳ <strong>{esc_period}</strong> trong file PDF đính kèm.</p>'
                f'{pwd_html}'
                '<p>Vui lòng kiểm tra kỹ thông tin; nếu có thắc mắc hoặc sai sót, hãy phản hồi lại email này '
                'hoặc liên hệ Phòng Hành chính Nhân sự.</p>'
                f'<p>Trân trọng,<br><strong>{esc_sender}</strong></p>'
                '</body></html>'
            )
            msg.add_alternative(html_body, subtype="html")

            with open(pdf_path, "rb") as f:
                pdf_data = f.read()

            msg.add_attachment(
                pdf_data,
                maintype="application",
                subtype="pdf",
                filename=Path(pdf_path).name,
            )

            refused = self._send_with_retry(msg, to_email)
            if refused:
                return False, f"Máy chủ từ chối người nhận {to_email}: {refused}", False
            return True, f"Đã gửi tới {to_email}", False

        except smtplib.SMTPSenderRefused as e:
            error_msg = str(e).lower()
            if "quota" in error_msg or "limit" in error_msg or "554" in str(e) or "450" in str(e):
                return False, "VƯỢT HẠN MỨC: Đã chạm giới hạn gửi email của máy chủ", True
            return False, f"Lỗi SMTP: {str(e)}", False
        except smtplib.SMTPException as e:
            return False, f"Lỗi SMTP: {str(e)}", False
        except Exception as e:
            return False, f"Lỗi: {str(e)}", False
