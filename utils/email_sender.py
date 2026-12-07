"""Email sending functionality for payslips (RFC 5322 & external-deliverability compliant)."""

import html
import mimetypes
import re
import smtplib
import socket
import ssl
import tempfile
import time
from email.message import EmailMessage
from email.utils import formataddr, formatdate, make_msgid
from pathlib import Path
from typing import Callable, Optional, Sequence, Tuple

from utils.history_store import record_sent
from utils.pdf_generator import create_payslip_pdf, generate_pdf_password


def open_smtp(
    server: str,
    port: int,
    secure: Optional[bool] = None,
    timeout: int = 15,
    ehlo_domain: str = "",
):
    """Open a verified SMTP_SSL (port 465) or STARTTLS (port 587) session with a valid FQDN EHLO."""
    fqdn = ehlo_domain.strip() or (server.strip() if "." in server else "localhost.localdomain")
    use_ssl = (port == 465) if secure is None else bool(secure)
    ctx = ssl.create_default_context()
    if use_ssl:
        return smtplib.SMTP_SSL(server, port, local_hostname=fqdn, timeout=timeout, context=ctx)
    smtp = smtplib.SMTP(server, port, local_hostname=fqdn, timeout=timeout)
    try:
        smtp.starttls(context=ctx)
    except Exception:
        smtp.close()
        raise
    return smtp


def normalize_smtp_password(password: str, smtp_server: str) -> str:
    """Strip visual spaces only for Gmail App Passwords; preserve custom SMTP passwords."""
    return password.replace(" ", "") if "gmail.com" in smtp_server.lower() else password


def _decode_smtp_reply(raw) -> str:
    txt = raw.decode("utf-8", "replace") if isinstance(raw, (bytes, bytearray)) else str(raw or "")
    return " ".join(txt.split())


def _smtp_code_suffix(code: Optional[int], text: str) -> str:
    if code and text:
        return f" (mã {code}: {text})"
    if code:
        return f" (mã {code})"
    return f" ({text})" if text else ""


def format_smtp_connect_error(exc: Exception, server: str, port: int) -> str:
    """Translate SMTP/socket/TLS connection exceptions into clear Vietnamese diagnostics."""
    if isinstance(exc, smtplib.SMTPAuthenticationError):
        suf = _smtp_code_suffix(exc.smtp_code, _decode_smtp_reply(exc.smtp_error))
        return f"Xác thực thất bại — sai tài khoản hoặc mật khẩu SMTP{suf}"
    if isinstance(exc, ssl.SSLCertVerificationError):
        return f"Chứng chỉ bảo mật SSL của '{server}' không hợp lệ ({_decode_smtp_reply(exc)})"
    if isinstance(exc, ssl.SSLError):
        return (
            f"Lỗi bảo mật SSL/TLS tới {server}:{port} — kiểm tra lại chế độ SSL (cổng 465) "
            f"hoặc STARTTLS (cổng 587) ({_decode_smtp_reply(exc)})"
        )
    if isinstance(exc, socket.gaierror):
        return f"Không tìm thấy máy chủ SMTP '{server}' (sai tên miền máy chủ hoặc mất kết nối mạng)"
    if isinstance(exc, TimeoutError):
        return f"Hết thời gian chờ kết nối tới {server}:{port} (kiểm tra mạng, tường lửa hoặc cổng SMTP)"
    if isinstance(exc, ConnectionRefusedError):
        return f"Máy chủ {server}:{port} từ chối kết nối (kiểm tra lại cổng SMTP)"
    if isinstance(exc, smtplib.SMTPResponseException):
        suf = _smtp_code_suffix(exc.smtp_code, _decode_smtp_reply(exc.smtp_error))
        return f"Máy chủ SMTP {server}:{port} từ chối kết nối{suf}"
    if isinstance(exc, smtplib.SMTPException):
        return f"Lỗi giao thức SMTP tại {server}:{port}: {_decode_smtp_reply(exc)}"
    return f"Lỗi kết nối tới {server}:{port}: {_decode_smtp_reply(exc)}"


_SMTP_RECIPIENT_RULES: Tuple[Tuple[Tuple[str, ...], Tuple[int, ...], str], ...] = (
    (
        ("unrouteable", "5.1.2", "domain not found", "no mx", "bad destination system"),
        (),
        "Tên miền email người nhận '{to}' không tồn tại hoặc không nhận mail",
    ),
    (
        ("5.1.3", "syntax", "badly formatted"),
        (501,),
        "Địa chỉ email '{to}' sai cú pháp chuẩn SMTP",
    ),
    (
        ("relay", "not permitted to", "authentication required"),
        (530,),
        "Máy chủ từ chối chuyển tiếp email tới '{to}' (kiểm tra xác thực SMTP)",
    ),
    (
        (
            "no such user", "user unknown", "unknown user", "does not exist", "doesn't exist",
            "mailbox unavailable", "mailbox not found", "recipient not found", "invalid recipient",
            "recipient address rejected", "no mailbox", "5.1.1", "5.1.10",
        ),
        (),
        "Hộp thư '{to}' không tồn tại trên máy chủ mail",
    ),
)

_SMTP_QUOTA_MARKERS = (
    "quota", "rate limit", "sending rate", "sending limit", "mail limit",
    "daily limit", "hourly limit", "too many", "max emails", "per hour",
    "5.4.5", "4.7.0", "4.7.1",
)


def classify_smtp_delivery_error(
    exc: Exception, to_email: str, from_address: str = ""
) -> Tuple[bool, str, bool]:
    """Translate SMTP send exceptions into (False, exact Vietnamese message, quota_exceeded)."""
    if isinstance(exc, smtplib.SMTPServerDisconnected):
        detail = _decode_smtp_reply(exc)
        if detail and detail.lower() not in ("connection unexpectedly closed", "please run connect() first"):
            return False, f"Mất kết nối với máy chủ SMTP: {detail}", False
        return False, "Mất kết nối với máy chủ SMTP trong khi gửi (máy chủ đã đóng phiên kết nối)", False
    if isinstance(exc, TimeoutError):
        return False, "Hết thời gian chờ phản hồi từ máy chủ SMTP khi gửi email", False

    code: Optional[int] = None
    if isinstance(exc, smtplib.SMTPRecipientsRefused):
        code, raw = next(iter(exc.recipients.values()), (None, ""))
        text = _decode_smtp_reply(raw)
    elif isinstance(exc, smtplib.SMTPResponseException):
        code, text = exc.smtp_code, _decode_smtp_reply(exc.smtp_error)
    else:
        text = _decode_smtp_reply(exc)
        prefix = "Lỗi SMTP" if isinstance(exc, smtplib.SMTPException) else "Lỗi gửi email"
        return False, f"{prefix}: {text}", False

    low = text.lower()
    suf = _smtp_code_suffix(code, text)
    is_rcpt = isinstance(exc, smtplib.SMTPRecipientsRefused)
    is_sender = isinstance(exc, smtplib.SMTPSenderRefused)

    if any(m in low for m in ("5.3.4", "message size", "size limit", "too large", "too big", "exceeds fixed")) or (
        code == 552 and "size" in low
    ):
        return False, f"Dung lượng email/file PDF vượt giới hạn cho phép của máy chủ{suf}", False

    if any(
        m in low
        for m in ("5.2.2", "mailbox full", "mailbox is full", "mailbox quota", "over quota", "blocks limit", "inode limit")
    ) or (is_rcpt and code == 552):
        return False, f"Hộp thư người nhận '{to_email}' đã đầy bộ nhớ{suf}", False

    if any(m in low for m in _SMTP_QUOTA_MARKERS) or (
        is_sender and code in (450, 554) and not any(m in low for m in ("verify", "access denied", "not owned", "domain"))
    ):
        return False, f"VƯỢT HẠN MỨC: Đã chạm giới hạn gửi email của máy chủ{suf}", True

    if any(m in low for m in ("disabled", "suspended", "inactive", "5.2.1")) and (is_rcpt or code in (550, 553)):
        return False, f"Hộp thư người nhận '{to_email}' đang bị khóa hoặc vô hiệu hóa{suf}", False

    for markers, codes, template in _SMTP_RECIPIENT_RULES:
        if any(m in low for m in markers) or (code in codes):
            return False, f"{template.format(to=to_email)}{suf}", False

    if is_sender or ("sender" in low and any(m in low for m in ("rejected", "verify", "denied", "not owned"))):
        sender_lbl = f" '{from_address}'" if from_address else ""
        return False, f"Máy chủ từ chối địa chỉ người gửi{sender_lbl}{suf}", False

    if any(
        m in low
        for m in ("spam", "blacklist", "blocklist", "blocked", "prohibition", "policy", "spf", "dkim", "dmarc", "5.7.")
    ):
        return False, f"Email bị máy chủ chặn theo chính sách bảo mật/chống spam{suf}", False

    if is_rcpt:
        return False, f"Máy chủ mail từ chối địa chỉ người nhận '{to_email}'{suf}", False

    if code and 400 <= code < 500:
        return False, f"Máy chủ mail tạm thời bận hoặc từ chối tạm thời, có thể thử gửi lại sau{suf}", False

    return False, f"Máy chủ SMTP từ chối gửi email{suf}", False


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
        sender_name: str = "Phòng Kế toán",
    ):
        self.email = email
        self.smtp_server = smtp_server
        self.smtp_port = smtp_port
        self.smtp_secure = (smtp_port == 465) if smtp_secure is None else bool(smtp_secure)
        self.from_address = (from_address or email).strip()
        self.sender_name = sender_name.strip() or "Phòng Kế toán"
        self.sender_domain = (
            self.from_address.split("@", 1)[1]
            if "@" in self.from_address
            else smtp_server
        )
        self.password = normalize_smtp_password(password, smtp_server)
        self.smtp = None

    def connect(self) -> Tuple[bool, str]:
        """Establish SMTP/SMTPS connection and authenticate."""
        self.disconnect()
        try:
            self.smtp = open_smtp(
                self.smtp_server,
                self.smtp_port,
                self.smtp_secure,
                ehlo_domain=self.sender_domain,
            )
            self.smtp.login(self.email, self.password)
            return True, "Kết nối thành công"
        except Exception as e:
            self.disconnect()
            return False, format_smtp_connect_error(e, self.smtp_server, self.smtp_port)

    def disconnect(self):
        """Close SMTP connection."""
        if self.smtp:
            try:
                self.smtp.quit()
            except Exception:
                pass
            self.smtp = None

    def _create_message(self, *, to_email: str, subject: str) -> EmailMessage:
        clean_subj = re.sub(r"[\r\n]+", " ", str(subject or "")).strip()
        clean_sender = re.sub(r"[\r\n]+", " ", str(self.sender_name or "")).strip() or "Phòng Kế toán"
        clean_to = re.sub(r"[\r\n]+", "", str(to_email or "")).strip()
        msg = EmailMessage()
        msg["Subject"] = clean_subj
        msg["From"] = formataddr((clean_sender, self.from_address))
        msg["To"] = clean_to
        msg["Reply-To"] = self.from_address
        msg["Date"] = formatdate(localtime=True)
        msg["Message-ID"] = make_msgid(domain=self.sender_domain)
        return msg

    @staticmethod
    def _build_html_shell(
        *,
        header_title: str,
        eyebrow: str,
        inner_html: str,
        footer_note: str = "Email được phát hành tự động từ Hệ thống Quản trị nội bộ.",
    ) -> str:
        return (
            '<!DOCTYPE html><html><body style="margin:0;padding:24px 12px;background:#f1f5f9;'
            'font-family:Arial,Helvetica,sans-serif;font-size:14px;color:#1e293b;line-height:1.65;">'
            '<table role="presentation" cellpadding="0" cellspacing="0" width="100%" '
            'style="max-width:620px;margin:0 auto;background:#ffffff;border:1px solid #e2e8f0;'
            'border-radius:12px;overflow:hidden;box-shadow:0 2px 10px rgba(15,23,42,0.04);">'
            '<tr><td>'
            '<div style="padding:22px 28px 18px 28px;background:#f8fafc;border-bottom:1px solid #e2e8f0;">'
            f'<div style="font-size:11px;font-weight:700;text-transform:uppercase;letter-spacing:0.08em;color:#475569;">{html.escape(eyebrow)}</div>'
            f'<div style="font-size:19px;font-weight:700;color:#0f172a;margin-top:6px;line-height:1.3;">{html.escape(header_title)}</div>'
            '</div>'
            f'<div style="padding:24px 28px;">{inner_html}</div>'
            '<div style="padding:14px 28px;background:#f8fafc;border-top:1px solid #e2e8f0;font-size:11.5px;color:#64748b;">'
            f'{html.escape(footer_note)}'
            '</div>'
            '</td></tr></table></body></html>'
        )

    def _send_with_retry(self, msg: EmailMessage, to_email: str) -> dict:
        try:
            return self.smtp.send_message(msg, from_addr=self.from_address, to_addrs=[to_email])
        except smtplib.SMTPServerDisconnected:
            ok, err = self.connect()
            if not ok:
                raise smtplib.SMTPServerDisconnected(err)
            return self.smtp.send_message(msg, from_addr=self.from_address, to_addrs=[to_email])

    def _deliver_message(self, msg: EmailMessage, to_email: str) -> Tuple[bool, str, bool]:
        try:
            refused = self._send_with_retry(msg, to_email)
            if refused:
                return classify_smtp_delivery_error(
                    smtplib.SMTPRecipientsRefused(refused), to_email, self.from_address
                )
            return True, f"Đã gửi tới {to_email}", False
        except Exception as e:
            return classify_smtp_delivery_error(e, to_email, self.from_address)

    def send_payslip(
        self,
        row,
        pdf_path: str,
        pdf_password: Optional[str] = None,
        to_override: Optional[str] = None,
        is_test: bool = False,
        custom_note: str = "",
    ) -> Tuple[bool, str, bool]:
        """
        Send payslip email with RFC 5322 headers, multipart HTML+text body, and PDF attachment.

        Returns:
            Tuple[bool, str, bool]: (success, message, quota_exceeded)
        """
        if not Path(pdf_path).exists():
            return False, f"Không tìm thấy file PDF: {pdf_path}", False

        if not self.smtp:
            return False, "Chưa kết nối tới máy chủ SMTP", False

        to_email = (to_override or row["Email"]).strip()
        name = str(row["Name"]).strip()
        period = str(row["PayrollPeriod"]).strip()
        emp_no = str(row.get("EmployeeNumber", "") or "").strip()
        dept = str(row.get("Department", "") or "").strip()
        pos = str(row.get("Position", "") or "").strip()
        dept_pos = f"{dept} — {pos}" if (dept and pos) else (dept or pos)
        clean_pwd = str(pdf_password).strip() if pdf_password else ""

        suffix = " (Bản kiểm tra)" if is_test else ""
        msg = self._create_message(
            to_email=to_email,
            subject=f"Phiếu lương kỳ {period} - {name}{suffix}",
        )

        clean_note = str(custom_note or "").strip()
        note_text = f"Thông báo: {clean_note}\n\n" if clean_note else ""
        pwd_text = (
            f"Mật khẩu mở file PDF đính kèm của bạn là: {clean_pwd}\n"
            "(Nhập mật khẩu này khi mở file trên máy tính hoặc điện thoại).\n\n"
            if clean_pwd else ""
        )
        emp_line_txt = f"Mã nhân viên: {emp_no}\n" if emp_no else ""
        dept_line_txt = f"Bộ phận / Chức vụ: {dept_pos}\n" if dept_pos else ""
        plain_body = (
            f"Kính gửi {name},\n\n"
            f"Phòng Kế toán gửi bạn phiếu lương kỳ {period} trong file PDF đính kèm.\n\n"
            f"{emp_line_txt}"
            f"{dept_line_txt}"
            f"Kỳ thanh toán: {period}\n\n"
            f"{pwd_text}"
            f"{note_text}"
            "Vui lòng kiểm tra kỹ thông tin; nếu có thắc mắc hoặc sai sót, hãy phản hồi lại email này "
            "hoặc liên hệ Phòng Kế toán.\n\n"
            "Trân trọng,\n"
            f"{self.sender_name}"
        )
        msg.set_content(plain_body)

        esc_name = html.escape(name)
        esc_period = html.escape(period)
        esc_sender = html.escape(self.sender_name)
        esc_reply = html.escape(self.from_address)
        meta_rows_html = ""
        if emp_no:
            meta_rows_html += (
                '<tr><td style="padding:8px 0;color:#64748b;width:150px;border-bottom:1px solid #e2e8f0;">Mã nhân viên</td>'
                f'<td style="padding:8px 0;color:#0f172a;font-weight:600;border-bottom:1px solid #e2e8f0;">{html.escape(emp_no)}</td></tr>'
            )
        if dept_pos:
            meta_rows_html += (
                '<tr><td style="padding:8px 0;color:#64748b;width:150px;border-bottom:1px solid #e2e8f0;">Bộ phận / Chức vụ</td>'
                f'<td style="padding:8px 0;color:#0f172a;font-weight:600;border-bottom:1px solid #e2e8f0;">{html.escape(dept_pos)}</td></tr>'
            )
        meta_rows_html += (
            '<tr><td style="padding:8px 0;color:#64748b;width:150px;">Kỳ thanh toán</td>'
            f'<td style="padding:8px 0;color:#1d4ed8;font-weight:700;">{esc_period}</td></tr>'
        )

        pwd_html = (
            '<div style="margin:18px 0;padding:16px 18px;background:#f8fafc;border:1px solid #cbd5e1;'
            'border-radius:10px;text-align:center;">'
            '<div style="font-size:12.5px;font-weight:700;color:#334155;margin-bottom:10px;">🔒 Mật khẩu mở file PDF đính kèm</div>'
            f'<div style="display:inline-block;padding:8px 20px;background:#ffffff;border:1px solid #cbd5e1;'
            f'border-radius:8px;font-family:Consolas,Monaco,monospace;font-size:20px;font-weight:700;'
            f'letter-spacing:3px;color:#0f172a;">{html.escape(clean_pwd)}</div>'
            '<div style="font-size:12px;color:#64748b;margin-top:10px;">'
            'Lưu ý: Nhập đúng chữ IN HOA và chữ số khi mở file trên điện thoại hoặc máy tính.'
            '</div></div>'
            if clean_pwd else ""
        )
        note_html = (
            '<div style="margin:16px 0;padding:14px 16px;background:#f8fafc;border:1px solid #e2e8f0;'
            'border-radius:8px;color:#1e293b;font-size:13.5px;">'
            '<div style="font-weight:700;color:#0f172a;margin-bottom:4px;">📌 Thông báo từ Phòng Kế toán</div>'
            f'{html.escape(clean_note).replace(chr(10), "<br>")}'
            '</div>'
            if clean_note else ""
        )
        inner_html = (
            f'<p style="margin:0 0 12px 0;">Kính gửi <strong>{esc_name}</strong>,</p>'
            f'<p style="margin:0 0 16px 0;">Phòng Kế toán trân trọng gửi bạn phiếu thanh toán lương kỳ <strong>{esc_period}</strong> trong file PDF đính kèm.</p>'
            '<div style="margin:16px 0;padding:4px 16px;background:#f8fafc;border:1px solid #e2e8f0;border-radius:8px;">'
            '<table role="presentation" cellpadding="0" cellspacing="0" width="100%" style="font-size:13.5px;border-collapse:collapse;">'
            f'{meta_rows_html}</table></div>'
            f'{pwd_html}'
            f'{note_html}'
            '<p style="margin:16px 0 0 0;font-size:13.5px;color:#475569;">'
            'Vui lòng kiểm tra kỹ thông tin chi tiết trên phiếu lương. Thông tin tiền lương mang tính bảo mật cá nhân; '
            f'nếu có thắc mắc hoặc cần đối soát, vui lòng phản hồi trực tiếp email này (<a href="mailto:{esc_reply}" style="color:#2563eb;text-decoration:none;font-weight:600;">{esc_reply}</a>) '
            'hoặc liên hệ Phòng Kế toán.</p>'
            '<p style="margin:20px 0 0 0;color:#334155;">Trân trọng,<br>'
            f'<strong style="color:#0f172a;">{esc_sender}</strong></p>'
        )
        html_body = self._build_html_shell(
            header_title=f"Thông báo Phiếu lương — {period}",
            eyebrow=self.sender_name,
            inner_html=inner_html,
            footer_note="Email được phát hành tự động từ Hệ thống Quản trị Phiếu lương nội bộ.",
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
        return self._deliver_message(msg, to_email)

    def send_custom_email(
        self,
        *,
        to_email: str,
        recipient_name: str = "",
        subject: str,
        header_title: str,
        body_text: str,
        attachments: Optional[Sequence[Tuple[str, bytes]]] = None,
    ) -> Tuple[bool, str, bool]:
        """Send a custom announcement email with configurable header, body, and optional attachments."""
        if not self.smtp:
            return False, "Chưa kết nối tới máy chủ SMTP", False

        clean_mail = str(to_email or "").strip()
        if not clean_mail:
            return False, "Thiếu địa chỉ email người nhận", False

        display_name = str(recipient_name or "").strip() or clean_mail.split("@")[0]
        final_subject, final_header, final_body, html_body = render_custom_email_content(
            recipient_name=display_name,
            recipient_email=clean_mail,
            sender_name=self.sender_name,
            reply_to=self.from_address,
            subject=subject,
            header_title=header_title,
            body_text=body_text,
        )

        msg = self._create_message(to_email=clean_mail, subject=final_subject)
        plain_full = (
            f"{final_header}\n{'=' * min(48, max(12, len(final_header)))}\n\n"
            f"{final_body}\n\n"
            f"Trân trọng,\n{self.sender_name}"
        )
        msg.set_content(plain_full)
        msg.add_alternative(html_body, subtype="html")

        for att_name, att_bytes in attachments or ():
            if not att_name or att_bytes is None:
                continue
            ctype, _ = mimetypes.guess_type(att_name)
            maintype, subtype = (ctype.split("/", 1) if ctype and "/" in ctype else ("application", "octet-stream"))
            msg.add_attachment(att_bytes, maintype=maintype, subtype=subtype, filename=Path(att_name).name)

        return self._deliver_message(msg, clean_mail)


def run_payslip_batch(
    target_df,
    *,
    dry_run: bool,
    use_random_password: bool,
    custom_note: str,
    send_delay_sec: float,
    pdf_output_dir: str,
    company_config: dict,
    logo_path: Optional[str] = None,
    email_sender: Optional[EmailSender] = None,
    db_path: Optional[Path] = None,
    on_progress: Optional[Callable[[int, int, str], None]] = None,
):
    """Run bulk/retry PDF generation and email sending, preserving all unsent rows on quota limit."""
    results = []
    quota_exceeded = False
    total = len(target_df)
    logo_ok = str(logo_path) if (logo_path and Path(logo_path).is_file()) else None

    if not dry_run and email_sender is not None:
        ok, msg = email_sender.connect()
        if not ok:
            return None, False, f"Không kết nối được tới máy chủ SMTP: {msg}"

    def _safe_record(row_item, pwd_val: Optional[str], *, mode: str, status_val: str, detail_val: str) -> str:
        try:
            record_sent(
                payroll_period=row_item["PayrollPeriod"],
                emp_no=row_item["EmployeeNumber"],
                name=row_item["Name"],
                email=row_item["Email"],
                net_pay=row_item.get("NetPay", 0.0) if hasattr(row_item, "get") else row_item["NetPay"],
                pdf_password=pwd_val or "",
                db_path=db_path,
                dispatch_mode=mode,
                status=status_val,
                detail=detail_val,
            )
            return ""
        except Exception as db_err:
            return f" (⚠️ Lỗi ghi CSDL: {db_err})"

    try:
        for step_i, (orig_idx, row) in enumerate(target_df.iterrows()):
            try:
                if on_progress:
                    on_progress(step_i + 1, total, str(row.get("Name", "")))

                row_pwd = str(row.get("PDFPassword", "")).strip()
                pdf_password = row_pwd or (generate_pdf_password(6) if use_random_password else None)

                pdf_path = create_payslip_pdf(
                    row,
                    output_dir=pdf_output_dir,
                    logo_path=logo_ok,
                    company_config=company_config,
                    pdf_password=pdf_password,
                )

                if not dry_run and email_sender is not None:
                    success, message, quota_exceeded = email_sender.send_payslip(
                        row,
                        pdf_path,
                        pdf_password=pdf_password,
                        custom_note=custom_note,
                    )
                    if quota_exceeded:
                        q_msg = "Đã chạm giới hạn gửi email của máy chủ - chưa gửi"
                        db_warn = _safe_record(row, pdf_password, mode="live", status_val="Vượt hạn mức", detail_val=q_msg)
                        results.append({
                            "_row_idx": orig_idx,
                            "Employee": row["Name"],
                            "Email": row["Email"],
                            "PDFPassword": pdf_password or "",
                            "Status": "Vượt hạn mức",
                            "Message": q_msg + db_warn,
                            "PDF": pdf_path,
                        })
                        for rem_idx, rem_row in target_df.iloc[step_i + 1:].iterrows():
                            results.append({
                                "_row_idx": rem_idx,
                                "Employee": rem_row.get("Name", "Không rõ"),
                                "Email": rem_row.get("Email", "Không rõ"),
                                "PDFPassword": "",
                                "Status": "Vượt hạn mức",
                                "Message": "Chưa gửi do máy chủ đã chạm hạn mức ở dòng trước",
                                "PDF": None,
                            })
                        break

                    status_label = "Đã gửi" if success else "Thất bại"
                    db_warn = _safe_record(row, pdf_password, mode="live", status_val=status_label, detail_val=message)
                    results.append({
                        "_row_idx": orig_idx,
                        "Employee": row["Name"],
                        "Email": row["Email"],
                        "PDFPassword": pdf_password or "",
                        "Status": status_label,
                        "Message": message + db_warn,
                        "PDF": pdf_path,
                    })

                    if step_i < total - 1 and send_delay_sec > 0:
                        time.sleep(send_delay_sec)
                else:
                    db_warn = _safe_record(
                        row, pdf_password, mode="dry_run", status_val="Đã tạo PDF", detail_val=f"Lưu tại: {pdf_path}"
                    )
                    results.append({
                        "_row_idx": orig_idx,
                        "Employee": row["Name"],
                        "Email": row["Email"],
                        "PDFPassword": pdf_password or "",
                        "Status": "Đã tạo PDF",
                        "Message": "Đã tạo file PDF (chế độ chạy thử)" + db_warn,
                        "PDF": pdf_path,
                    })

            except Exception as e:
                results.append({
                    "_row_idx": orig_idx,
                    "Employee": row.get("Name", "Không rõ"),
                    "Email": row.get("Email", "Không rõ"),
                    "PDFPassword": "",
                    "Status": "Lỗi",
                    "Message": str(e),
                    "PDF": None,
                })
    finally:
        if not dry_run and email_sender is not None:
            email_sender.disconnect()

    return results, quota_exceeded, ""


def _interpolate_tokens(template: str, name: str, email: str) -> str:
    return (
        str(template or "")
        .replace("{name}", name)
        .replace("{NAME}", name)
        .replace("{email}", email)
    )


def render_custom_email_content(
    *,
    recipient_name: str,
    recipient_email: str,
    sender_name: str,
    reply_to: str,
    subject: str,
    header_title: str,
    body_text: str,
) -> Tuple[str, str, str, str]:
    """Interpolate {name}/{email} tokens and build escaped corporate HTML for custom emails."""
    final_subject = _interpolate_tokens(subject, recipient_name, recipient_email).strip() or "Thông báo từ Phòng Kế toán"
    final_header = _interpolate_tokens(header_title, recipient_name, recipient_email).strip() or final_subject
    final_body = _interpolate_tokens(body_text, recipient_name, recipient_email).strip()

    esc_body = html.escape(final_body).replace("\r\n", "\n").replace("\n", "<br>")
    esc_sender = html.escape(sender_name or "Phòng Kế toán")
    esc_reply = html.escape(reply_to or "")
    reply_line = (
        f'<p style="margin:18px 0 0 0;font-size:12.5px;color:#64748b;">'
        f'Mọi phản hồi xin vui lòng trả lời trực tiếp email này (<a href="mailto:{esc_reply}" style="color:#2563eb;text-decoration:none;font-weight:600;">{esc_reply}</a>).</p>'
        if esc_reply else ""
    )
    inner_html = (
        f'<div style="font-size:14.5px;color:#1e293b;line-height:1.7;">{esc_body}</div>'
        f'{reply_line}'
        f'<p style="margin:18px 0 0 0;">Trân trọng,<br><strong style="color:#0f172a;">{esc_sender}</strong></p>'
    )
    html_body = EmailSender._build_html_shell(
        header_title=final_header,
        eyebrow=sender_name or "Phòng Kế toán",
        inner_html=inner_html,
        footer_note="Thông báo nội bộ — Phát hành từ Hệ thống Email Trần Lê.",
    )
    return final_subject, final_header, final_body, html_body


def run_custom_email_batch(
    recipients: Sequence[dict],
    *,
    subject: str,
    header_title: str,
    body_text: str,
    attachments: Optional[Sequence[Tuple[str, bytes]]] = None,
    send_delay_sec: float = 0.5,
    email_sender: EmailSender,
    on_progress: Optional[Callable[[int, int, str], None]] = None,
):
    """Send a custom bulk announcement to 1, many, or all company recipients."""
    ok, msg = email_sender.connect()
    if not ok:
        return None, False, f"Không kết nối được tới máy chủ SMTP: {msg}"

    results = []
    quota_exceeded = False
    items = list(recipients)
    total = len(items)
    try:
        for step_i, rec in enumerate(items):
            r_idx = rec.get("_row_idx", step_i)
            r_name = str(rec.get("Name", "") or "").strip() or str(rec.get("Email", "")).split("@")[0]
            r_mail = str(rec.get("Email", "") or "").strip()
            try:
                if on_progress:
                    on_progress(step_i + 1, total, r_name)

                success, detail, quota_exceeded = email_sender.send_custom_email(
                    to_email=r_mail,
                    recipient_name=r_name,
                    subject=subject,
                    header_title=header_title,
                    body_text=body_text,
                    attachments=attachments,
                )
                if quota_exceeded:
                    results.append({
                        "_row_idx": r_idx,
                        "Name": r_name,
                        "Email": r_mail,
                        "Status": "Vượt hạn mức",
                        "Message": "Đã chạm giới hạn gửi email của máy chủ - chưa gửi",
                    })
                    for rem_i, rem in enumerate(items[step_i + 1:], start=step_i + 1):
                        results.append({
                            "_row_idx": rem.get("_row_idx", rem_i),
                            "Name": str(rem.get("Name", "") or "Không rõ"),
                            "Email": str(rem.get("Email", "") or ""),
                            "Status": "Vượt hạn mức",
                            "Message": "Chưa gửi do máy chủ đã chạm hạn mức ở dòng trước",
                        })
                    break

                results.append({
                    "_row_idx": r_idx,
                    "Name": r_name,
                    "Email": r_mail,
                    "Status": "Đã gửi" if success else "Thất bại",
                    "Message": detail,
                })
                if step_i < total - 1 and send_delay_sec > 0:
                    time.sleep(send_delay_sec)
            except Exception as e:
                results.append({
                    "_row_idx": r_idx,
                    "Name": r_name,
                    "Email": r_mail,
                    "Status": "Lỗi",
                    "Message": str(e),
                })
    finally:
        email_sender.disconnect()

    return results, quota_exceeded, ""


def run_test_payslip_emails(
    working_df,
    test_jobs: Sequence[Tuple[int, int, str]],
    *,
    use_random_password: bool,
    custom_note: str,
    logo_path: Optional[str],
    company_config: dict,
    email_sender: EmailSender,
    db_path: Optional[Path] = None,
) -> Tuple[list[dict], int, list[str], str]:
    """Generate sample encrypted payslips and send test emails to QA recipients."""
    conn_ok, conn_msg = email_sender.connect()
    if not conn_ok:
        return [], 0, [], conn_msg

    outcomes: list[dict] = []
    ok_cnt = 0
    targets: list[str] = []
    try:
        with tempfile.TemporaryDirectory() as tmp_test_dir:
            for row_no, e_idx, target_addr in test_jobs:
                sample_row = working_df.iloc[e_idx]
                emp_name = sample_row.get("Name", "Không rõ")
                try:
                    row_pwd = str(sample_row.get("PDFPassword", "")).strip()
                    test_pwd = row_pwd or (generate_pdf_password(6) if use_random_password else None)
                    test_pdf = create_payslip_pdf(
                        sample_row,
                        output_dir=tmp_test_dir,
                        logo_path=logo_path,
                        company_config=company_config,
                        pdf_password=test_pwd,
                    )
                    send_ok, send_msg, _ = email_sender.send_payslip(
                        sample_row,
                        test_pdf,
                        pdf_password=test_pwd,
                        to_override=target_addr,
                        is_test=True,
                        custom_note=custom_note,
                    )
                    db_warn = ""
                    try:
                        record_sent(
                            payroll_period=sample_row["PayrollPeriod"],
                            emp_no=sample_row["EmployeeNumber"],
                            name=sample_row["Name"],
                            email=target_addr,
                            net_pay=sample_row.get("NetPay", 0.0),
                            pdf_password=test_pwd or "",
                            db_path=db_path,
                            dispatch_mode="test",
                            status="Đã gửi" if send_ok else "Thất bại",
                            detail=f"Phiếu mẫu của {sample_row['Email']} gửi tới {target_addr} — {send_msg}",
                        )
                    except Exception as db_err:
                        db_warn = f" *(⚠️ Lỗi ghi CSDL: {db_err})*"

                    targets.append(target_addr)
                    if send_ok:
                        ok_cnt += 1
                    outcomes.append({
                        "row_no": row_no,
                        "name": emp_name,
                        "target_addr": target_addr,
                        "send_ok": send_ok,
                        "send_msg": send_msg,
                        "test_pwd": test_pwd,
                        "db_warn": db_warn,
                    })
                except Exception as e:
                    targets.append(target_addr)
                    outcomes.append({
                        "row_no": row_no,
                        "name": emp_name,
                        "target_addr": target_addr,
                        "send_ok": False,
                        "send_msg": str(e),
                        "test_pwd": None,
                        "db_warn": "",
                    })
    finally:
        email_sender.disconnect()

    return outcomes, ok_cnt, targets, ""
