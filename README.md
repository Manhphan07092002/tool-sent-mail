# Hệ thống Tự động Xuất & Phát hành Phiếu lương — Trần Lê

Ứng dụng quản trị nội bộ dành cho **Phòng Hành chính Nhân sự & Kế toán** (Công ty Cổ phần Thiết bị Điện Trần Lê), tự động đọc bảng lương Excel nhiều dòng tiêu đề, đối soát sai lệch kế toán, kết xuất phiếu lương PDF khóa mật khẩu 128-bit, tổng hợp quỹ lương trình Ban Giám Đốc và phát hành email hàng loạt an toàn.

---

## 1. Tính năng nổi bật

- **Đọc trực tiếp Workbook Excel đa Sheet của Kế toán:** Tự động nhận diện sheet bảng lương tháng, ghép tiêu đề gộp 2 tầng, chuẩn hóa bảng mã Unicode `NFC`/`NFD`, tách tên Bộ phận/Văn phòng từ dòng La Mã (`I.`, `II.`, ..., `VIII.`) và lọc bỏ dòng tổng cộng / vùng nháp.
- **Đối soát bảng lương tự động (Smart Audit):** Tự động rà soát và gắn cờ cảnh báo không chặn đối với các dòng trùng `Mã NV`, lệch công thức `Tổng thu nhập - Khấu trừ ≠ Thực lĩnh`, `Số công chính > Ngày công chuẩn`, `Công chính = 0` nhưng có `Lương chính`, hoặc trích BHXH NLĐ lệch 10.5%.
- **Phiếu lương PDF & Báo cáo BGĐ chuẩn doanh nghiệp:**
  - Phiếu lương A4 ngang sắc nét, tự co giãn / cắt chữ theo độ rộng thực tế chống tràn cột, khóa mật khẩu 6 ký tự ngẫu nhiên riêng từng nhân sự.
  - Hai mục *Hỗ trợ Trang phục* và *Hỗ trợ Ăn ca (đã gồm trong mục 1)* hiển thị cố định `0` để nhân sự dễ theo dõi.
  - Xuất **Báo cáo Tổng hợp Quỹ lương theo Phòng ban** ở cả hai định dạng **PDF trình ký** và **Excel (`.xlsx`)**.
- **Phát hành Email chuẩn RFC 5322 & An toàn vận hành:**
  - Hỗ trợ cả `SMTPS/465` (SSL/TLS trực tiếp, ví dụ `mail.tranlecorp.com.vn`) lẫn `STARTTLS/587` (Gmail App Password).
  - Giao diện thư HTML thương hiệu Trần Lê tương thích Outlook, Gmail, Webmail và điện thoại.
  - Có chế độ gửi email thử nghiệm, hộp thoại xác nhận an toàn trước khi phát hành hàng loạt, nhịp nghỉ chống khóa IP và **nút gửi bù 1-click** cho riêng các dòng lỗi/chạm hạn mức.
- **CSDL SQLite cục bộ (`payslip_history.db`) & Tra cứu Mật khẩu PDF:**
  - Tự động khởi tạo file `payslip_history.db` ngay khi mở phần mềm (không cần cài đặt máy chủ CSDL ngoài).
  - Lưu trữ đầy đủ mật khẩu PDF của **mọi hình thức tạo phiếu**: Gửi thật chính thức, Gửi email thử nghiệm và Xuất PDF chạy thử ra máy.
  - Ghi nhận **Nhật ký Hoạt động Sử dụng** toàn diện: nạp bảng lương, phát hành mail (thành công/lỗi), gửi thử, xuất PDF chạy thử, tải báo cáo BGĐ, gỡ khóa gửi lại và thay đổi cấu hình/SMTP.
  - Chống gửi trùng 2 lần trong cùng kỳ lương; khi gỡ khóa để gửi bản đính chính vẫn **bảo lưu mật khẩu PDF cũ** trong lịch sử; hỗ trợ sao lưu file `.db` 1-click.

---

## 2. Khởi chạy nhanh

### Yêu cầu môi trường
- Python `3.10+`
- Cài đặt thư viện lần đầu:
  ```bash
  pip install -r requirements.txt
  ```

### Cách 1: Chạy 1-click trên Windows (Khuyên dùng cho HCNS)
Nhấp đúp vào file **`Chay_Ung_Dung.bat`** tại thư mục dự án. Trình duyệt sẽ tự động mở địa chỉ nội bộ `http://127.0.0.1:8501`.

### Cách 2: Chạy bằng dòng lệnh
```bash
streamlit run app.py
```

### Cách 3: Đóng gói thành phần mềm `.exe` độc lập (không cần cài Python trên máy HCNS)
```powershell
powershell -ExecutionPolicy Bypass -File .\build_exe.ps1
```
Sau khi đóng gói xong, thư mục chạy độc lập nằm tại `dist\PayslipAutomation\PayslipAutomation.exe` và bộ cài đặt Windows (nếu máy có Inno Setup 6) nằm tại `dist\PayslipAutomation_Setup.exe`.

---

## 3. Cấu trúc 5 Không gian làm việc trên Giao diện

1. **Phát hành Phiếu lương:** Nạp file `.xlsx`/`.csv`, chọn Sheet tháng, xem thẻ tổng hợp KPI, lọc bộ phận / lọc dòng có lưu ý đối soát, duyệt ghi chú in lên PDF, gửi mail thử và phát hành hàng loạt.
2. **Gửi Mail Thông báo:** Soạn email thông báo tùy chỉnh kèm tệp đính kèm, gửi cho 1 người, nhiều người hoặc toàn công ty từ Danh bạ Công ty SQLite (hỗ trợ đồng bộ từ Tab 1 và nhập danh bạ Excel).
3. **Xem PDF & Báo cáo BGĐ:** Xem trực tiếp mặt phiếu PDF từng cá nhân ngay trên trình duyệt, tải nhanh gói `.zip` theo danh sách chọn, xem và tải Báo cáo Tổng hợp Quỹ lương (`.pdf` & `.xlsx`).
4. **Nhật ký & Tra cứu Mật khẩu:** Tra cứu lại mật khẩu PDF các kỳ trước cho nhân viên quên mật khẩu, xuất biên bản phát hành lương (`.csv`), gỡ khóa chống trùng khi cần phát hành bản điều chỉnh và sao lưu CSDL SQLite.
5. **Cấu hình Hệ thống:** Chỉnh sửa trực tiếp tên/địa chỉ công ty, chân trang PDF, mã biểu mẫu, cấu hình SMTP, logo thương hiệu và lưu trực tiếp vào `company_config.json` trên máy.

---

## 4. Cấu trúc Thư mục Dự án

```text
payslip-automation/
├── app.py                        # Điều phối chính ứng dụng Streamlit (5 Tab nghiệp vụ)
├── launcher.py                   # Trình khởi chạy Windows .exe độc lập & kiểm tra cổng
├── PayslipAutomation.spec        # Cấu hình đóng gói PyInstaller (--onedir)
├── build_exe.ps1                 # Script build PyInstaller + tạo bộ cài Inno Setup
├── installer.iss                 # Kịch bản trình cài đặt Windows (PayslipAutomation_Setup.exe)
├── Chay_Ung_Dung.bat             # Bộ khởi chạy 1-click ở chế độ mã nguồn
├── ui/
│   ├── styles.py                 # Giao diện CSS doanh nghiệp, Hero banner & thẻ KPI
│   ├── icons.py                  # Bộ biểu tượng Flaticon UIcons Bold Rounded (offline .woff2)
│   ├── cache.py                  # Cache phiên làm việc theo chữ ký CSDL & xuất PDF/ZIP
│   ├── state.py                  # Quản lý Session State & ngữ cảnh bảng lương
│   ├── sidebar.py                # Thanh điều hướng bên trái, trạng thái SMTP & tải mẫu
│   ├── dialogs.py                # Hộp thoại chọn thư mục, quản lý danh bạ & xác nhận gửi mail
│   ├── components/
│   │   └── directory_table.py    # Bảng danh bạ tương tác (thêm/sửa/xóa & chọn gửi)
│   └── tabs/
│       ├── dispatch_tab.py       # Tab 1: Phát hành Phiếu lương
│       ├── broadcast_tab.py      # Tab 2: Gửi Mail Thông báo
│       ├── reports_tab.py        # Tab 3: Xem PDF & Báo cáo BGĐ
│       ├── history_tab.py        # Tab 4: Nhật ký & Tra cứu Mật khẩu
│       └── settings_tab.py       # Tab 5: Cấu hình Hệ thống
├── utils/
│   ├── excel_handler.py          # Bộ phân tích Excel đa Sheet, CSV & danh bạ chuẩn Trần Lê
│   ├── validators.py             # Kiểm tra dữ liệu bắt buộc & đối soát cảnh báo kế toán
│   ├── pdf_generator.py          # Kết xuất PDF phiếu lương, PDF & Excel tổng hợp BGĐ
│   ├── email_sender.py           # Gửi email HTML/Text qua SMTPS/STARTTLS & xử lý lô
│   ├── history_store.py          # Sổ lịch sử SQLite, danh bạ, chống gửi trùng & tra cứu mật khẩu
│   └── temp_storage.py           # Quản lý thư mục tạm & nén ZIP phiếu lương
├── config/
│   └── constants.py              # Hằng số, đọc .env & lưu/mã hóa DPAPI company_config.json
├── templates/
│   ├── payroll_template.xlsx     # Bảng lương Excel mẫu chuẩn
│   └── company_config.json       # Cấu hình JSON mẫu
├── assets/
│   ├── fonts/
│   │   └── uicons-bold-rounded.woff2  # Font icon nhúng offline
│   ├── logo.png                  # Logo Công ty Trần Lê
│   └── favicon.png               # Biểu tượng trình duyệt
└── tests/
    └── test_payslip.py           # Bộ kiểm thử tự động (Unit & Integration Tests)
```

---

## 5. Bảo mật & Lưu ý Vận hành

- **Chạy cục bộ an toàn:** Mặc định máy chủ web chỉ lắng nghe tại `127.0.0.1` (chỉ truy cập được trên chính máy tính đang chạy).
- **Bảo vệ thông tin nhạy cảm:** Các file `.env`, `company_config.json`, `payslip_history.db`, `*.xlsx` và `*.pdf` đã được cấu hình loại trừ trong `.gitignore` để không bao giờ bị đẩy nhầm lên kho mã nguồn.
- **Chạy kiểm thử tự động:**
  ```bash
  python -m unittest discover -s tests -v
  ```
