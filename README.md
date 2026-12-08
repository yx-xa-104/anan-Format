# anan-Format 3.1 Pro

Kho lưu trữ phát hành chính thức cho bộ cài đặt và cập nhật của **anan-Format 3.1 Pro** (hỗ trợ chuẩn hóa văn bản Microsoft Word theo 8 hệ quy chuẩn Việt Nam).

## Tải xuống bản cài đặt mới nhất

- Tệp cài đặt một file duy nhất (`v3.1.0`): [anan-Format-3.1.0-Setup.exe](https://github.com/yx-xa-104/anan-Format/releases/latest/download/anan-Format-3.1.0-Setup.exe)
- Trang phát hành (Releases): [GitHub Releases](https://github.com/yx-xa-104/anan-Format/releases)

## Tính năng nổi bật trên bản 3.1.0

1. **Cài đặt chỉ với 1 tệp EXE duy nhất:** Giải mã payload an toàn vào `%AppData%\ananFormat`, đăng ký COM Add-in cho cả Microsoft Word 32-bit và 64-bit, tạo lối tắt Desktop và Start Menu.
2. **Tự động quét và dọn dẹp phiên bản cũ:** Trước khi cài đặt bản mới, trình cài đặt sao lưu cấu hình cá nhân (`settings.json`, `CustomTemplates\`, `license.dat`), xóa các bản cũ (tệp `.dotm` trong Word `STARTUP`, tệp thực thi cũ, khóa Registry HKCU cũ) rồi khôi phục nguyên vẹn dữ liệu cá nhân.
3. **Cập nhật trực tiếp trên Word:** Nhấn **Kiểm tra cập nhật** ngay trên tab Ribbon `anan-Format 3.1` trong Microsoft Word để tải bản mới từ GitHub Releases, kiểm tra mã băm SHA-256, thay thế tệp an toàn và tự mở lại Word.
4. **Hai công cụ đi kèm sau cài đặt:**
   - `ananFormat-Updater.exe`: Kiểm tra và cập nhật phiên bản độc lập không cần mở Word (hỗ trợ Online qua `latest.json` và Offline qua tệp `.zip`).
   - `ananFormat-Repair.exe`: Tự chẩn đoán và sửa 6 lỗi thường gặp khiến Add-in không hiển thị trên thanh menu Word (`Zone.Identifier`, COM HKCU 32/64-bit, `LoadBehavior = 3`, `DisabledItems`/`CrashingAddinList`, Trust Center và `.dotm` xung đột, môi trường `.NET`/quyền ghi).

Xem hướng dẫn chi tiết tại [HDSD_CaiDat.txt](./HDSD_CaiDat.txt).
