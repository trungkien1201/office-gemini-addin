# Hướng dẫn Cài đặt & Đóng gói Gemini Office Suite (Word & Excel VSTO)

## 1. Cài đặt 1-Click cho Giáo viên (Khuyên dùng)

1. Đóng hoàn toàn **Microsoft Word** và **Microsoft Excel**.
2. Chạy tệp **`GeminiOfficeSuite_Setup.exe`** (trong thư mục `dist\installer\`).
3. Chọn **Yes** khi Windows hỏi quyền quản trị (UAC) để bộ cài tự động:
   - Kiểm tra các thành phần nền (`.NET 4.8`, `VSTO 2010 Runtime`, `Edge WebView2 Runtime`).
   - Tin cậy chứng chỉ ký số nội bộ (`AiOfficeVstoDev.cer`) vào `Trusted Root` & `Trusted Publishers` (không bị hỏi cảnh báo ClickOnce khi mở Word/Excel).
   - Đăng ký cả 2 Add-in cho **Word** và **Excel** (có thể bỏ chọn nếu chỉ muốn cài 1 ứng dụng).
4. Mở lại **Word** hoặc **Excel** -> vào tab **Gemini AI** trên thanh Ribbon để sử dụng.

---

## 2. Cài đặt thủ công bằng ClickOnce (nếu không dùng `GeminiOfficeSuite_Setup.exe`)

Trong thư mục `dist\installer\`:

- **Cách nhanh (IT/Admin):** Nhấp đúp `install_all.bat` (hoặc chạy bằng quyền Administrator) để tự động tin cậy chứng chỉ và cài cả Word + Excel Add-in.
- **Cách từng phần:**
  1. Nhấp đúp `AiOfficeVstoDev.cer` -> **Install Certificate...** -> chọn **Local Machine** (hoặc Current User) -> đặt vào **Trusted Root Certification Authorities** và **Trusted Publishers**.
  2. Chạy `Word\setup.exe` để cài Add-in cho Word.
  3. Chạy `Excel\setup.exe` để cài Add-in cho Excel.

---

## 3. Thành phần nền yêu cầu (Prerequisites)

Bộ cài `setup.exe` của Microsoft sẽ tự tải khi thiếu nếu máy có mạng. Nếu cần cài offline trước cho phòng máy/trường học, tải tại:

- **Microsoft .NET Framework 4.8 Runtime:**
  https://dotnet.microsoft.com/en-us/download/dotnet-framework/net48
- **Visual Studio 2010 Tools for Office Runtime (VSTOR 2010):**
  https://www.microsoft.com/en-us/download/details.aspx?id=105522
- **Microsoft Edge WebView2 Runtime (Evergreen):**
  https://developer.microsoft.com/en-us/microsoft-edge/webview2/

Yêu cầu hệ điều hành: **Windows 10 / Windows 11** và **Microsoft Office 2016 / 2019 / 2021 / Microsoft 365** (Desktop).

---

## 4. Gỡ cài đặt (1-Click Uninstall)

- **Nếu cài bằng `GeminiOfficeSuite_Setup.exe`:**
  Mở **Windows Settings -> Apps -> Installed apps** -> tìm **`Gemini Office Suite (Word & Excel VSTO)`** -> bấm **Uninstall**. Bộ gỡ sẽ tự động hủy đăng ký cả Word và Excel Add-in.
- **Nếu cài bằng `install_all.bat` hoặc `setup.exe`:**
  Chạy `uninstall_all.bat` hoặc gỡ từng mục `Gemini Office Suite - Word Add-in` / `Gemini Office Suite - Excel Add-in` trong **Windows Settings -> Apps**.

---

## 5. Đóng gói lại bộ cài từ mã nguồn (Dành cho Quản trị / Developer)

Yêu cầu máy build có **Visual Studio (kèm Office/VSTO developer tools)** và tùy chọn **Inno Setup 6** (`ISCC.exe`).

Mở PowerShell tại thư mục `AI C# VSTO + WebView2` và chạy:

```powershell
powershell -ExecutionPolicy Bypass -File .\scripts\package_vsto_installer.ps1
```

Các tùy chọn hữu ích:
- `-Revision 1`: tăng version lên `1.0.0.1` cho bản phát hành mới.
- `-SkipBuild`: bỏ qua bước build solution nếu vừa build Release xong.
- `-SkipInnoSetup`: chỉ xuất ClickOnce `Word\` và `Excel\` mà không đóng gói `GeminiOfficeSuite_Setup.exe`.

Kết quả sau khi đóng gói nằm tại `dist\installer\`:
- `GeminiOfficeSuite_Setup.exe` (bộ cài 1-click tổng hợp)
- `Word\setup.exe`, `Word\AiOffice.WordAddin.vsto`
- `Excel\setup.exe`, `Excel\AiOffice.ExcelAddin.vsto`
- `AiOfficeVstoDev.cer`, `install_all.bat`, `uninstall_all.bat`
