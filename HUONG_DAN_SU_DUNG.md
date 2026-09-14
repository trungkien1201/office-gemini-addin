# Hướng Dẫn Sử Dụng Gemini Office 2019 Add-in

Trợ lý AI Sidebar cho **Microsoft Word 2019** và **Excel 2019**, không dùng VBA Macro, hỗ trợ cả **Google AI Studio (Gemini)** và **9router API**.

---

## 1. Khởi Động Server (Mỗi khi dùng Office)

Chạy file: `C:\Users\Admin\.gemini\antigravity-ide\scratch\office-gemini-addin\khoi_dong_addin.bat`  
(Cửa sổ đen hiện lên báo `🚀 Gemini Office Add-in Server đang chạy tại: https://localhost:3000...` là xong).

---

## 2. Mở Add-in Trong Word hoặc Excel 2019

### Cách 1: Trên thanh Menu Ribbon (Tự động)
1. Mở một tài liệu Word hoặc bảng tính Excel mới.
2. Nhìn lên thanh Menu trên cùng (cùng hàng với Home, Insert), bạn sẽ thấy tab mới mang tên **✦ Gemini AI**.
3. Bấm vào nút **Mở Gemini** -> Bảng phụ bên phải (Sidebar) sẽ hiện ra.

### Cách 2: Nếu chưa thấy Tab (qua Insert Add-ins)
1. Vào menu **Insert (Chèn)** -> chọn **My Add-ins (Tiện ích bổ sung của tôi)**.
2. Chọn mục **Developer Add-ins** hoặc **Shared Folder (Thư mục chia sẻ)**.
3. Nhấp đúp vào **Gemini Assistant**.

---

## 3. Cấu Hình API (Chỉ làm 1 lần đầu)

1. Trên bảng phụ bên phải, bấm vào tab **⚙️ Cài Đặt**.
2. **Chọn nguồn API:**
   - **Google AI Studio:** Dán API Key lấy từ `https://aistudio.google.com/app/apikey`. Chọn model `gemini-2.5-flash`.
   - **9router:** Chọn mục 9router, nhập Base URL (ví dụ `https://api.9router.com/v1`), dán API Key và nhập tên model.
3. Bấm **Lưu cài đặt**, sau đó bấm **🧪 Kiểm tra kết nối**. Thấy báo xanh là thành công.

---

## 4. Các Tính Năng Sử Dụng Nhanh

- **Dịch thuật / Tóm tắt / Trau chuốt văn phong:**
  1. Bôi đen đoạn văn bản trong Word hoặc các ô trong Excel.
  2. Bấm nút **📥 Lấy vùng chọn** (hoặc bấm thẳng vào các nút tác vụ như 🇻🇳 Dịch sang Tiếng Việt, 📌 Tóm tắt ngắn gọn).
  3. Kết quả AI trả về trong ô -> Bấm **🔄 Thay thế vùng chọn** để chèn đè lên vùng đang chọn, hoặc **➕ Chèn bên dưới**.
- **Chat tự do & Soạn thảo:**
  1. Chuyển sang tab **💬 Chat**.
  2. Tích chọn "Kèm văn bản đang chọn làm ngữ cảnh" nếu muốn hỏi về nội dung tài liệu.
  3. Gõ câu hỏi và trò chuyện trực tiếp.
- **Chế độ Sáng/Tối:** Bấm nút biểu tượng **🌓** ở góc trên cùng bên phải sidebar.
