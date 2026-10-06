"use strict";

/**
 * Library Strategy (Tiết Thư viện: Hoạt động đọc sách / Chuẩn bị)
 * Guided reading and library environment skills (total 35 minutes).
 */
const libraryStrategy = {
  type: "library_activity",
  name: "Chiến lược dạy học Tiết Thư viện",
  defaultDuration: 35,
  resolvePhases(subType = "library_activity") {
    if (subType === "library_preparation") {
      return [
        { phaseId: "khoi_dong", name: "Khởi động và Giới thiệu không gian thư viện", suggestedDuration: 5, description: "Tạo sự hào hứng với thế giới sách; giới thiệu nội quy thư viện." },
        { phaseId: "huong_dan_chon_sach", name: "Hướng dẫn chọn sách theo mã màu/chủ đề", suggestedDuration: 15, description: "Giáo viên hướng dẫn cách tìm sách theo trình độ đọc và sở thích; cách giữ gìn sách cẩn thận." },
        { phaseId: "thuc_hanh_tim_sach", name: "Thực hành tìm sách và Trưng bày", suggestedDuration: 10, description: "Học sinh thực hành chọn sách và sắp xếp sách đúng vị trí trên kệ." },
        { phaseId: "cung_co", name: "Củng cố và Dặn dò", suggestedDuration: 5, description: "Nhắc lại quy ước mượn trả sách; dặn dò cho tiết đọc tuần sau." }
      ];
    }
    // Default reading activity
    return [
      { phaseId: "khoi_dong", name: "Khởi động và Giới thiệu cuốn sách", suggestedDuration: 5, description: "Giới thiệu cuốn sách hay trong tuần qua trang bìa, tựa đề, tranh minh họa." },
      { phaseId: "doc_mau", name: "Đọc mẫu hoặc Đọc cùng nhau", suggestedDuration: 10, description: "Giáo viên đọc diễn cảm đoạn trích hấp dẫn; học sinh lắng nghe và dự đoán diễn biến." },
      { phaseId: "doc_ca_nhan_nhom", name: "Học sinh đọc cá nhân hoặc theo cặp", suggestedDuration: 15, description: "Học sinh say sưa đọc cuốn sách mình đã chọn; giáo viên đến hỗ trợ học sinh đọc chậm." },
      { phaseId: "chia_se_cam_nhan", name: "Chia sẻ cảm nhận về trang sách", suggestedDuration: 5, description: "Học sinh kể lại nhân vật hoặc chi tiết mình thích nhất; vẽ hoặc viết cảm nghĩ ngắn." }
    ];
  },
  buildPromptGuidelines({ item, sourceBundle, blueprint }) {
    return [
      "- Tuân thủ quy trình tiết thư viện: Giới thiệu -> Đọc tương tác -> Đọc cá nhân/nhóm -> Chia sẻ cảm nhận.",
      "- Xây dựng thói quen đọc sách tích cực, kỹ năng chọn sách và giữ gìn sách cẩn thận."
    ].join("\n");
  }
};

module.exports = { libraryStrategy };
