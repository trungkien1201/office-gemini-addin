"use strict";

/**
 * Writing Strategy (Tiếng Việt: Viết đoạn / Tập làm văn)
 * Step-by-step composition guidance (total 35 minutes).
 */
const writingStrategy = {
  type: "writing",
  name: "Chiến lược dạy học Tiết Viết đoạn / Tập làm văn",
  defaultDuration: 35,
  phases: [
    {
      phaseId: "khoi_dong",
      name: "Khởi động",
      suggestedDuration: 3,
      description: "Khơi gợi cảm xúc, vốn sống của học sinh về chủ đề viết bằng hình ảnh, câu hỏi gợi mở."
    },
    {
      phaseId: "phan_tich_yeu_cau",
      name: "Tìm hiểu yêu cầu và Phân tích mẫu",
      suggestedDuration: 8,
      description: "Đọc đề bài và gợi ý trong SGK; phân tích đoạn văn mẫu hoặc các câu hỏi gợi ý; xác định bố cục đoạn văn."
    },
    {
      phaseId: "lap_y_viet_nhap",
      name: "Lập ý và Viết đoạn văn",
      suggestedDuration: 12,
      description: "Học sinh lập dàn ý vắn tắt; viết đoạn văn vào vở nháp hoặc phiếu học tập; giáo viên quan sát hỗ trợ học sinh gặp khó khăn."
    },
    {
      phaseId: "chia_se_gop_y",
      name: "Chia sẻ và Góp ý sản phẩm",
      suggestedDuration: 8,
      description: "Một số học sinh đọc đoạn văn trước lớp; giáo viên và học sinh nhận xét theo các tiêu chí (đúng chủ đề, câu văn mạch lạc, dùng từ hay)."
    },
    {
      phaseId: "chinh_sua_hoan_thien",
      name: "Chỉnh sửa và Củng cố",
      suggestedDuration: 4,
      description: "Học sinh tự sửa chữa lỗi câu, dùng từ, chính tả trong bài của mình; giáo viên dặn dò hoàn thiện bài viết."
    }
  ],
  buildPromptGuidelines({ item, sourceBundle, blueprint }) {
    return [
      "- Tuân thủ quy trình 5 bước: Khởi động -> Phân tích mẫu -> Lập ý & Viết nháp -> Chia sẻ góp ý -> Chỉnh sửa hoàn thiện.",
      "- Cung cấp hệ thống câu hỏi gợi ý chi tiết để học sinh dễ hình thành đoạn văn.",
      "- Nêu rõ tiêu chí nhận xét đánh giá bài viết (nội dung, câu từ, diễn đạt, sáng tạo)."
    ].join("\n");
  }
};

module.exports = { writingStrategy };
