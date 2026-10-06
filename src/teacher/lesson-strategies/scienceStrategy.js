"use strict";

/**
 * Science Strategy (Tự nhiên và Xã hội / Khoa học)
 * Inquiry-based learning with observation and real-world connection (total 35 minutes).
 */
const scienceStrategy = {
  type: "discovery",
  name: "Chiến lược dạy học Tiết Tự nhiên và Xã hội",
  defaultDuration: 35,
  phases: [
    {
      phaseId: "khoi_dong",
      name: "Khởi động",
      suggestedDuration: 4,
      description: "Tạo hứng thú, gợi mở vấn đề bài học qua bài hát, câu đố hoặc tình huống đời sống thực tế."
    },
    {
      phaseId: "kham_pha",
      name: "Khám phá (Quan sát và Nhận biết)",
      suggestedDuration: 12,
      description: "Học sinh quan sát tranh ảnh, video hoặc vật thật trong SGK; thảo luận nhóm phát hiện đặc điểm, sự vật, hiện tượng."
    },
    {
      phaseId: "thuc_hanh_thao_luan",
      name: "Thực hành và Xử lý tình huống",
      suggestedDuration: 14,
      description: "Học sinh đóng vai, xử lý tình huống thực tế, vẽ sơ đồ hoặc hoàn thành phiếu học tập; chia sẻ kết quả trước lớp."
    },
    {
      phaseId: "van_dung",
      name: "Vận dụng vào cuộc sống",
      suggestedDuration: 5,
      description: "Liên hệ hành vi thực tế bảo vệ sức khỏe, môi trường hoặc gia đình/nhà trường; cam kết hành động cụ thể."
    }
  ],
  buildPromptGuidelines({ item, sourceBundle, blueprint }) {
    return [
      "- Tuân thủ quy trình 4 bước: Khởi động -> Khám phá quan sát -> Thực hành xử lý tình huống -> Vận dụng cuộc sống.",
      "- Phải dựa trên tranh ảnh và câu hỏi trong SGK TNXH.",
      "- Rút ra bài học hành vi cụ thể (an toàn, vệ sinh, giao tiếp, bảo vệ môi trường)."
    ].join("\n");
  }
};

module.exports = { scienceStrategy };
