"use strict";

/**
 * Vocabulary & Grammar Strategy (Tiếng Việt: Luyện từ và câu)
 * Structured inductive/deductive grammar learning (total 35 minutes).
 */
const vocabularyGrammarStrategy = {
  type: "vocabulary_grammar",
  name: "Chiến lược dạy học Tiết Luyện từ và câu",
  defaultDuration: 35,
  phases: [
    {
      phaseId: "khoi_dong",
      name: "Khởi động",
      suggestedDuration: 4,
      description: "Trò chơi ngôn ngữ hoặc đố vui kết nối vốn từ hiện có của học sinh với chủ điểm bài học."
    },
    {
      phaseId: "nhan_dien_ngu_lieu",
      name: "Khám phá ngữ liệu và Nhận diện hiện tượng",
      suggestedDuration: 10,
      description: "Đọc ngữ liệu mẫu trong SGK; phân tích đặc điểm từ ngữ/câu; rút ra ghi nhớ hoặc quy tắc ngữ pháp."
    },
    {
      phaseId: "luyen_tap_thuc_hanh",
      name: "Luyện tập thực hành",
      suggestedDuration: 16,
      description: "Giải quyết các bài tập trong SGK (tìm từ, phân loại từ, đặt câu, dùng từ đúng ngữ cảnh) qua làm việc cá nhân, cặp, nhóm."
    },
    {
      phaseId: "van_dung_cung_co",
      name: "Vận dụng và Củng cố",
      suggestedDuration: 5,
      description: "Đặt câu với từ vừa học áp dụng vào tình huống giao tiếp thực tế; tổng kết nội dung tiết học."
    }
  ],
  buildPromptGuidelines({ item, sourceBundle, blueprint }) {
    return [
      "- Tuân thủ quy trình 4 bước: Khởi động -> Khám phá ngữ liệu -> Luyện tập thực hành -> Vận dụng củng cố.",
      "- Liệt kê cụ thể từng bài tập từ SGK kèm đáp án mẫu và hướng dẫn sửa lỗi phổ biến.",
      "- Khuyến khích học sinh đặt câu sáng tạo, vận dụng từ ngữ vào giao tiếp hàng ngày."
    ].join("\n");
  }
};

module.exports = { vocabularyGrammarStrategy };
