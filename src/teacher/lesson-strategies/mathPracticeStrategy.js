"use strict";

/**
 * Math Practice Strategy (Toán: Luyện tập / Luyện tập chung)
 * Deep drill, procedural fluency, and problem-solving (total 35 minutes).
 */
const mathPracticeStrategy = {
  type: "practice",
  name: "Chiến lược dạy học Tiết Toán Luyện tập",
  defaultDuration: 35,
  phases: [
    {
      phaseId: "khoi_dong",
      name: "Khởi động",
      suggestedDuration: 4,
      description: "Ôn lại nhanh quy tắc, bảng tính hoặc công thức trọng tâm qua trò chơi (Ví dụ: Bắn tên, Đố bạn)."
    },
    {
      phaseId: "luyen_tap_thuc_hanh",
      name: "Luyện tập - Thực hành từng bài toán",
      suggestedDuration: 25,
      description: "Thực hiện tuần tự các bài tập trong SGK (Bài 1: Tính nhẩm/đặt tính; Bài 2: So sánh/tìm thành phần; Bài 3: Giải toán có lời văn; Bài 4: Bài toán tư duy/vận dụng). Từng bài có chữa bài, giải thích cách làm và lưu ý lỗi sai."
    },
    {
      phaseId: "cung_co_van_dung",
      name: "Củng cố và Vận dụng",
      suggestedDuration: 6,
      description: "Khái quát các dạng toán đã luyện tập; giao nhiệm vụ vận dụng thực tế; dặn dò chuẩn bị tiết sau."
    }
  ],
  buildPromptGuidelines({ item, sourceBundle, blueprint }) {
    return [
      "- Tuân thủ quy trình 3 bước: Khởi động -> Luyện tập thực hành từng bài tập -> Củng cố vận dụng.",
      "- Phải giải chi tiết từng bài tập trong SGK (Bài 1, Bài 2, Bài 3,...), kèm theo lời giải, phép tính, đáp số chính xác 100%.",
      "- Phải phân tích phương pháp giải và lưu ý các lỗi sai thường gặp của học sinh cho từng bài tập."
    ].join("\n");
  }
};

module.exports = { mathPracticeStrategy };
