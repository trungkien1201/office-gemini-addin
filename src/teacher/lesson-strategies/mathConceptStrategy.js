"use strict";

/**
 * Math Concept Strategy (Toán: Bài mới / Khái niệm)
 * Constructivist problem solving and rule formation (total 35 minutes).
 */
const mathConceptStrategy = {
  type: "concept",
  name: "Chiến lược dạy học Tiết Toán Hình thành kiến thức mới",
  defaultDuration: 35,
  phases: [
    {
      phaseId: "khoi_dong",
      name: "Khởi động",
      suggestedDuration: 5,
      description: "Tình huống thực tế hoặc trò chơi toán học dẫn dắt vào vấn đề cần giải quyết của bài mới."
    },
    {
      phaseId: "kham_pha",
      name: "Khám phá (Hình thành kiến thức mới)",
      suggestedDuration: 15,
      description: "Thao tác trên đồ dùng trực quan/mô hình; phân tích quy luật/công thức/thuật toán; rút ra nhận xét hoặc quy tắc toán học."
    },
    {
      phaseId: "luyen_tap_co_ban",
      name: "Hoạt động / Luyện tập cơ bản",
      suggestedDuration: 10,
      description: "Học sinh làm các bài tập nhận diện và vận dụng trực tiếp kiến thức vừa học (Bài 1, Bài 2 SGK)."
    },
    {
      phaseId: "van_dung",
      name: "Vận dụng và Củng cố",
      suggestedDuration: 5,
      description: "Giải bài toán thực tế đơn giản ứng dụng kiến thức vừa học; tổng kết bài và dặn dò."
    }
  ],
  buildPromptGuidelines({ item, sourceBundle, blueprint }) {
    return [
      "- Tuân thủ quy trình 4 bước: Khởi động -> Khám phá hình thành kiến thức -> Luyện tập cơ bản -> Vận dụng.",
      "- Mọi phép tính, con số và công thức toán học phải chính xác tuyệt đối; nêu rõ từng bước tính toán mẫu.",
      "- Mô tả rõ đồ dùng trực quan (que tính, bảng trăm, hình vẽ) dùng trong phần khám phá."
    ].join("\n");
  }
};

module.exports = { mathConceptStrategy };
