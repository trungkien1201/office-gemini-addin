"use strict";

/**
 * Math Reinforcement Strategy (Toán: Tăng cường / Ôn tập phân hóa)
 * Tailored differentiation and remediation (total 35 minutes).
 */
const mathReinforcementStrategy = {
  type: "reinforcement",
  name: "Chiến lược dạy học Tiết Toán Tăng cường",
  defaultDuration: 35,
  phases: [
    {
      phaseId: "khoi_dong",
      name: "Khởi động và Nhắc lại kiến thức",
      suggestedDuration: 3,
      description: "Tạo không khí học tập tích cực; nhắc lại các kiến thức trọng tâm đã học trong các tiết trước."
    },
    {
      phaseId: "dinh_vi_kho_khan",
      name: "Hệ thống hóa kiến thức và Định vị lỗi sai",
      suggestedDuration: 7,
      description: "Giáo viên nêu các lỗi học sinh hay mắc phải trong tuần; làm mẫu lại dạng toán hay nhầm lẫn."
    },
    {
      phaseId: "luyen_tap_phan_hoa",
      name: "Luyện tập phân hóa (Vừa sức & Nâng cao)",
      suggestedDuration: 20,
      description: "Chia nhóm nhiệm vụ: Nhóm cần hỗ trợ làm bài tập cơ bản củng cố kỹ năng tính toán; Nhóm khá giỏi làm bài toán phát triển tư duy, ứng dụng thực tế."
    },
    {
      phaseId: "tro_choi_cung_co",
      name: "Trò chơi củng cố và Đánh giá tiến bộ",
      suggestedDuration: 5,
      description: "Trò chơi học tập kiểm tra nhanh kết quả; biểu dương tinh thần cố gắng của từng học sinh."
    }
  ],
  buildPromptGuidelines({ item, sourceBundle, blueprint }) {
    return [
      "- Tuân thủ quy trình 4 bước: Khởi động -> Hệ thống hóa lỗi sai -> Luyện tập phân hóa -> Trò chơi củng cố.",
      "- Phải có 2 tuyến bài tập rõ ràng: Bài tập cơ bản (dành cho HS cần hỗ trợ) và Bài tập nâng cao/mở rộng (dành cho HS khá giỏi).",
      "- Các bài toán phải bám sát những bài đã học trước đó trong tuần theo Lesson Blueprint, không lấy kiến thức của tuần sau."
    ].join("\n");
  }
};

module.exports = { mathReinforcementStrategy };
