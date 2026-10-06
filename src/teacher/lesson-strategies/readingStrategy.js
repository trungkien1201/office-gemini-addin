"use strict";

/**
 * Reading Strategy (Tiếng Việt: Đọc / Luyện đọc)
 * Standard primary school reading pedagogical phases (total 35 minutes).
 */
const readingStrategy = {
  type: "reading",
  name: "Chiến lược dạy học Tiết Đọc",
  defaultDuration: 35,
  phases: [
    {
      phaseId: "khoi_dong",
      name: "Khởi động",
      suggestedDuration: 5,
      description: "Tạo hứng thú, kết nối trải nghiệm thực tế với chủ đề bài đọc qua tranh ảnh, câu đố hoặc bài hát."
    },
    {
      phaseId: "kham_pha_luyen_doc",
      name: "Khám phá và Luyện đọc đúng",
      suggestedDuration: 12,
      description: "Giáo viên đọc mẫu diễn cảm; hướng dẫn chia đoạn; luyện phát âm từ khó/dễ lẫn; luyện đọc câu dài/ngắt nghỉ."
    },
    {
      phaseId: "tim_hieu_bai",
      name: "Tìm hiểu bài đọc",
      suggestedDuration: 10,
      description: "Tổ chức học sinh trả lời các câu hỏi trong SGK; giải nghĩa từ ngữ; rút ra nội dung chính và ý nghĩa bài đọc."
    },
    {
      phaseId: "luyen_doc_lai",
      name: "Luyện đọc lại và Đọc diễn cảm",
      suggestedDuration: 5,
      description: "Hướng dẫn giọng đọc phù hợp với từng đoạn/nhân vật; học sinh luyện đọc theo cặp hoặc nhóm; thi đọc trước lớp."
    },
    {
      phaseId: "van_dung",
      name: "Vận dụng và Củng cố",
      suggestedDuration: 3,
      description: "Liên hệ thực tế bản thân; nêu cảm xúc sau bài học; dặn dò chuẩn bị cho tiết học sau."
    }
  ],
  buildPromptGuidelines({ item, sourceBundle, blueprint }) {
    return [
      "- Tuân thủ quy trình 5 bước của tiết Đọc: Khởi động -> Khám phá & Luyện đọc đúng -> Tìm hiểu bài -> Luyện đọc lại -> Vận dụng.",
      "- Phải chỉ định rõ đoạn đọc, các từ ngữ khó phát âm, câu dài cần ngắt nghỉ hơi theo ngữ liệu SGK.",
      "- Câu hỏi tìm hiểu bài phải bám sát câu hỏi trong SGK hoặc ngữ liệu đính kèm, không sáng tác câu hỏi tùy tiện.",
      "- Cụ thể hóa lời nói của giáo viên và câu trả lời dự kiến của học sinh; tuyệt đối không dùng câu mơ hồ chung chung."
    ].join("\n");
  }
};

module.exports = { readingStrategy };
