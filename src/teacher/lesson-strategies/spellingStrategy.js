"use strict";

/**
 * Spelling Listen-Write Strategy (Tiếng Việt: Nghe - viết / Chính tả)
 * Standard primary pedagogical structure for spelling lessons (total 35 minutes).
 */
const spellingStrategy = {
  type: "spelling_listen_write",
  name: "Chiến lược dạy học Tiết Chính tả (Nghe - viết)",
  defaultDuration: 35,
  phases: [
    {
      phaseId: "khoi_dong",
      name: "Khởi động",
      suggestedDuration: 3,
      description: "Tạo tâm thế học tập qua trò chơi khởi động hoặc hát/đọc vần ngắn liên quan đến bài viết."
    },
    {
      phaseId: "chuan_bi_viet",
      name: "Chuẩn bị viết (Tìm hiểu đoạn viết)",
      suggestedDuration: 7,
      description: "Giáo viên đọc mẫu đoạn viết; học sinh đọc lại; tìm hiểu nội dung đoạn viết, số dòng, cách trình bày thơ hoặc văn xuôi."
    },
    {
      phaseId: "luyen_tu_kho",
      name: "Luyện viết từ khó và phân tích âm vần",
      suggestedDuration: 5,
      description: "Học sinh tìm và nêu từ ngữ dễ viết sai (dấu thanh, phụ âm đầu, vần khó); luyện viết vào bảng con hoặc nháp."
    },
    {
      phaseId: "nghe_viet",
      name: "Nghe - viết bài chính tả",
      suggestedDuration: 12,
      description: "Giáo viên đọc từng cụm từ/dòng thơ rõ ràng, tốc độ vừa phải; học sinh lắng nghe và viết vào vở; nhắc nhở tư thế ngồi viết."
    },
    {
      phaseId: "soat_loi",
      name: "Soát lỗi và sửa lỗi",
      suggestedDuration: 4,
      description: "Giáo viên đọc lại toàn bài cho học sinh soát; học sinh đổi vở chéo nhau hoặc tự soát đối chiếu SGK; thống kê và chữa lỗi phổ biến."
    },
    {
      phaseId: "bai_tap_chinh_ta",
      name: "Bài tập chính tả và Vận dụng",
      suggestedDuration: 4,
      description: "Làm bài tập phân biệt chính tả theo SGK (ví dụ phân biệt c/k, ch/tr, s/x, dấu hỏi/ngã); củng cố bài học."
    }
  ],
  buildPromptGuidelines({ item, sourceBundle, blueprint }) {
    return [
      "- Tuân thủ quy trình 6 bước chính tả: Khởi động -> Tìm hiểu đoạn viết -> Luyện từ khó -> Nghe - viết -> Soát lỗi -> Bài tập chính tả.",
      "- Phải trích dẫn chính xác đoạn thơ hoặc đoạn văn cần nghe-viết từ SGK (ví dụ bài 'Em yêu mùa hè').",
      "- Nêu rõ các từ khó cần phân tích cấu tạo âm vần (ví dụ: phụ âm đầu, vần, thanh điệu) và viết bảng con.",
      "- Hướng dẫn quy cách trình bày (thơ thì lùi mấy ô, chữ đầu dòng viết hoa, dấu câu).",
      "- Phải có bài tập chính tả bổ trợ theo chương trình."
    ].join("\n");
  }
};

module.exports = { spellingStrategy };
