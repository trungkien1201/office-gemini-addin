"use strict";

const { normalizeSubjectName } = require("../utils");

const DEFAULT_QUALITIES = [
  "Yêu nước",
  "Nhân ái",
  "Chăm chỉ",
  "Trung thực",
  "Trách nhiệm"
];

const SUBJECT_PROFILES = {
  "Toán": {
    canonicalSubject: "Toán",
    defaultTotalDuration: 35,
    phases: [
      {
        phase: "warm_up",
        name: "Khởi động",
        defaultDurationMinutes: 5,
        guidance: "Tạo hứng thú, kết nối kiến thức cũ hoặc tình huống thực tế dẫn vào bài học toán."
      },
      {
        phase: "explore",
        name: "Khám phá (Hình thành kiến thức mới)",
        defaultDurationMinutes: 12,
        guidance: "Quan sát trực quan, thao tác đồ dùng học tập, hình thành khái niệm/quy tắc toán học mới từ SGK."
      },
      {
        phase: "practice",
        name: "Luyện tập - Thực hành",
        defaultDurationMinutes: 13,
        guidance: "Giải các bài tập theo thứ tự trong SGK, củng cố kỹ năng tính toán và tư duy logic."
      },
      {
        phase: "apply",
        name: "Vận dụng",
        defaultDurationMinutes: 5,
        guidance: "Giải quyết vấn đề thực tế gắn với kiến thức vừa học, trò chơi củng cố nhanh."
      }
    ],
    pedagogyFocus: "Ưu tiên mô hình trực quan (đồ dùng, hình vẽ SGK), thao tác cụ thể, suy luận toán học và ngôn ngữ toán học chuẩn xác."
  },
  "Tiếng Việt": {
    canonicalSubject: "Tiếng Việt",
    defaultTotalDuration: 35,
    phases: [
      {
        phase: "warm_up",
        name: "Khởi động",
        defaultDurationMinutes: 5,
        guidance: "Hát, đố vui hoặc quan sát tranh chủ điểm để dẫn dắt vào bài đọc/viết."
      },
      {
        phase: "explore",
        name: "Khám phá (Đọc / Viết / Luyện từ và câu)",
        defaultDurationMinutes: 15,
        guidance: "Đọc mẫu, luyện đọc từ khó, câu dài, tìm hiểu nghĩa từ và nội dung chính của bài đọc trong SGK."
      },
      {
        phase: "practice",
        name: "Luyện tập",
        defaultDurationMinutes: 10,
        guidance: "Đọc diễn cảm, trả lời câu hỏi đọc hiểu trong SGK, luyện tập theo mẫu câu hoặc bài tập chính tả."
      },
      {
        phase: "apply",
        name: "Vận dụng",
        defaultDurationMinutes: 5,
        guidance: "Liên hệ bản thân, chia sẻ cảm xúc, đóng vai hoặc mở rộng vốn từ."
      }
    ],
    pedagogyFocus: "Phát triển 4 kỹ năng Đọc - Viết - Nói - Nghe; chú trọng đọc diễn cảm và cảm thụ văn học phù hợp lứa tuổi."
  },
  "Tự nhiên và Xã hội": {
    canonicalSubject: "Tự nhiên và Xã hội",
    defaultTotalDuration: 35,
    phases: [
      {
        phase: "warm_up",
        name: "Khởi động",
        defaultDurationMinutes: 5,
        guidance: "Quan sát hiện tượng xung quanh, trò chơi đố vui kích hoạt trải nghiệm thực tế của học sinh."
      },
      {
        phase: "explore",
        name: "Khám phá",
        defaultDurationMinutes: 12,
        guidance: "Quan sát tranh ảnh trong SGK, thảo luận nhóm để nhận biết hiện tượng tự nhiên/xã hội."
      },
      {
        phase: "practice",
        name: "Thực hành",
        defaultDurationMinutes: 13,
        guidance: "Phân loại, xử lý tình huống, thực hiện thao tác an toàn hoặc kỹ năng sống nêu trong bài học."
      },
      {
        phase: "apply",
        name: "Vận dụng",
        defaultDurationMinutes: 5,
        guidance: "Vận dụng hành vi đúng vào cuộc sống hàng ngày ở gia đình, trường học và cộng đồng."
      }
    ],
    pedagogyFocus: "Học qua quan sát, trải nghiệm và liên hệ thực tế môi trường sống; rèn luyện thói quen giữ gìn vệ sinh và an toàn."
  },
  "Đạo đức": {
    canonicalSubject: "Đạo đức",
    defaultTotalDuration: 35,
    phases: [
      {
        phase: "warm_up",
        name: "Khởi động",
        defaultDurationMinutes: 5,
        guidance: "Bài hát, kể chuyện ngắn hoặc tình huống đạo đức tạo cảm xúc tích cực."
      },
      {
        phase: "explore",
        name: "Khám phá",
        defaultDurationMinutes: 10,
        guidance: "Phân tích hành vi nhân vật trong tranh/truyện SGK, nhận diện chuẩn mực hành vi đạo đức."
      },
      {
        phase: "practice",
        name: "Luyện tập",
        defaultDurationMinutes: 15,
        guidance: "Bày tỏ ý kiến (đồng tình/không đồng tình), xử lý tình huống, sắm vai thực hành hành vi tốt."
      },
      {
        phase: "apply",
        name: "Vận dụng",
        defaultDurationMinutes: 5,
        guidance: "Cam kết thực hiện hành vi chuẩn mực trong đời sống thường ngày; lập kế hoạch rèn luyện cá nhân."
      }
    ],
    pedagogyFocus: "Chuyển hóa nhận thức thành tình cảm và hành vi đạo đức cụ thể; tôn trọng cảm xúc và ý kiến của học sinh."
  },
  "Hoạt động trải nghiệm": {
    canonicalSubject: "Hoạt động trải nghiệm",
    defaultTotalDuration: 35,
    phases: [
      {
        phase: "warm_up",
        name: "Khởi động",
        defaultDurationMinutes: 5,
        guidance: "Sinh hoạt tập thể, bài hát truyền cảm hứng tạo không khí sôi nổi và gắn kết."
      },
      {
        phase: "explore",
        name: "Khám phá",
        defaultDurationMinutes: 10,
        guidance: "Chia sẻ kinh nghiệm cá nhân theo chủ đề SGK, nhận diện cảm xúc và hành vi của bản thân."
      },
      {
        phase: "practice",
        name: "Luyện tập - Thực hành",
        defaultDurationMinutes: 12,
        guidance: "Thực hành kỹ năng theo nhóm: làm sản phẩm trải nghiệm, đóng vai, chia sẻ giải pháp."
      },
      {
        phase: "apply",
        name: "Vận dụng",
        defaultDurationMinutes: 8,
        guidance: "Đánh giá hoạt động, cam kết rèn luyện tại gia đình và trường lớp; lan tỏa thông điệp tích cực."
      }
    ],
    pedagogyFocus: "Lấy học sinh làm trung tâm, thúc đẩy sự tự giác, hợp tác nhóm, rèn luyện kỹ năng sống và tư duy tự chủ."
  },
  "Generic": {
    canonicalSubject: "Môn học chung",
    defaultTotalDuration: 35,
    phases: [
      {
        phase: "warm_up",
        name: "Khởi động",
        defaultDurationMinutes: 5,
        guidance: "Kết nối bài học, tạo tâm thế tích cực cho học sinh."
      },
      {
        phase: "explore",
        name: "Khám phá (Hình thành kiến thức mới)",
        defaultDurationMinutes: 12,
        guidance: "Nghiên cứu tài liệu SGK, hình thành kiến thức và kỹ năng mới."
      },
      {
        phase: "practice",
        name: "Luyện tập - Thực hành",
        defaultDurationMinutes: 13,
        guidance: "Củng cố kiến thức qua bài tập và thực hành theo nội dung SGK."
      },
      {
        phase: "apply",
        name: "Vận dụng",
        defaultDurationMinutes: 5,
        guidance: "Liên hệ thực tiễn và mở rộng hiểu biết."
      }
    ],
    pedagogyFocus: "Bám sát yêu cầu cần đạt của chương trình GDPT 2018 và nội dung bài học trong SGK."
  }
};

function getSubjectProfile(subjectName) {
  const canonical = normalizeSubjectName(subjectName);
  if (SUBJECT_PROFILES[canonical]) {
    return SUBJECT_PROFILES[canonical];
  }
  return {
    ...SUBJECT_PROFILES.Generic,
    canonicalSubject: canonical || subjectName || "Môn học chung"
  };
}

module.exports = {
  SUBJECT_PROFILES,
  DEFAULT_QUALITIES,
  getSubjectProfile
};
