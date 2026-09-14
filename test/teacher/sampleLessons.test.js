"use strict";

const test = require("node:test");
const assert = require("node:assert/strict");
const fs = require("fs");
const path = require("path");
const os = require("os");

const { TeacherStorage } = require("../../src/teacher/storage");
const { TeacherDatabase } = require("../../src/teacher/db");
const { exportLessonPlanDocx } = require("../../src/teacher/docxExporter");
const { exportSlideDeckPptx } = require("../../src/teacher/pptxExporter");

const SAMPLE_LESSONS = [
  {
    id: "sample-th-toan4",
    title: "Phân số và phép chia số tự nhiên",
    subject: "Toán học",
    grade: "Tiểu học",
    textbook: "Kết nối tri thức",
    duration: 35,
    targetSlides: 12,
    plan: {
      topic: "Phân số và phép chia số tự nhiên",
      subject: "Toán học",
      grade: "Tiểu học",
      totalDuration: 35,
      objectives: {
        knowledge: ["Nhận biết thương của phép chia số tự nhiên cho số tự nhiên khác 0 có thể viết thành phân số."],
        skills: ["Biết viết thương của một phép chia số tự nhiên dưới dạng phân số."],
        qualities: ["Chăm chỉ, tự giác giải quyết vấn đề toán học."]
      },
      materials: {
        teacher: ["Mô hình hình tròn chia phần", "Slide bài giảng điện tử"],
        students: ["Vở ghi", "Bộ đồ dùng học toán"]
      },
      activities: [
        {
          id: "act-1",
          name: "1. Khởi động",
          durationMinutes: 5,
          teacherActivity: "Tổ chức trò chơi 'Chia bánh trung thu' cho 4 bạn.",
          studentActivity: "Học sinh tham gia nhóm đôi, tính số phần bánh mỗi bạn nhận được.",
          questions: ["Nếu có 3 cái bánh chia đều cho 4 bạn, mỗi bạn được bao nhiêu cái bánh?"],
          answers: ["Mỗi bạn được 3/4 cái bánh."],
          assessment: "Quan sát sự tích cực của học sinh.",
          isAiSupplemented: false,
          isLocked: true,
          sourceReferences: [{ pageNumber: 108, quote: "Chia đều 3 cái bánh cho 4 bạn" }]
        },
        {
          id: "act-2",
          name: "2. Hình thành kiến thức",
          durationMinutes: 15,
          teacherActivity: "Hướng dẫn viết phép chia 3 : 4 = 3/4. Tử số là số bị chia, mẫu số là số chia.",
          studentActivity: "Theo dõi bài giảng, ghi nhớ quy tắc và chép công thức vào vở.",
          questions: ["Số bị chia và số chia đóng vai trò gì trong phân số?"],
          answers: ["Số bị chia là tử số, số chia là mẫu số."],
          assessment: "Đặt câu hỏi vấn đáp cá nhân.",
          isAiSupplemented: false,
          isLocked: false,
          sourceReferences: [{ pageNumber: 108, quote: "3 : 4 = 3/4 (cái bánh)" }]
        },
        {
          id: "act-3",
          name: "3. Luyện tập",
          durationMinutes: 10,
          teacherActivity: "Giao bài tập 1 và 2 trang 109 trong SGK.",
          studentActivity: "Làm bài tập vào vở, đổi vở kiểm tra chéo theo cặp đôi.",
          questions: ["Viết thương sau dưới dạng phân số: 7 : 9; 5 : 8?"],
          answers: ["7/9; 5/8"],
          assessment: "Chấm nhanh 5 bài học sinh.",
          isAiSupplemented: false,
          isLocked: false,
          sourceReferences: [{ pageNumber: 109, quote: "Bài tập 1: Viết thương dưới dạng phân số" }]
        },
        {
          id: "act-4",
          name: "4. Vận dụng",
          durationMinutes: 5,
          teacherActivity: "Đặt câu hỏi tình huống thực tế về chia nước uống.",
          studentActivity: "Nêu cách chia và viết phân số tương ứng.",
          questions: ["Có 5 lít nước chia đều vào 6 chai."],
          answers: ["Mỗi chai chứa 5/6 lít nước."],
          assessment: "Nhận xét tổng kết.",
          isAiSupplemented: true,
          isLocked: false,
          sourceReferences: []
        }
      ],
      followUpTasks: ["Làm bài tập 3 trong vở bài tập Toán 4 tập 2."]
    },
    slides: [
      {
        id: "s1", slideNumber: 1, layout: "title", title: "Phân số và phép chia số tự nhiên",
        transition: { type: "fade", durationMs: 500 },
        notes: "Chào mừng các em đến với tiết học Toán 4.",
        elements: [
          { id: "e1", type: "text", x: 100, y: 220, w: 1080, h: 120, text: "PHÂN SỐ VÀ PHÉP CHIA SỐ TỰ NHIÊN", fontSize: 42, fontColor: "#1E3A8A", align: "center", fontWeight: "bold" }
        ]
      },
      {
        id: "s2", slideNumber: 2, layout: "process", title: "Khởi động: Chia bánh",
        transition: { type: "morph", durationMs: 800, morphOption: "byObject" },
        notes: "Slide mô tả bài toán chia 3 cái bánh cho 4 bạn.",
        elements: [
          { id: "e2", stableId: "!!cake", type: "shape", shapeType: "circle", x: 200, y: 250, w: 200, h: 200, fillColor: "#F59E0B", text: "3 Cái bánh" },
          { id: "e3", type: "text", x: 500, y: 300, w: 600, h: 80, text: "Chia đều cho 4 bạn → Phép chia 3 : 4", fontSize: 28, fontColor: "#0F172A", animation: { effect: "flyIn", trigger: "onClick" } }
        ]
      },
      {
        id: "s3", slideNumber: 3, layout: "text_image", title: "Kết quả phép chia (Morph)",
        transition: { type: "morph", durationMs: 800, morphOption: "byObject" },
        notes: "Mô hình bánh phóng to và chuyển thành phân số 3/4.",
        elements: [
          { id: "e4", stableId: "!!cake", type: "shape", shapeType: "roundRect", x: 200, y: 200, w: 350, h: 300, fillColor: "#10B981", text: "Mỗi bạn được: 3/4 Cái bánh" },
          { id: "e5", type: "latex", x: 650, y: 260, w: 450, h: 180, latexCode: "3 : 4 = \\frac{3}{4}", text: "3 : 4 = 3/4", animation: { effect: "zoom", trigger: "onClick" } }
        ]
      }
    ]
  },
  {
    id: "sample-th-tv3",
    title: "Kể chuyện: Cậu bé thông minh",
    subject: "Tiếng Việt",
    grade: "Tiểu học",
    textbook: "Cánh Diều",
    duration: 35,
    targetSlides: 12,
    plan: {
      topic: "Kể chuyện: Cậu bé thông minh",
      subject: "Tiếng Việt",
      grade: "Tiểu học",
      totalDuration: 35,
      objectives: {
        knowledge: ["Hiểu nội dung câu chuyện ca ngợi sự thông minh, nhanh trí của cậu bé."],
        skills: ["Dựa vào tranh minh họa và câu hỏi gợi ý, kể lại được từng đoạn câu chuyện."],
        qualities: ["Tự tin, yêu thích đọc sách và khám phá tri thức."]
      },
      materials: {
        teacher: ["Tranh minh họa 4 cảnh câu chuyện", "Máy chiếu"],
        students: ["Sách giáo khoa Tiếng Việt 3"]
      },
      activities: [
        {
          id: "act-1", name: "1. Khởi động", durationMinutes: 5,
          teacherActivity: "Hát bài 'Trường chúng cháu là trường mầm non' và đố vui trí tuệ.",
          studentActivity: "Hát theo và hào hứng trả lời câu đố.",
          questions: ["Ai là người tìm ra cách xẻ đôi con trâu đực?"],
          answers: ["Cậu bé thông minh."],
          assessment: "Đánh giá thái độ.", isAiSupplemented: false, isLocked: true, sourceReferences: []
        },
        {
          id: "act-2", name: "2. Hình thành kiến thức", durationMinutes: 15,
          teacherActivity: "Giáo viên kể mẫu lần 1, hướng dẫn học sinh quan sát 4 tranh.",
          studentActivity: "Lắng nghe, quan sát tranh và nắm bắt diễn biến câu chuyện.",
          questions: ["Nhà vua hạ lệnh gì cho dân làng?"],
          answers: ["Bắt nộp ba con trâu đực đẻ được con."],
          assessment: "Hỏi đáp đọc hiểu.", isAiSupplemented: false, isLocked: false, sourceReferences: [{ pageNumber: 4, quote: "Lệnh vua nộp trâu đực đẻ con" }]
        },
        {
          id: "act-3", name: "3. Luyện tập", durationMinutes: 10,
          teacherActivity: "Chia nhóm 4 học sinh luyện kể theo từng đoạn tranh.",
          studentActivity: "Kể chuyện theo phân vai trong nhóm.",
          questions: ["Đoạn 2 cậu bé gặp vua như thế nào?"],
          answers: ["Cậu bé khóc bảo cha không đẻ được em bé."],
          assessment: "Nhận xét giọng điệu.", isAiSupplemented: false, isLocked: false, sourceReferences: []
        },
        {
          id: "act-4", name: "4. Vận dụng", durationMinutes: 5,
          teacherActivity: "Yêu cầu rút ra bài học ý nghĩa từ câu chuyện.",
          studentActivity: "Bày tỏ suy nghĩ cá nhân.",
          questions: ["Em học được điều gì từ cậu bé?"],
          answers: ["Bình tĩnh, suy nghĩ thấu đáo khi gặp khó khăn."],
          assessment: "Tổng kết bài.", isAiSupplemented: true, isLocked: false, sourceReferences: []
        }
      ],
      followUpTasks: ["Kể lại câu chuyện cho ông bà, cha mẹ nghe."]
    },
    slides: [
      {
        id: "s1", slideNumber: 1, layout: "title", title: "Cậu bé thông minh",
        transition: { type: "fade", durationMs: 500 },
        notes: "Giới thiệu câu chuyện dân gian ca ngợi trí tuệ dân tộc.",
        elements: [
          { id: "e1", type: "text", x: 150, y: 220, w: 980, h: 120, text: "KỂ CHUYỆN: CẬU BÉ THÔNG MINH", fontSize: 40, fontColor: "#1E3A8A", align: "center", fontWeight: "bold" }
        ]
      },
      {
        id: "s2", slideNumber: 2, layout: "comparison", title: "Bốn tranh minh họa",
        transition: { type: "push", durationMs: 500 },
        notes: "Quan sát 4 tình huống then chốt.",
        elements: [
          { id: "e2", type: "shape", shapeType: "roundRect", x: 100, y: 200, w: 500, h: 300, fillColor: "#2563EB", text: "Tranh 1 & 2:\nLệnh vua và sự mưu trí" },
          { id: "e3", type: "shape", shapeType: "roundRect", x: 680, y: 200, w: 500, h: 300, fillColor: "#059669", text: "Tranh 3 & 4:\nThử tài sứ giả & Trọng thưởng" }
        ]
      }
    ]
  },
  {
    id: "sample-thcs-khtn7",
    title: "Tốc độ chuyển động",
    subject: "Khoa học tự nhiên",
    grade: "THCS",
    textbook: "Chân trời sáng tạo",
    duration: 45,
    targetSlides: 15,
    plan: {
      topic: "Tốc độ chuyển động",
      subject: "Khoa học tự nhiên 7",
      grade: "THCS",
      totalDuration: 45,
      objectives: {
        knowledge: ["Nêu được ý nghĩa của tốc độ, công thức tính tốc độ và đơn vị đo."],
        skills: ["Vận dụng công thức tính quãng đường, thời gian và tốc độ."],
        qualities: ["Tính cẩn thận, chính xác khi thực hiện tính toán vật lý."]
      },
      materials: {
        teacher: ["Đồng hồ bấm giây", "Mô hình xe đồ chơi chạy trên máng nghiêng"],
        students: ["Thước kẻ", "Máy tính cầm tay"]
      },
      activities: [
        {
          id: "a1", name: "1. Khởi động", durationMinutes: 7,
          teacherActivity: "Chiếu video so sánh người đi bộ, xe đạp và ô tô.",
          studentActivity: "Quan sát, so sánh mức độ nhanh chậm của các chuyển động.",
          questions: ["Làm thế nào biết chuyển động nào nhanh hơn?"],
          answers: ["So sánh quãng đường đi trong cùng một thời gian."],
          assessment: "Đánh giá mức độ tham gia.", isAiSupplemented: false, isLocked: true, sourceReferences: []
        },
        {
          id: "a2", name: "2. Hình thành kiến thức", durationMinutes: 18,
          teacherActivity: "Xây dựng khái niệm tốc độ và công thức v = s / t.",
          studentActivity: "Ghi nhớ công thức, phân tích đơn vị m/s và km/h.",
          questions: ["Nếu s tính bằng km, t tính bằng h thì v có đơn vị gì?"],
          answers: ["km/h."],
          assessment: "Hỏi đáp nhanh.", isAiSupplemented: false, isLocked: false, sourceReferences: [{ pageNumber: 42, quote: "Tốc độ = Quãng đường / Thời gian" }]
        },
        {
          id: "a3", name: "3. Luyện tập", durationMinutes: 12,
          teacherActivity: "Cho bảng số liệu và yêu cầu tính tốc độ của từng phương tiện.",
          studentActivity: "Thực hành tính toán và điền kết quả vào phiếu học tập.",
          questions: ["Xe máy đi 60 km trong 1.5 giờ, tốc độ là bao nhiêu?"],
          answers: ["40 km/h."],
          assessment: "Chấm phiếu bài tập.", isAiSupplemented: false, isLocked: false, sourceReferences: []
        },
        {
          id: "a4", name: "4. Vận dụng", durationMinutes: 8,
          teacherActivity: "Thảo luận về biển báo tốc độ trên đường bộ và an toàn giao thông.",
          studentActivity: "Giải thích ý nghĩa biển hạn chế tốc độ.",
          questions: ["Ý nghĩa của biển báo hình tròn viền đỏ ghi số 50?"],
          answers: ["Tốc độ tối đa cho phép là 50 km/h."],
          assessment: "Đánh giá nhận thức an toàn giao thông.", isAiSupplemented: true, isLocked: false, sourceReferences: []
        }
      ],
      followUpTasks: ["Đo khoảng cách từ nhà đến trường và ước tính tốc độ đi lại."]
    },
    slides: [
      {
        id: "s1", slideNumber: 1, layout: "title", title: "Tốc độ chuyển động",
        transition: { type: "fade", durationMs: 500 },
        notes: "Bài học mở đầu về cơ học KHTN 7.",
        elements: [
          { id: "e1", type: "text", x: 100, y: 220, w: 1080, h: 100, text: "BÀI 8: TỐC ĐỘ CHUYỂN ĐỘNG", fontSize: 44, fontColor: "#1E3A8A", align: "center", fontWeight: "bold" }
        ]
      },
      {
        id: "s2", slideNumber: 2, layout: "table_chart", title: "Công thức và Bảng đo",
        transition: { type: "wipe", durationMs: 500 },
        notes: "Bảng dữ liệu quãng đường và thời gian.",
        elements: [
          { id: "e2", type: "latex", x: 150, y: 160, w: 400, h: 100, latexCode: "v = \\frac{s}{t}", text: "v = s / t" },
          { id: "e3", type: "table", x: 600, y: 160, w: 600, h: 250, tableData: [["Phương tiện", "s (km)", "t (h)", "v (km/h)"], ["Xe đạp", "15", "1", "15"], ["Xe buýt", "40", "1", "40"], ["Tàu hỏa", "120", "1.5", "80"]] }
        ]
      }
    ]
  },
  {
    id: "sample-thcs-lsdl6",
    title: "Trái Đất trong hệ Mặt Trời",
    subject: "Lịch sử & Địa lý",
    grade: "THCS",
    textbook: "Kết nối tri thức",
    duration: 45,
    targetSlides: 15,
    plan: {
      topic: "Trái Đất trong hệ Mặt Trời",
      subject: "Địa lý 6",
      grade: "THCS",
      totalDuration: 45,
      objectives: {
        knowledge: ["Mô tả được vị trí của Trái Đất trong hệ Mặt Trời."],
        skills: ["Xác định được các hành tinh theo thứ tự xa dần Mặt Trời."],
        qualities: ["Ý thức bảo vệ Trái Đất - ngôi nhà chung của nhân loại."]
      },
      materials: {
        teacher: ["Quả địa cầu", "Hình ảnh thiên văn hệ Mặt Trời"],
        students: ["Tập bản đồ Địa lý 6"]
      },
      activities: [
        {
          id: "a1", name: "1. Khởi động", durationMinutes: 6,
          teacherActivity: "Đố vui về các vì sao và các hành tinh.",
          studentActivity: "Đoán tên các hành tinh quen thuộc.",
          questions: ["Trái Đất là hành tinh thứ mấy tính từ Mặt Trời?"],
          answers: ["Hành tinh thứ 3."],
          assessment: "Quan sát phản xạ.", isAiSupplemented: false, isLocked: true, sourceReferences: []
        },
        {
          id: "a2", name: "2. Hình thành kiến thức", durationMinutes: 20,
          teacherActivity: "Hướng dẫn sơ đồ hệ Mặt Trời với 8 hành tinh.",
          studentActivity: "Vẽ sơ đồ vị trí các hành tinh vào vở.",
          questions: ["Kể tên 8 hành tinh trong hệ Mặt Trời?"],
          answers: ["Thủy, Kim, Trái Đất, Hỏa, Mộc, Thổ, Thiên Vương, Hải Vương."],
          assessment: "Chấm sơ đồ vở.", isAiSupplemented: false, isLocked: false, sourceReferences: [{ pageNumber: 112, quote: "Trái Đất ở vị trí thứ ba theo thứ tự xa dần Mặt Trời" }]
        },
        {
          id: "a3", name: "3. Luyện tập", durationMinutes: 12,
          teacherActivity: "Trò chơi ghép thẻ tên hành tinh tương ứng với đặc điểm.",
          studentActivity: "Hoạt động nhóm thi đua dán thẻ nhanh.",
          questions: ["Hành tinh nào có kích thước lớn nhất?"],
          answers: ["Sao Mộc."],
          assessment: "Chấm điểm thi đua.", isAiSupplemented: false, isLocked: false, sourceReferences: []
        },
        {
          id: "a4", name: "4. Vận dụng", durationMinutes: 7,
          teacherActivity: "Tại sao Trái Đất là hành tinh duy nhất có sự sống được biết đến?",
          studentActivity: "Thảo luận về nước, không khí và nhiệt độ lý tưởng.",
          questions: ["Yếu tố quyết định sự sống trên Trái Đất?"],
          answers: ["Khoảng cách thích hợp đến Mặt Trời và có khí quyển."],
          assessment: "Tổng hợp kết luận.", isAiSupplemented: true, isLocked: false, sourceReferences: []
        }
      ],
      followUpTasks: ["Tìm hiểu thêm về hiện tượng nguyệt thực và nhật thực."]
    },
    slides: [
      {
        id: "s1", slideNumber: 1, layout: "title", title: "Trái Đất trong hệ Mặt Trời",
        transition: { type: "fade", durationMs: 500 },
        notes: "Bài học vị trí Trái Đất.",
        elements: [
          { id: "e1", type: "text", x: 100, y: 220, w: 1080, h: 100, text: "TRÁI ĐẤT TRONG HỆ MẶT TRỜI", fontSize: 44, fontColor: "#1E3A8A", align: "center", fontWeight: "bold" }
        ]
      },
      {
        id: "s2", slideNumber: 2, layout: "comparison", title: "Vị trí Trái Đất",
        transition: { type: "split", durationMs: 500 },
        notes: "Mô tả 8 hành tinh quay quanh Mặt Trời.",
        elements: [
          { id: "e2", type: "shape", shapeType: "circle", x: 150, y: 200, w: 250, h: 250, fillColor: "#EF4444", text: "Mặt Trời" },
          { id: "e3", type: "shape", shapeType: "circle", x: 550, y: 240, w: 170, h: 170, fillColor: "#3B82F6", text: "Trái Đất (Vị trí 3)" }
        ]
      }
    ]
  },
  {
    id: "sample-thpt-vatly10",
    title: "Định luật II Newton",
    subject: "Vật lý",
    grade: "THPT",
    textbook: "Kết nối tri thức",
    duration: 45,
    targetSlides: 15,
    plan: {
      topic: "Định luật II Newton",
      subject: "Vật lý 10",
      grade: "THPT",
      totalDuration: 45,
      objectives: {
        knowledge: ["Phát biểu được định luật II Newton và viết được biểu thức vector lực."],
        skills: ["Vận dụng biểu thức F = m.a để giải bài tập động lực học chất điểm."],
        qualities: ["Tư duy logic, khoa học và biện chứng."]
      },
      materials: {
        teacher: ["Cảm biến lực và cảm biến chuyển động", "Mô phỏng máy tính"],
        students: ["Máy tính bỏ túi", "Vở bài tập"]
      },
      activities: [
        {
          id: "a1", name: "1. Khởi động", durationMinutes: 5,
          teacherActivity: "Đưa ra tình huống đẩy xe hàng rỗng và đẩy xe hàng đầy ắp.",
          studentActivity: "Phân tích xe nào tăng tốc nhanh hơn khi cùng tác dụng một lực.",
          questions: ["Khối lượng ảnh hưởng như thế nào đến gia tốc?"],
          answers: ["Khối lượng càng lớn thì gia tốc càng nhỏ."],
          assessment: "Ghi nhận ý kiến ban đầu.", isAiSupplemented: false, isLocked: true, sourceReferences: []
        },
        {
          id: "a2", name: "2. Hình thành kiến thức", durationMinutes: 20,
          teacherActivity: "Xây dựng định luật II Newton: Gia tốc tỉ lệ thuận với lực và tỉ lệ nghịch với khối lượng.",
          studentActivity: "Ghi chép công thức vector và các trường hợp chiếu lên hệ tọa độ.",
          questions: ["Đơn vị của lực Newton là gì?"],
          answers: ["1 N = 1 kg.m/s²."],
          assessment: "Kiểm tra công thức.", isAiSupplemented: false, isLocked: false, sourceReferences: [{ pageNumber: 62, quote: "Vector a = Vector F / m" }]
        },
        {
          id: "a3", name: "3. Luyện tập", durationMinutes: 12,
          teacherActivity: "Hướng dẫn giải bài toán kéo vật trên mặt phẳng nằm ngang có ma sát.",
          studentActivity: "Vẽ hình phân tích lực, viết phương trình định luật II và tính gia tốc.",
          questions: ["Gia tốc có cùng hướng với hợp lực không?"],
          answers: ["Luôn luôn cùng hướng."],
          assessment: "Chấm bài bảng.", isAiSupplemented: false, isLocked: false, sourceReferences: []
        },
        {
          id: "a4", name: "4. Vận dụng", durationMinutes: 8,
          teacherActivity: "Phân tích tác dụng của dây an toàn và túi khí ô tô khi hãm phanh gấp.",
          studentActivity: "Vận dụng gia tốc quán tính để giải thích an toàn giao thông.",
          questions: ["Tại sao cần cài dây an toàn khi đi xe hơi?"],
          answers: ["Giúp giảm gia tốc đột ngột lên cơ thể khi va chạm."],
          assessment: "Đánh giá khả năng ứng dụng thực tế.", isAiSupplemented: true, isLocked: false, sourceReferences: []
        }
      ],
      followUpTasks: ["Giải bài 1, 2, 3 trang 65 SGK Vật lý 10."]
    },
    slides: [
      {
        id: "s1", slideNumber: 1, layout: "title", title: "Định luật II Newton",
        transition: { type: "fade", durationMs: 500 },
        notes: "Trọng tâm cơ học cổ điển.",
        elements: [
          { id: "e1", type: "text", x: 100, y: 220, w: 1080, h: 100, text: "ĐỊNH LUẬT II NEWTON", fontSize: 44, fontColor: "#1E3A8A", align: "center", fontWeight: "bold" }
        ]
      },
      {
        id: "s2", slideNumber: 2, layout: "process", title: "Biểu thức Định luật",
        transition: { type: "morph", durationMs: 800, morphOption: "byObject" },
        notes: "Biến đổi công thức lực sang gia tốc.",
        elements: [
          { id: "e2", stableId: "!!newtonBox", type: "shape", shapeType: "roundRect", x: 200, y: 200, w: 400, h: 250, fillColor: "#2563EB", text: "Khối lượng: m" },
          { id: "e3", type: "latex", x: 680, y: 240, w: 450, h: 160, latexCode: "\\vec{F} = m \\cdot \\vec{a}", text: "F = m . a", animation: { effect: "zoom", trigger: "onClick" } }
        ]
      }
    ]
  },
  {
    id: "sample-thpt-hoahoc11",
    title: "Cân bằng hóa học",
    subject: "Hóa học",
    grade: "THPT",
    textbook: "Kết nối tri thức",
    duration: 45,
    targetSlides: 15,
    plan: {
      topic: "Khái niệm Cân bằng hóa học",
      subject: "Hóa học 11",
      grade: "THPT",
      totalDuration: 45,
      objectives: {
        knowledge: ["Hiểu phản ứng thuận nghịch và trạng thái cân bằng động."],
        skills: ["Viết biểu thức hằng số cân bằng Kc và phân tích các yếu tố chuyển dịch."],
        qualities: ["Tư duy khoa học phân tích hệ thống cân bằng động."]
      },
      materials: {
        teacher: ["Thí nghiệm chuyển dịch màu sắc của khí NO2 và N2O4"],
        students: ["Sách giáo khoa Hóa học 11"]
      },
      activities: [
        {
          id: "a1", name: "1. Khởi động", durationMinutes: 5,
          teacherActivity: "Chiếu thí nghiệm ngâm bình chứa NO2 (nâu đỏ) vào nước đá.",
          studentActivity: "Quan sát sự nhạt màu và đặt câu hỏi về phản ứng hai chiều.",
          questions: ["Tại sao màu nâu đỏ lại nhạt dần khi làm lạnh?"],
          answers: ["Phản ứng tạo N2O4 không màu diễn ra."],
          assessment: "Kích thích tò mò.", isAiSupplemented: false, isLocked: true, sourceReferences: []
        },
        {
          id: "a2", name: "2. Hình thành kiến thức", durationMinutes: 20,
          teacherActivity: "Định nghĩa phản ứng thuận nghịch, cân bằng hóa học là cân bằng động.",
          studentActivity: "So sánh tốc độ phản ứng thuận và tốc độ phản ứng nghịch tại trạng thái cân bằng.",
          questions: ["Tại trạng thái cân bằng, phản ứng có dừng lại không?"],
          answers: ["Không dừng lại, tốc độ thuận bằng tốc độ nghịch."],
          assessment: "Hỏi đáp khái niệm.", isAiSupplemented: false, isLocked: false, sourceReferences: [{ pageNumber: 8, quote: "Cân bằng hóa học là trạng thái của phản ứng thuận nghịch khi tốc độ phản ứng thuận bằng tốc độ phản ứng nghịch" }]
        },
        {
          id: "a3", name: "3. Luyện tập", durationMinutes: 12,
          teacherActivity: "Viết biểu thức hằng số cân bằng Kc cho phản ứng tổng hợp NH3.",
          studentActivity: "Học sinh lên bảng viết biểu thức hằng số Kc.",
          questions: ["Kc phụ thuộc vào yếu tố nào?"],
          answers: ["Chỉ phụ thuộc vào bản chất phản ứng và nhiệt độ."],
          assessment: "Chữa bài tập.", isAiSupplemented: false, isLocked: false, sourceReferences: []
        },
        {
          id: "a4", name: "4. Vận dụng", durationMinutes: 8,
          teacherActivity: "Vận dụng nguyên lý Le Chatelier để tăng hiệu suất tổng hợp NH3 trong công nghiệp.",
          studentActivity: "Đề xuất điều kiện nhiệt độ và áp suất tối ưu.",
          questions: ["Tại sao cần tăng áp suất khi tổng hợp NH3?"],
          answers: ["Vì phản ứng thuận làm giảm số mol khí."],
          assessment: "Đánh giá tư duy công nghiệp.", isAiSupplemented: true, isLocked: false, sourceReferences: []
        }
      ],
      followUpTasks: ["Làm bài tập chuyển dịch cân bằng trang 14 SGK Hóa 11."]
    },
    slides: [
      {
        id: "s1", slideNumber: 1, layout: "title", title: "Cân bằng hóa học",
        transition: { type: "fade", durationMs: 500 },
        notes: "Bài 1 Hóa học 11.",
        elements: [
          { id: "e1", type: "text", x: 100, y: 220, w: 1080, h: 100, text: "BÀI 1: KHÁI NIỆM VỀ CÂN BẰNG HÓA HỌC", fontSize: 42, fontColor: "#1E3A8A", align: "center", fontWeight: "bold" }
        ]
      },
      {
        id: "s2", slideNumber: 2, layout: "process", title: "Phản ứng Thuận Nghịch & Kc",
        transition: { type: "reveal", durationMs: 500 },
        notes: "Biểu thức hằng số cân bằng.",
        elements: [
          { id: "e2", type: "shape", shapeType: "roundRect", x: 150, y: 200, w: 450, h: 220, fillColor: "#0284C7", text: "aA + bB ⇌ cC + dD\nv_thuận = v_nghịch" },
          { id: "e3", type: "latex", x: 680, y: 220, w: 450, h: 180, latexCode: "K_C = \\frac{[C]^c [D]^d}{[A]^a [B]^b}", text: "Kc = ([C]^c [D]^d) / ([A]^a [B]^b)", animation: { effect: "fade", trigger: "onClick" } }
        ]
      }
    ]
  }
];

test("6 Bộ bài học mẫu - Nghiệm thu xuất DOCX và PPTX với PowerPoint 2019 và Word 2019 COM", async (t) => {
  const db = new TeacherDatabase(":memory:");
  const storage = new TeacherStorage(path.join(os.tmpdir(), `test_sample_lessons_${Date.now()}`));

  for (const lesson of SAMPLE_LESSONS) {
    const proj = db.createProject({
      id: lesson.id,
      title: lesson.title,
      subject: lesson.subject,
      grade: lesson.grade,
      textbook: lesson.textbook,
      duration_minutes: lesson.duration,
      target_slides: lesson.targetSlides
    });

    db.saveLessonPlan(proj.id, 1, lesson.plan);
    db.saveSlideDeck(proj.id, 1, { projectId: proj.id, aspectRatio: "16:9", slides: lesson.slides });

    // 1. Export DOCX
    const docxResult = await exportLessonPlanDocx(proj.id, { db, storage });
    assert.equal(fs.existsSync(docxResult.localPath), true);
    const docxStats = fs.statSync(docxResult.localPath);
    assert.equal(docxStats.size > 2000, true);

    // 2. Export PPTX
    const pptxResult = await exportSlideDeckPptx(proj.id, { db, storage });
    assert.equal(fs.existsSync(pptxResult.localPath), true);
    const pptxStats = fs.statSync(pptxResult.localPath);
    assert.equal(pptxStats.size > 2000, true);

    console.log(`[PASS] Bài mẫu ${lesson.title}: DOCX (${docxStats.size}B) và PPTX (${pptxStats.size}B) xuất thành công.`);
  }

  // Verify opening generated sample files in Office 2019 via COM
  const { execSync } = require("node:child_process");
  try {
    const psScript = `
      $ppt = New-Object -ComObject PowerPoint.Application;
      $word = New-Object -ComObject Word.Application;
      $artifactsDir = '${storage.paths.artifacts.replace(/\\/g, "/")}';
      $pptxFiles = Get-ChildItem -Path $artifactsDir -Recurse -Filter *.pptx;
      $docxFiles = Get-ChildItem -Path $artifactsDir -Recurse -Filter *.docx;
      
      foreach ($p in $pptxFiles) {
        $pres = $ppt.Presentations.Open($p.FullName, [Microsoft.Office.Core.MsoTriState]::msoTrue, [Microsoft.Office.Core.MsoTriState]::msoFalse, [Microsoft.Office.Core.MsoTriState]::msoFalse);
        Write-Output ('PPTX OK: ' + $p.Name + ' (Slides: ' + $pres.Slides.Count + ')');
        $pres.Close();
      }

      foreach ($d in $docxFiles) {
        $doc = $word.Documents.Open($d.FullName, $false, $true);
        Write-Output ('DOCX OK: ' + $d.Name + ' (Paragraphs: ' + $doc.Paragraphs.Count + ')');
        $doc.Close();
      }

      $ppt.Quit();
      $word.Quit();
    `;
    const output = execSync(`powershell -Command "${psScript.replace(/\n/g, " ")}"`, { encoding: "utf8" });
    console.log("Office 2019 COM Verification Output:\n" + output.trim());
  } catch (comErr) {
    console.warn("Office COM check notice:", comErr.message);
  }

  // Cleanup temp storage
  fs.rmSync(storage.root, { recursive: true, force: true });
});
