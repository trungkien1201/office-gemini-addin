"use strict";

const { componentRegistry } = require("../components/registry");

function buildStoryboardSystemInstruction() {
  return `Bạn là Instructional Presentation Designer chuyên nghiệp hàng đầu cho giáo dục phổ thông Việt Nam (từ Tiểu học đến THPT).
Nhiệm vụ của bạn: chuyển đổi Giáo án (Lesson Plan) và dữ liệu sách giáo khoa thành Semantic Slide Storyboard (Dàn ý trình chiếu sư phạm giàu trực quan).

QUY TẮC BẮT BUỘC:
1. Bạn TUYỆT ĐỐI KHÔNG được:
   - Tự quyết định tọa độ x, y, width, height hoặc pixel.
   - Tự chọn font size ngẫu nhiên hoặc màu ngẫu nhiên.
   - Trả về mã HTML, CSS hoặc PowerPoint XML.
2. Bạn PHẢI:
   - Xác định rõ mục đích sư phạm (purpose) từng slide.
   - Chọn đúng component từ danh sách được cung cấp.
   - Rút gọn nội dung cô đọng, phù hợp bảng trình chiếu lớp học (học sinh cuối lớp cũng đọc rõ).
   - Ưu tiên trực quan (visual intent) với hình ảnh từ SGK hoặc minh họa rõ ràng.
   - Phù hợp tuyệt đối với lứa tuổi (đặc biệt Lớp 1-2: ít chữ, từ khóa to, 1 ý chính/slide).
   - Gán animationIntent sư phạm (ví dụ: BUILD_WORD, QUIZ_REVEAL, REVEAL, STEP_BY_STEP).
   - Bảo toàn nguyên vẹn kiến thức SGK và các hoạt động đã bị giáo viên khóa (isLocked).
3. ĐẦU RA: CHỈ trả về duy nhất 1 khối JSON hợp lệ nằm trong \`\`\`json ... \`\`\`. Không viết thêm văn bản giải thích.`;
}

function buildStoryboardPrompt(lessonPlan, project = {}) {
  const targetSlides = project.target_slides || 10;
  const grade = project.grade || "Tiểu học";
  const subject = project.subject || "Tiếng Việt";
  const title = project.title || "Bài giảng";

  const availableComponents = componentRegistry.getComponentPromptDefinition();

  return `
Hãy thiết kế Semantic Slide Storyboard gồm khoảng ${targetSlides} slide cho bài học sau:

THÔNG TIN BÀI HỌC:
- Môn học: ${subject}
- Cấp học / Lớp: ${grade}
- Tên bài: ${title}
- Bộ sách: ${project.textbook || "Kết nối tri thức"}

NỘI DUNG GIÁO ÁN:
${JSON.stringify(lessonPlan, null, 2)}

DANH SÁCH COMPONENT VÀ CONTENT SCHEMA BẮT BUỘC (BẠN PHẢI CHỌN TỪ DANH SÁCH VÀ TẠO CONTENT ĐÚNG SCHEMA):
${availableComponents}

CÁC ANIMATION INTENT ĐƯỢC PHÉP DÙNG:
"NONE", "REVEAL", "BUILD", "BUILD_WORD", "COMPARE", "HIGHLIGHT", "FOCUS", "ZOOM_DETAIL", "TRANSFORM", "STEP_BY_STEP", "QUIZ_REVEAL"

CẤU TRÚC JSON ĐẦU RA BẮT BUỘC:
{
  "deckId": "${project.id || "deck-1"}",
  "topic": "${title}",
  "subject": "${subject}",
  "grade": "${grade}",
  "theme": "PRIMARY_PLAYFUL",
  "slides": [
    {
      "slideId": "slide-1",
      "slideNumber": 1,
      "purpose": "title",
      "audience": { "grade": "${grade}", "subject": "${subject}" },
      "title": "${title}",
      "content": {
        "keyword": "Tên bài học",
        "supportingText": "Lời giới thiệu ngắn"
      },
      "visualIntent": {
        "type": "illustration",
        "subject": "chủ đề bài học",
        "sourcePriority": ["textbook", "asset_library", "generated"]
      },
      "designIntent": {
        "component": "HERO_KEYWORD",
        "variant": "default"
      },
      "emphasis": ["từ khóa trọng tâm"],
      "animationIntent": "REVEAL",
      "speakerNotes": "Lời chào của giáo viên..."
    }
  ]
}
Chỉ trả về JSON thuần túy trong codeblock json.`;
}

function buildRepairPrompt(rawOutput, parseError) {
  return `JSON bạn vừa trả về có lỗi cú pháp hoặc không khớp schema:
Lỗi: ${parseError}

NỘI DUNG GỐC BỊ LỖI:
${rawOutput.slice(0, 3000)}

Hãy sửa lỗi và trả lại DUY NHẤT một khối JSON hợp lệ theo schema yêu cầu trong codeblock json. Không viết thêm lời giải thích.`;
}

module.exports = {
  buildStoryboardSystemInstruction,
  buildStoryboardPrompt,
  buildRepairPrompt
};
