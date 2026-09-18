"use strict";

const fs = require("fs");
const {
  PageUnderstandingV1Schema,
  validatePageUnderstanding,
  createFallbackPageUnderstanding
} = require("./pageUnderstandingSchema");
const { evaluateVisualRouting } = require("./visualRouter");
const { getTeacherAiService } = require("../aiService");

/**
 * Extracts structured headings, content blocks, and exercises from raw text
 * when vision processing is not needed or unavailable.
 */
function extractStructuredText(rawText = "", pageNumber = 1, options = {}) {
  const text = (typeof rawText === "string" ? rawText : "").trim();
  if (!text) {
    return createFallbackPageUnderstanding(pageNumber, options);
  }

  const lines = text.split(/\r?\n/).map(l => l.trim()).filter(Boolean);
  const headings = [];
  const contentBlocks = [];
  const exercises = [];

  const exerciseRegex = /^(?:bài|câu)\s*(\d+)[:\.\)]\s*(.*)/i;
  const headingRegex = /^(?:bài\s+\d+[:\s\.\-]|khởi động|khám phá|luyện tập|vận dụng|thực hành|hoạt động\s+\d+)/i;

  let currentBlockText = [];
  let blockIdx = 1;
  let exIdx = 1;

  function flushBlock() {
    if (currentBlockText.length > 0) {
      const bText = currentBlockText.join(" ");
      contentBlocks.push({
        id: `block_p${pageNumber}_${blockIdx++}`,
        type: "paragraph",
        text: bText
      });
      currentBlockText = [];
    }
  }

  for (const line of lines) {
    const exMatch = line.match(exerciseRegex);
    if (exMatch) {
      flushBlock();
      exercises.push({
        id: `ex_p${pageNumber}_${exIdx++}`,
        label: `Bài ${exMatch[1]}`,
        prompt: exMatch[2] || line,
        subQuestions: [],
        visualDependency: false
      });
      continue;
    }

    if (headingRegex.test(line) && line.length < 100) {
      flushBlock();
      headings.push({
        text: line,
        level: line.toLowerCase().startsWith("bài") ? 1 : 2,
        sectionType: line.toLowerCase().startsWith("bài") ? "lesson_title" : "activity_heading"
      });
      continue;
    }

    currentBlockText.push(line);
  }
  flushBlock();

  if (contentBlocks.length === 0 && exercises.length === 0 && text.length > 0) {
    contentBlocks.push({
      id: `block_p${pageNumber}_1`,
      type: "paragraph",
      text
    });
  }

  return PageUnderstandingV1Schema.parse({
    schemaVersion: "v1",
    pageNumber: Number(pageNumber),
    printedPageNumber: options.printedPageNumber !== undefined ? options.printedPageNumber : null,
    extractionMethod: options.extractionMethod || "native",
    hasVisualTriggers: Boolean(options.hasVisualTriggers),
    visualRoutingReason: options.visualRoutingReason || "text_extracted",
    headings,
    contentBlocks,
    exercises,
    visualElements: []
  });
}

function parseAiJson(rawText) {
  if (!rawText || typeof rawText !== "string") return null;
  let clean = rawText.trim();
  const codeBlockMatch = clean.match(/```(?:json)?\s*([\s\S]*?)\s*```/i);
  if (codeBlockMatch) {
    clean = codeBlockMatch[1].trim();
  }
  try {
    return JSON.parse(clean);
  } catch (_) {
    return null;
  }
}

/**
 * Generates comprehensive PageUnderstandingV1 using text extraction + optional Vision AI.
 * 
 * @param {object} params - Input parameters.
 * @returns {Promise<object>} Validated PageUnderstandingV1 object.
 */
async function generatePageUnderstanding(params = {}) {
  const pageNumber = Number(params.pageNumber || 1);
  const printedPageNumber = params.printedPageNumber !== undefined ? params.printedPageNumber : null;
  const rawText = (params.rawText || params.text || "").trim();
  const imagePath = params.imagePath || "";
  const mode = params.mode || "fast";

  const routing = params.routing || evaluateVisualRouting(rawText, {
    pageNumber,
    mode,
    hasImages: Boolean(imagePath && fs.existsSync(imagePath))
  });

  const baseOptions = {
    printedPageNumber,
    hasVisualTriggers: routing.useVision,
    visualRoutingReason: routing.reason,
    extractionMethod: params.extractionMethod || "native"
  };

  // If vision not required or image not available -> fast text-based understanding
  const canUseVision = routing.useVision && mode !== "text_only" && (
    (imagePath && fs.existsSync(imagePath)) ||
    params.mockAiResponse ||
    params.pageImageBase64
  );

  if (!canUseVision) {
    return extractStructuredText(rawText, pageNumber, baseOptions);
  }

  // Multimodal Vision understanding
  const prompt = `
Hãy phân tích hình ảnh và văn bản của trang sách giáo khoa số ${pageNumber} (Tiểu học GDPT 2018 Việt Nam).
Trích xuất toàn diện cấu trúc nội dung và các yếu tố thị giác thành JSON theo cấu trúc PageUnderstandingV1.

VĂN BẢN TRÍCH XUẤT THÔ CỦA TRANG:
"""
${rawText}
"""

YÊU CẦU TRÍCH XUẤT:
1. headings: Danh sách các tiêu đề (tên bài, tên mục, hoạt động).
2. contentBlocks: Các đoạn văn bản bài học, bài đọc, ghi nhớ, quy tắc (type: "paragraph" | "reading_passage" | "rule_box" | "dialogue" | "poem" | "table" | "instructions").
3. exercises: Các câu hỏi, bài tập kèm nhãn (Bài 1, Bài 2...), yêu cầu bài và subQuestions. Đánh dấu visualDependency: true nếu bài tập dựa vào hình ảnh/sơ đồ.
4. visualElements: Toàn bộ tranh minh họa, sơ đồ, biểu đồ, bản đồ trong trang. Mô tả chi tiết nội dung tranh và các nhãn (labels) gắn kèm để phục vụ soạn giáo án chính xác.

Chỉ trả về JSON thuần túy trong khối codeblock json.
`;

  const systemInstruction = "Bạn là chuyên gia phân tích bố cục SGK tiểu học Việt Nam. Luôn xuất JSON chính xác theo chuẩn PageUnderstandingV1, không bịa đặt nội dung không có trên trang sách.";

  let rawAiText = "";
  if (params.mockAiResponse) {
    rawAiText = typeof params.mockAiResponse === "function"
      ? await params.mockAiResponse(prompt, rawText)
      : params.mockAiResponse;
  } else {
    let attachments = [];
    if (params.pageImageBase64) {
      attachments.push({ base64: params.pageImageBase64, mime: "image/png" });
    } else if (imagePath && fs.existsSync(imagePath)) {
      attachments.push({ base64: fs.readFileSync(imagePath).toString("base64"), mime: "image/png" });
    }

    const aiClient = params.aiClient || getTeacherAiService();
    rawAiText = await aiClient.callAi(prompt, systemInstruction, {
      ...params,
      attachments
    });
  }

  const parsed = parseAiJson(rawAiText);
  if (parsed && typeof parsed === "object") {
    parsed.schemaVersion = "v1";
    parsed.pageNumber = pageNumber;
    parsed.printedPageNumber = printedPageNumber;
    parsed.extractionMethod = "vision";
    parsed.hasVisualTriggers = true;
    parsed.visualRoutingReason = routing.reason;

    const validation = validatePageUnderstanding(parsed);
    if (validation.success) {
      return validation.data;
    }
  }

  // Graceful fallback if vision AI output was malformed
  const fallback = extractStructuredText(rawText, pageNumber, {
    ...baseOptions,
    visualRoutingReason: `${routing.reason}+vision_fallback`
  });
  return fallback;
}

module.exports = {
  extractStructuredText,
  generatePageUnderstanding
};
