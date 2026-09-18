"use strict";

const fs = require("fs");
const path = require("path");
const os = require("os");
const {
  PageUnderstandingV1Schema,
  validatePageUnderstanding,
  createFallbackPageUnderstanding
} = require("./pageUnderstandingSchema");
const { evaluateVisualRouting } = require("./visualRouter");
const { getTeacherAiService, resolveAiRuntime } = require("../aiService");
const { validatePdf, destroyPdfDoc } = require("../textbooks/textbookPdfExtractor");
const { renderPageToImage } = require("../textbooks/textbookPageRenderer");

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
        visualDependency: false,
        visualRefs: []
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
    textbookId: options.textbookId || undefined,
    textbookIndexRevision: options.textbookIndexRevision !== undefined ? Number(options.textbookIndexRevision) : undefined,
    extractionMethod: options.extractionMethod || "native",
    hasVisualTriggers: Boolean(options.hasVisualTriggers),
    visualRoutingReason: options.visualRoutingReason || "text_extracted",
    nativeTextAvailable: text.length > 0,
    ocrUsed: Boolean(options.ocrUsed),
    visionUsed: false,
    provider: options.provider || null,
    model: options.model || null,
    needsReview: Boolean(options.needsReview),
    warnings: options.warnings || [],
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
 * If page image is missing but routing indicates Vision is needed, renders on-demand from PDF.
 * 
 * @param {object} params - Input parameters.
 * @returns {Promise<object>} Validated PageUnderstandingV1 object.
 */
async function generatePageUnderstanding(params = {}) {
  const pageNumber = Number(params.pageNumber || 1);
  const printedPageNumber = params.printedPageNumber !== undefined ? params.printedPageNumber : null;
  const rawText = (params.rawText || params.text || "").trim();
  let imagePath = params.imagePath || "";
  const pdfPath = params.pdfPath || "";
  const mode = params.mode || "fast";

  const imageExists = Boolean(imagePath && fs.existsSync(imagePath));
  const imageSourceAvailable = Boolean(imageExists || params.pageImageBase64 || (pdfPath && fs.existsSync(pdfPath)) || params.mockAiResponse);
  const routing = params.routing || evaluateVisualRouting(rawText, {
    pageNumber,
    mode,
    hasImages: Boolean(params.hasImages || (typeof params.imageCount === "number" && params.imageCount > 0)),
    imageAvailable: imageSourceAvailable,
    imageSourceAvailable
  });

  const baseOptions = {
    printedPageNumber,
    textbookId: params.textbookId,
    textbookIndexRevision: params.textbookIndexRevision,
    hasVisualTriggers: routing.useVision,
    visualRoutingReason: routing.reason,
    extractionMethod: params.extractionMethod || "native",
    ocrUsed: Boolean(params.ocrUsed)
  };

  // If vision not required or mode is text_only -> fast text-based understanding
  if (!routing.useVision || mode === "text_only") {
    return extractStructuredText(rawText, pageNumber, baseOptions);
  }

  // Handle on-demand rendering if imagePath does not exist on disk
  let tempImagePath = null;
  let pdfDocInstance = null;

  try {
    if (!imageExists && !params.pageImageBase64 && !params.mockAiResponse && pdfPath && fs.existsSync(pdfPath)) {
      tempImagePath = path.join(os.tmpdir(), `vision_render_${pageNumber}_${Date.now()}_${Math.random().toString(36).slice(2, 7)}.png`);
      const val = await validatePdf(pdfPath);
      pdfDocInstance = val.pdfDoc;
      const pageObj = await pdfDocInstance.getPage(pageNumber);
      const rendered = await renderPageToImage(pageObj, tempImagePath);
      if (rendered) {
        imagePath = tempImagePath;
      }
    }

    const aiClient = params.aiClient || getTeacherAiService(params.serverConfig);
    const runtime = (aiClient && typeof aiClient.resolveRuntime === "function")
      ? aiClient.resolveRuntime(params)
      : resolveAiRuntime(params, params.serverConfig);

    const hasImageSource = (imagePath && fs.existsSync(imagePath)) || params.pageImageBase64 || params.mockAiResponse;
    if (!hasImageSource) {
      return extractStructuredText(rawText, pageNumber, {
        ...baseOptions,
        provider: runtime.provider,
        model: runtime.model,
        visualRoutingReason: `${routing.reason}+no_image_source`,
        needsReview: true,
        warnings: [...(baseOptions.warnings || []), "VISION_IMAGE_UNAVAILABLE"]
      });
    }

    // Multimodal Vision understanding prompt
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
3. exercises: Các câu hỏi, bài tập kèm nhãn (Bài 1, Bài 2...), yêu cầu bài, subQuestions, visualDependency: true/false.
   ĐẶC BIỆT: Bắt buộc liệt kê "visualRefs": mảng các ID của visualElements trực tiếp thuộc bài tập đó hoặc hình ảnh minh họa tương ứng dưới bài tập (ví dụ: ["vis_1", "vis_2"]). Nếu không chắc chắn, đặt visualRefs: [] và needsReview: true.
4. visualElements: Toàn bộ tranh minh họa, sơ đồ, biểu đồ, bản đồ trong trang. Mô tả chi tiết nội dung tranh (description), các nhãn chữ gắn kèm trong hình (labels), vai trò sư phạm (pedagogicalRole: "primary_source" | "supporting_context" | "exercise_target" | "decorative").

Chỉ trả về JSON thuần túy trong khối codeblock json.
`;

    const systemInstruction = "Bạn là chuyên gia phân tích bố cục SGK tiểu học Việt Nam. Luôn xuất JSON chính xác theo chuẩn PageUnderstandingV1, liên kết chính xác bài tập với hình ảnh (visualRefs), không bịa đặt nội dung không có trên trang sách.";

    let rawAiText = "";
    let visionCallError = null;

    try {
      if (params.mockAiResponse) {
        rawAiText = typeof params.mockAiResponse === "function"
          ? await params.mockAiResponse(prompt, rawText)
          : params.mockAiResponse;
      } else {
        const attachments = [];
        if (params.pageImageBase64) {
          attachments.push({ base64: params.pageImageBase64, mime: "image/png" });
        } else if (imagePath && fs.existsSync(imagePath)) {
          attachments.push({ base64: fs.readFileSync(imagePath).toString("base64"), mime: "image/png" });
        }

        rawAiText = await aiClient.callAi(prompt, systemInstruction, {
          ...params,
          attachments
        });
      }
    } catch (callErr) {
      visionCallError = callErr;
    }

    if (visionCallError) {
      return extractStructuredText(rawText, pageNumber, {
        ...baseOptions,
        provider: runtime.provider,
        model: runtime.model,
        visualRoutingReason: `${routing.reason}+vision_call_failed`,
        needsReview: true,
        warnings: [...(baseOptions.warnings || []), "VISION_CALL_FAILED", `VISION_CALL_ERROR: ${visionCallError.message}`]
      });
    }

    const parsed = parseAiJson(rawAiText);
    if (parsed && typeof parsed === "object") {
      parsed.schemaVersion = "v1";
      parsed.pageNumber = pageNumber;
      parsed.printedPageNumber = printedPageNumber;
      parsed.textbookId = params.textbookId || undefined;
      parsed.textbookIndexRevision = params.textbookIndexRevision !== undefined ? Number(params.textbookIndexRevision) : undefined;
      parsed.extractionMethod = "vision";
      parsed.hasVisualTriggers = true;
      parsed.visualRoutingReason = routing.reason;
      parsed.nativeTextAvailable = rawText.length > 0;
      parsed.ocrUsed = Boolean(params.ocrUsed);
      parsed.visionUsed = true;
      parsed.provider = runtime.provider;
      parsed.model = runtime.model;
      parsed.warnings = Array.isArray(parsed.warnings) ? [...parsed.warnings] : [];

      const visualElements = Array.isArray(parsed.visualElements) ? parsed.visualElements : [];
      const knownVisualIds = new Set(visualElements.map(v => v.id).filter(Boolean));

      let hasDanglingRef = false;
      if (Array.isArray(parsed.exercises)) {
        parsed.exercises = parsed.exercises.map(ex => {
          const vRefs = Array.isArray(ex.visualRefs) ? ex.visualRefs : [];
          for (const vid of vRefs) {
            if (!knownVisualIds.has(vid)) {
              hasDanglingRef = true;
            }
          }
          return {
            ...ex,
            visualRefs: vRefs
          };
        });
      }

      if (hasDanglingRef) {
        parsed.needsReview = true;
        if (!parsed.warnings.includes("VISUAL_REF_NOT_FOUND")) {
          parsed.warnings.push("VISUAL_REF_NOT_FOUND");
        }
      } else {
        parsed.needsReview = Boolean(parsed.needsReview);
      }

      const validation = validatePageUnderstanding(parsed);
      if (validation.success) {
        return validation.data;
      }
    }

    // Graceful fallback if vision AI output was malformed
    return extractStructuredText(rawText, pageNumber, {
      ...baseOptions,
      provider: runtime.provider,
      model: runtime.model,
      visualRoutingReason: `${routing.reason}+vision_fallback`,
      needsReview: true,
      warnings: [...(baseOptions.warnings || []), "VISION_OUTPUT_INVALID"]
    });
  } finally {
    if (pdfDocInstance) {
      destroyPdfDoc(pdfDocInstance);
    }
    if (tempImagePath && fs.existsSync(tempImagePath)) {
      try { fs.unlinkSync(tempImagePath); } catch (_) {}
    }
  }
}

module.exports = {
  extractStructuredText,
  generatePageUnderstanding,
  createFallbackPageUnderstanding
};
