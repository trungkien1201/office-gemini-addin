"use strict";

const fs = require("fs");
const path = require("path");
const { getTeacherAiService } = require("../../aiService");

/**
 * Production Textbook OCR Provider powered by Gemini Vision AI.
 * Transcribes visible textbook text only without summarizing or inventing content.
 */
class GeminiVisionOcrProvider {
  constructor(options = {}) {
    this.aiService = options.aiService || getTeacherAiService(options.serverConfig);
    this.serverConfig = options.serverConfig || null;
  }

  /**
   * Recognizes text from a page image.
   * 
   * @param {string} imagePath - Path to page image on disk.
   * @param {object} options - Options including mockAiResponse.
   * @returns {Promise<{ text: string, confidence: number | null, needsReview: boolean, warnings: string[] }>}
   */
  async recognize(imagePath, options = {}) {
    if (!imagePath || (!fs.existsSync(imagePath) && !options.mockAiResponse)) {
      return {
        text: "",
        confidence: null,
        needsReview: true,
        warnings: ["IMAGE_FILE_NOT_FOUND"]
      };
    }

    if (options.mockAiResponse) {
      const mock = typeof options.mockAiResponse === "function"
        ? await options.mockAiResponse(imagePath, options)
        : options.mockAiResponse;
      if (typeof mock === "object" && mock !== null) {
        return {
          text: mock.text || "",
          confidence: mock.confidence !== undefined ? mock.confidence : 0.95,
          needsReview: Boolean(mock.needsReview),
          warnings: mock.warnings || []
        };
      }
      return {
        text: String(mock || "").trim(),
        confidence: 0.95,
        needsReview: false,
        warnings: []
      };
    }

    const ext = path.extname(imagePath).toLowerCase();
    const mimeType = ext === ".jpg" || ext === ".jpeg" ? "image/jpeg" : "image/png";

    let base64Image = "";
    try {
      base64Image = fs.readFileSync(imagePath).toString("base64");
    } catch (readErr) {
      return {
        text: "",
        confidence: null,
        needsReview: true,
        warnings: [`IMAGE_READ_FAILED: ${readErr.message}`]
      };
    }

    const systemInstruction = `Bạn là hệ thống nhận diện quang học (OCR) chuyên biệt cho Sách giáo khoa Việt Nam (GDPT 2018).
Quy tắc bắt buộc:
1. Chép lại chính xác toàn bộ văn bản nhìn thấy trong trang sách (transcribe visible textbook text only).
2. Tuyệt đối KHÔNG tóm tắt.
3. Tuyệt đối KHÔNG suy diễn hoặc bổ sung thêm nội dung không có trong ảnh.
4. Giữ nguyên định dạng đoạn văn, dấu câu, các đề mục và bài tập theo thứ tự đọc từ trên xuống dưới, từ trái sang phải.
5. Nếu trang sách chỉ có tranh ảnh thuần túy không có chữ, chỉ trả về văn bản rỗng.`;

    const prompt = "Hãy đọc và chép lại toàn bộ chữ có trong hình ảnh trang sách giáo khoa này:";

    try {
      const recognized = await this.aiService.callAi(prompt, systemInstruction, {
        attachments: [
          {
            data: base64Image,
            mimeType
          }
        ],
        temperature: 0.0
      });

      const cleanedText = (recognized || "").trim();
      const needsReview = cleanedText.length === 0;

      return {
        text: cleanedText,
        confidence: cleanedText.length > 0 ? 0.92 : null,
        needsReview,
        warnings: needsReview ? ["OCR_EMPTY_RESULT"] : []
      };
    } catch (err) {
      return {
        text: "",
        confidence: null,
        needsReview: true,
        warnings: [`OCR_FAILED: ${err.message}`]
      };
    }
  }
}

let productionOcrProvider = null;

function getProductionTextbookOcrProvider(options = {}) {
  if (!productionOcrProvider || options.forceNew) {
    productionOcrProvider = new GeminiVisionOcrProvider(options);
  }
  return productionOcrProvider;
}

module.exports = {
  GeminiVisionOcrProvider,
  getProductionTextbookOcrProvider
};
