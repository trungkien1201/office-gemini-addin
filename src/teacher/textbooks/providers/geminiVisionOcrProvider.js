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
    this.customIsAvailable = options.isAvailable;
  }

  /**
   * Checks if OCR provider has valid credentials/availability to perform OCR.
   * @returns {boolean}
   */
  isAvailable() {
    if (typeof this.customIsAvailable === "function") {
      return Boolean(this.customIsAvailable());
    }
    if (typeof this.customIsAvailable === "boolean") {
      return this.customIsAvailable;
    }
    if (this.aiService && typeof this.aiService.isAvailable === "function") {
      return Boolean(this.aiService.isAvailable());
    }
    try {
      const { getSessionKeys } = require("../../aiService");
      const session = getSessionKeys();
      if (session && (session.hasGoogleKey || session.hasNineRouterKey)) return true;
    } catch (_) {}
    try {
      const { readSharedConfig } = require("../../../sharedConfig");
      const shared = readSharedConfig();
      if (shared && (shared.apiKey || shared.googleApiKey || shared.routerApiKey)) return true;
    } catch (_) {}
    if (process.env.GEMINI_API_KEY || process.env.GOOGLE_API_KEY || process.env.NINE_ROUTER_API_KEY) return true;
    if (this.serverConfig && (this.serverConfig.apiKey || this.serverConfig.routerApiKey || this.serverConfig.googleApiKey)) return true;
    return false;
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
        confidence: null,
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
        confidence: null,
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
