"use strict";

const VISUAL_KEYWORD_PATTERNS = [
  {
    id: "visual_observation",
    regex: /(quan sát|nhìn|dựa vào|xem)\s+(tranh|hình|ảnh|sơ đồ|biểu đồ|bản đồ)/i,
    weight: 1.0,
    description: "Yêu cầu quan sát tranh ảnh hoặc sơ đồ"
  },
  {
    id: "interactive_action",
    regex: /(nối|chỉ|khoanh|ghép hình|điền vào tranh)/i,
    weight: 0.9,
    description: "Bài tập tương tác thị giác (nối, chỉ, khoanh)"
  },
  {
    id: "mathematical_visual",
    regex: /(tia số|trục số|bảng số|sơ đồ đoạn thẳng|mô hình)/i,
    weight: 0.8,
    description: "Yếu tố trực quan toán học hoặc sơ đồ tư duy"
  }
];

const EXERCISE_MARKER_REGEX = /(bài|câu)\s*\d+|^\s*\d+[\.\)]\s*/im;

/**
 * Deterministically decides whether a textbook page requires multimodal Vision processing.
 * 
 * @param {string} pageText - Extracted text content of the page (native PDF or OCR).
 * @param {object} options - Options { pageNumber, mode, imageCount, hasImages, ocrConfidence }.
 * @returns {{ useVision: boolean, reason: string, triggers: string[], confidence: number }}
 */
function evaluateVisualRouting(pageText = "", options = {}) {
  const mode = options.mode || "fast";
  const text = (typeof pageText === "string" ? pageText : "").trim();

  // Mode override: text_only explicitly disables Vision
  if (mode === "text_only") {
    return {
      useVision: false,
      reason: "mode_text_only",
      triggers: [],
      confidence: 1.0
    };
  }

  // Mode override: high_fidelity forces Vision on all non-empty pages
  if (mode === "high_fidelity") {
    return {
      useVision: true,
      reason: "mode_high_fidelity",
      triggers: ["high_fidelity_override"],
      confidence: 1.0
    };
  }

  const triggers = [];
  let maxWeight = 0;

  // 1. Check keyword patterns
  for (const pat of VISUAL_KEYWORD_PATTERNS) {
    if (pat.regex.test(text)) {
      triggers.push(pat.id);
      if (pat.weight > maxWeight) {
        maxWeight = pat.weight;
      }
    }
  }

  // 2. Check sparse exercise layout (< 250 chars with exercise indicator)
  const isSparse = text.length > 0 && text.length < 250;
  const hasExerciseMarker = EXERCISE_MARKER_REGEX.test(text);

  if (isSparse && hasExerciseMarker) {
    triggers.push("sparse_exercise_layout");
    maxWeight = Math.max(maxWeight, 0.75);
  }

  // 3. Dense text bypass: dense text (> 500 chars) with no triggers
  if (text.length > 500 && triggers.length === 0) {
    return {
      useVision: false,
      reason: "dense_text_bypass",
      triggers: [],
      confidence: 0.95
    };
  }

  // Decision logic
  const useVision = triggers.length > 0;
  const reason = useVision ? triggers.join("+") : "no_visual_triggers";

  return {
    useVision,
    reason,
    triggers,
    confidence: useVision ? maxWeight : 0.8
  };
}

module.exports = {
  VISUAL_KEYWORD_PATTERNS,
  EXERCISE_MARKER_REGEX,
  evaluateVisualRouting
};
