"use strict";

const { z } = require("zod");
const { getTeacherAiService } = require("../aiService");

const LlmGroundingVerificationSchema = z.object({
  isGrounded: z.boolean(),
  confidence: z.number().min(0).max(1).default(1.0),
  hallucinations: z.array(z.object({
    activityId: z.string().optional(),
    claim: z.string().optional(),
    reason: z.string().optional()
  })).default([]),
  recommendation: z.enum(["ACCEPT", "REVISE", "REJECT"])
});

/**
 * Normalizes text for lenient whitespace/punctuation matching.
 */
function extractSubQuestionText(sq) {
  if (!sq) return "";
  if (typeof sq === "string") {
    const trimmed = sq.trim();
    if (trimmed.startsWith("{") && trimmed.endsWith("}")) {
      try {
        const obj = JSON.parse(trimmed);
        const { id, ...rest } = obj;
        return Object.values(rest).filter(v => typeof v === "string").join(" ");
      } catch (_) {
        return sq;
      }
    }
    return sq;
  }
  if (typeof sq === "object") {
    const { id, ...rest } = sq;
    return Object.values(rest).filter(v => typeof v === "string").join(" ");
  }
  return String(sq);
}

/**
 * Normalizes text for lenient whitespace/punctuation matching.
 */
function normalizeForMatching(text) {
  if (!text || typeof text !== "string") return "";
  return text
    .toLowerCase()
    .replace(/\\xrightarrow\{[^}]*\}/g, " ")
    .replace(/\\[a-zA-Z]+/g, " ")
    .replace(/[*#`_~]/g, "")
    .replace(/[.,\/#!$%\^&\*;:{}=\-_`~()?"'“”‘’\[\]•–—−…+?]/g, " ")
    .replace(/\s+/g, " ")
    .trim();
}

/**
 * Deterministically checks that every non-AI activity in the lesson plan references
 * verifiable text, exercises, or visuals present in the LessonEvidencePack.
 * Supports sourceType: "text" | "exercise" | "visual" and evidenceId verification.
 * 
 * @param {object} plan - Generated or draft lesson plan.
 * @param {object} evidencePack - Validated LessonEvidencePackV1.
 * @returns {{ isValid: boolean, fatalErrors: Array<object>, warnings: Array<object> }}
 */
function verifyDeterministicGrounding(plan, evidencePack) {
  const fatalErrors = [];
  const warnings = [];

  if (!plan || !plan.activities || !Array.isArray(plan.activities)) {
    fatalErrors.push({
      code: "PLAN_ACTIVITIES_MISSING",
      message: "Kế hoạch bài dạy không chứa danh sách hoạt động hợp lệ."
    });
    return { isValid: false, fatalErrors, warnings };
  }

  if (!evidencePack || !evidencePack.pageRange) {
    fatalErrors.push({
      code: "EVIDENCE_PACK_INVALID",
      message: "Tập hợp chứng cứ SGK (LessonEvidencePack) không hợp lệ hoặc thiếu thông tin trang."
    });
    return { isValid: false, fatalErrors, warnings };
  }

  const { startPage, endPage } = evidencePack.pageRange;

  const normalizedReadings = (evidencePack.verifiedReadings || []).map(r => ({
    id: r.id,
    page: r.pageNumber,
    norm: normalizeForMatching(r.text)
  }));

  const normalizedExercises = (evidencePack.verifiedExercises || []).map(e => ({
    id: e.id,
    page: e.pageNumber,
    subNorms: (e.subQuestions || []).map(sq => normalizeForMatching(extractSubQuestionText(sq))).filter(Boolean),
    norm: normalizeForMatching(`${e.label} ${e.prompt} ${(e.subQuestions || []).map(extractSubQuestionText).join(" ")}`)
  }));

  const normalizedVisuals = (evidencePack.verifiedVisuals || []).map(v => ({
    id: v.id,
    page: v.pageNumber,
    norm: normalizeForMatching(`${v.description} ${(v.labels || []).join(" ")}`)
  }));

  const normalizedHeadings = (evidencePack.pages || []).flatMap(p =>
    (p.headings || []).map(h => ({
      page: p.pageNumber,
      norm: normalizeForMatching(h)
    }))
  );

  const activities = plan.activities;
  let coreGroundedCount = 0;

  for (let i = 0; i < activities.length; i++) {
    const act = activities[i];
    if (!act) continue;
    const actId = act.id || `act-${i + 1}`;
    const isAi = act.isAiSupplemented === true;
    const refs = Array.isArray(act.sourceReferences) ? act.sourceReferences : [];

    if (!isAi) {
      if (refs.length === 0) {
        fatalErrors.push({
          code: "UNGROUNDED_ACTIVITY",
          message: `Hoạt động '${act.name || actId}' thiếu trích dẫn SGK nhưng không được đánh dấu là AI bổ sung.`
        });
        continue;
      }

      let actHasValidRef = false;

      for (let rIdx = 0; rIdx < refs.length; rIdx++) {
        const ref = refs[rIdx];
        const pPage = Number(ref.pdfPage !== undefined ? ref.pdfPage : ref.pageNumber);

        if (!Number.isInteger(pPage) || pPage < startPage || pPage > endPage) {
          fatalErrors.push({
            code: "PAGE_OUT_OF_RANGE",
            message: `Hoạt động '${act.name || actId}' trích dẫn trang ${pPage} nằm ngoài phạm vi bài học [${startPage}, ${endPage}].`
          });
          continue;
        }

        const sourceType = ref.sourceType || "text";
        const evidenceId = ref.evidenceId || null;
        const evidence = ref.evidence || ref.quote || "";

        if (sourceType === "visual" || (evidenceId && String(evidenceId).startsWith("vis_"))) {
          let matchedVisual = null;
          if (evidenceId) {
            const pageVisuals = (evidencePack.verifiedVisuals || []).filter(v => v.pageNumber === pPage);
            matchedVisual = pageVisuals.find(v => v.id === evidenceId || v.id.toLowerCase() === String(evidenceId).toLowerCase());
            if (!matchedVisual) {
              const posMatch = String(evidenceId).match(/^(?:vis_p\d+_|vis_)?(\d+)$/i);
              if (posMatch) {
                const idx = parseInt(posMatch[1], 10) - 1;
                if (idx >= 0 && idx < pageVisuals.length) matchedVisual = pageVisuals[idx];
              }
            }
          }
          if (!matchedVisual && evidence) {
            const normEvidence = normalizeForMatching(evidence);
            matchedVisual = normalizedVisuals.find(v => v.page === pPage && v.norm.includes(normEvidence));
          }

          if (matchedVisual) {
            actHasValidRef = true;
          } else {
            fatalErrors.push({
              code: "VISUAL_EVIDENCE_NOT_FOUND",
              message: `Yếu tố trực quan '${evidenceId || evidence}' không tìm thấy trong danh mục hình ảnh đã xác thực ở trang ${pPage}.`
            });
          }
        } else if (sourceType === "exercise" || (evidenceId && String(evidenceId).startsWith("ex_"))) {
          let matchedEx = null;
          if (evidenceId) {
            const pageExercises = (evidencePack.verifiedExercises || []).filter(e => e.pageNumber === pPage);
            matchedEx = pageExercises.find(e => e.id === evidenceId || e.id.toLowerCase() === String(evidenceId).toLowerCase());
            if (!matchedEx) {
              const posMatch = String(evidenceId).match(/^(?:ex_p\d+_|ex_)?(\d+)$/i);
              if (posMatch) {
                const idx = parseInt(posMatch[1], 10) - 1;
                if (idx >= 0 && idx < pageExercises.length) matchedEx = pageExercises[idx];
              }
            }
          }
          if (!matchedEx && evidence) {
            const normEvidence = normalizeForMatching(evidence);
            matchedEx = normalizedExercises.find(e => e.page === pPage && e.norm.includes(normEvidence));
          }

          if (matchedEx) {
            actHasValidRef = true;
          } else {
            fatalErrors.push({
              code: "EXERCISE_EVIDENCE_NOT_FOUND",
              message: `Bài tập '${evidenceId || evidence}' không tìm thấy trong danh mục bài tập đã xác thực ở trang ${pPage}.`
            });
          }
        } else {
          const normEvidence = normalizeForMatching(evidence);

          if (!normEvidence || normEvidence.length < 2) {
            fatalErrors.push({
              code: "EMPTY_EVIDENCE",
              message: `Hoạt động '${act.name || actId}' trích dẫn trang ${pPage} có nội dung bằng chứng rỗng.`
            });
            continue;
          }

          const matchReading = normalizedReadings.some(r => r.page === pPage && (r.norm.includes(normEvidence) || normEvidence.includes(r.norm)));
          const matchExercise = normalizedExercises.some(e => {
            if (e.page !== pPage) return false;
            if (e.norm.includes(normEvidence) || normEvidence.includes(e.norm)) return true;
            if (e.subNorms && e.subNorms.some(sn => sn && (sn.includes(normEvidence) || normEvidence.includes(sn)))) return true;
            const stripped = normEvidence.replace(/^(?:bài\s+)?\d+\s*/i, "").trim();
            if (stripped && stripped.length >= 4) {
              if (e.norm.includes(stripped) || stripped.includes(e.norm)) return true;
              if (e.subNorms && e.subNorms.some(sn => sn && (sn.includes(stripped) || stripped.includes(sn)))) return true;
            }
            return false;
          });
          const matchVisual = normalizedVisuals.some(v => v.page === pPage && (v.norm.includes(normEvidence) || normEvidence.includes(v.norm)));
          const matchHeading = normalizedHeadings.some(h => h.page === pPage && (h.norm.includes(normEvidence) || normEvidence.includes(h.norm)));

          if (matchReading || matchExercise || matchVisual || matchHeading) {
            actHasValidRef = true;
          } else {
            fatalErrors.push({
              code: "EVIDENCE_NOT_FOUND_IN_PAGE",
              message: `Trích dẫn "${evidence}" ở trang ${pPage} không tìm thấy trong ngữ liệu SGK đã bóc tách.`
            });
          }
        }
      }

      if (actHasValidRef) {
        coreGroundedCount++;
      }
    }
  }

  if (activities.length > 0 && coreGroundedCount === 0) {
    fatalErrors.push({
      code: "NO_GROUNDED_ACTIVITY",
      message: "Giáo án không có hoạt động trọng tâm nào được đối chiếu chính xác với chứng cứ SGK."
    });
  }

  return {
    isValid: fatalErrors.length === 0,
    fatalErrors,
    warnings
  };
}

/**
 * Performs an LLM verification pass checking for hallucinations not present in LessonEvidencePack.
 * Strict fail-closed: malformed or schema-violating outputs return verificationFailed: true and REVIEW.
 * 
 * @param {object} plan - Candidate lesson plan.
 * @param {object} evidencePack - Validated LessonEvidencePackV1.
 * @param {object} options - AI call options or mocks.
 * @returns {Promise<{ isGrounded: boolean, confidence: number, hallucinations: Array<object>, recommendation: string, verificationFailed?: boolean, code?: string }>}
 */
async function verifyLlmGrounding(plan, evidencePack, options = {}) {
  const prompt = `
Hãy đóng vai trò Giám định viên Sư phạm (Pedagogical Grounding Verifier).
Nhiệm vụ: So sánh Kế hoạch bài dạy (Giáo án) với Tập hợp chứng cứ SGK (LessonEvidencePack) để phát hiện hư cấu hoặc sai lệch kiến thức.

TẬP HỢP CHỨNG CỨ SGK (NGUỒN SỰ THẬT DUY NHẤT):
- Bài học: ${evidencePack.lessonIdentity.title} (Lớp ${evidencePack.lessonIdentity.grade} - ${evidencePack.lessonIdentity.subject})
- Trang: ${evidencePack.pageRange.startPage} đến ${evidencePack.pageRange.endPage}
- Bài tập chính xác trong SGK:
${(evidencePack.verifiedExercises || []).map(e => `  [Trang ${e.pageNumber}] ${e.label}: ${e.prompt}`).join("\n")}
- Đoạn văn/Quy tắc trong SGK:
${(evidencePack.verifiedReadings || []).map(r => `  [Trang ${r.pageNumber}] ${r.text}`).join("\n")}
- Tranh/Sơ đồ trong SGK:
${(evidencePack.verifiedVisuals || []).map(v => `  [Trang ${v.pageNumber}] ${v.description}`).join("\n")}

GIÁO ÁN CẦN GIÁM ĐỊNH:
${JSON.stringify(plan.activities, null, 2)}

YÊU CẦU:
Kiểm tra xem giáo án có tự bịa ra bài tập không có trong SGK, bịa thêm thơ/văn bản không có trong SGK hay không.
Trích xuất kết quả dưới dạng JSON:
{
  "isGrounded": true | false,
  "confidence": number (0.0 đến 1.0),
  "hallucinations": [
    { "activityId": "string", "claim": "string", "reason": "string" }
  ],
  "recommendation": "ACCEPT" | "REVISE" | "REJECT"
}
`;

  const systemInstruction = "Bạn là kiểm định viên đối chiếu SGK GDPT 2018. Luôn xuất JSON chính xác.";

  let rawAiText = "";
  try {
    if (options.mockAiResponse) {
      rawAiText = typeof options.mockAiResponse === "function"
        ? await options.mockAiResponse(prompt, plan, evidencePack)
        : options.mockAiResponse;
    } else {
      const aiClient = options.aiClient || getTeacherAiService();
      rawAiText = await aiClient.callAi(prompt, systemInstruction, options);
    }
  } catch (callErr) {
    return {
      isGrounded: false,
      confidence: 0,
      verificationFailed: true,
      code: "GROUNDING_VERIFIER_CALL_FAILED",
      hallucinations: [{ claim: "AI Call", reason: callErr.message }],
      recommendation: "REVIEW"
    };
  }

  let parsed = null;
  try {
    const clean = String(rawAiText || "").replace(/```(?:json)?/gi, "").trim();
    parsed = JSON.parse(clean);
  } catch (_) {
    parsed = null;
  }

  if (parsed && typeof parsed === "object") {
    const validation = LlmGroundingVerificationSchema.safeParse(parsed);
    if (validation.success) {
      return {
        isGrounded: validation.data.isGrounded,
        confidence: validation.data.confidence,
        hallucinations: validation.data.hallucinations,
        recommendation: validation.data.recommendation,
        verificationFailed: false
      };
    }
  }

  // Strict Fail-closed: Never approve when verifier response is malformed or invalid
  return {
    isGrounded: false,
    confidence: 0,
    verificationFailed: true,
    code: "GROUNDING_VERIFIER_INVALID_RESPONSE",
    hallucinations: [{ claim: "Verifier Output", reason: "Phản hồi JSON của AI kiểm định viên không hợp lệ hoặc sai cấu trúc." }],
    recommendation: "REVIEW"
  };
}

module.exports = {
  LlmGroundingVerificationSchema,
  normalizeForMatching,
  verifyDeterministicGrounding,
  verifyLlmGrounding
};
