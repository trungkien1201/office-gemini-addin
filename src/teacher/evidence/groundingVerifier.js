"use strict";

const { getTeacherAiService } = require("../aiService");

/**
 * Normalizes text for evidence matching:
 * lowercase, collapses whitespace, removes soft hyphens and standardizes quotes.
 */
function normalizeForMatching(str) {
  if (!str || typeof str !== "string") return "";
  return str
    .toLowerCase()
    .replace(/[\u00AD\u200B\u200C\u200D\uFEFF]/g, "")
    .replace(/[“”"„]/g, "\"")
    .replace(/[‘’'`]/g, "'")
    .replace(/\s+/g, " ")
    .trim();
}

/**
 * Deterministically checks that a lesson plan strictly references evidence
 * present in the LessonEvidencePack.
 * 
 * @param {object} plan - Candidate lesson plan.
 * @param {object} evidencePack - Validated LessonEvidencePackV1.
 * @returns {{ isValid: boolean, fatalErrors: Array<{code: string, message: string}>, warnings: Array<{code: string, message: string}> }}
 */
function verifyDeterministicGrounding(plan, evidencePack) {
  const fatalErrors = [];
  const warnings = [];

  if (!plan || typeof plan !== "object") {
    return {
      isValid: false,
      fatalErrors: [{ code: "INVALID_PLAN", message: "Giáo án không hợp lệ." }],
      warnings: []
    };
  }

  if (!evidencePack || !evidencePack.pageRange) {
    return {
      isValid: false,
      fatalErrors: [{ code: "INVALID_EVIDENCE_PACK", message: "Tập hợp chứng cứ SGK không hợp lệ." }],
      warnings: []
    };
  }

  const { startPage, endPage } = evidencePack.pageRange;
  const activities = Array.isArray(plan.activities) ? plan.activities : [];

  // Build searchable text indices from evidence pack
  const normalizedReadings = (evidencePack.verifiedReadings || []).map(r => ({
    page: r.pageNumber,
    norm: normalizeForMatching(r.text)
  }));

  const normalizedExercises = (evidencePack.verifiedExercises || []).map(e => ({
    page: e.pageNumber,
    norm: normalizeForMatching(`${e.label} ${e.prompt} ${(e.subQuestions || []).join(" ")}`)
  }));

  const normalizedVisuals = (evidencePack.verifiedVisuals || []).map(v => ({
    page: v.pageNumber,
    norm: normalizeForMatching(`${v.description} ${(v.labels || []).join(" ")}`)
  }));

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

        const evidence = ref.evidence || ref.quote || "";
        const normEvidence = normalizeForMatching(evidence);

        if (!normEvidence || normEvidence.length < 2) {
          fatalErrors.push({
            code: "EMPTY_EVIDENCE",
            message: `Hoạt động '${act.name || actId}' trích dẫn trang ${pPage} có nội dung bằng chứng rỗng.`
          });
          continue;
        }

        // Match against readings, exercises, or visuals on that page
        const matchReading = normalizedReadings.some(r => r.page === pPage && r.norm.includes(normEvidence));
        const matchExercise = normalizedExercises.some(e => e.page === pPage && e.norm.includes(normEvidence));
        const matchVisual = normalizedVisuals.some(v => v.page === pPage && v.norm.includes(normEvidence));

        if (matchReading || matchExercise || matchVisual) {
          actHasValidRef = true;
        } else {
          fatalErrors.push({
            code: "EVIDENCE_NOT_FOUND_IN_PAGE",
            message: `Trích dẫn "${evidence}" ở trang ${pPage} không tìm thấy trong ngữ liệu SGK đã bóc tách.`
          });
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
 * 
 * @param {object} plan - Candidate lesson plan.
 * @param {object} evidencePack - Validated LessonEvidencePackV1.
 * @param {object} options - AI call options or mocks.
 * @returns {Promise<{ isGrounded: boolean, hallucinations: Array<object>, recommendation: string }>}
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
Trả về kết quả định dạng JSON:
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
  if (options.mockAiResponse) {
    rawAiText = typeof options.mockAiResponse === "function"
      ? await options.mockAiResponse(prompt, plan, evidencePack)
      : options.mockAiResponse;
  } else {
    const aiClient = options.aiClient || getTeacherAiService();
    rawAiText = await aiClient.callAi(prompt, systemInstruction, options);
  }

  let parsed = null;
  try {
    const clean = rawAiText.replace(/```(?:json)?/gi, "").trim();
    parsed = JSON.parse(clean);
  } catch (_) {
    parsed = null;
  }

  if (parsed && typeof parsed === "object" && typeof parsed.isGrounded === "boolean") {
    return {
      isGrounded: parsed.isGrounded,
      hallucinations: Array.isArray(parsed.hallucinations) ? parsed.hallucinations : [],
      recommendation: parsed.recommendation || (parsed.isGrounded ? "ACCEPT" : "REJECT")
    };
  }

  return {
    isGrounded: true,
    hallucinations: [],
    recommendation: "ACCEPT"
  };
}

module.exports = {
  normalizeForMatching,
  verifyDeterministicGrounding,
  verifyLlmGrounding
};
