"use strict";

const crypto = require("crypto");
const { buildGroundedLessonSourceContext } = require("./lessonPlanContextBuilder");
const { validateLessonPlan } = require("./lessonPlanQa");
const { adjustActivityDurations } = require("./durationPlanner");
const { getTeacherAiService } = require("../aiService");

/**
 * Checks whether an existing generated lesson plan is stale compared to current textbook revision.
 */
function checkLessonPlanFreshness(plan, textbook, scheduleItem) {
  if (!plan || !plan.source || !textbook) {
    return { isStale: false };
  }

  const planRevision = Number(plan.source.revision !== undefined ? plan.source.revision : 0);
  const currentRevision = Number(textbook.index_revision !== undefined ? textbook.index_revision : 0);

  if (planRevision !== currentRevision) {
    return {
      isStale: true,
      reason: "TEXTBOOK_REINDEXED",
      currentRevision,
      planRevision,
      message: `Sách giáo khoa đã được lập chỉ mục lại (phiên bản hiện tại: rev ${currentRevision}, giáo án được soạn theo rev ${planRevision}).`
    };
  }

  return { isStale: false };
}

/**
 * Parses raw AI response text into JSON object.
 */
function parseAiJson(rawText) {
  if (!rawText || typeof rawText !== "string") {
    throw new Error("Phản hồi từ AI rỗng hoặc không hợp lệ.");
  }
  let clean = rawText.trim();
  if (clean.includes("```json")) {
    clean = clean.split("```json")[1].split("```")[0].trim();
  } else if (clean.includes("```")) {
    clean = clean.split("```")[1].split("```")[0].trim();
  }
  return JSON.parse(clean);
}

/**
 * Builds the comprehensive prompt for grounded lesson plan generation.
 */
function buildLessonPlanPrompt({ context, totalDurationMinutes }) {
  const profile = context.subjectProfile || {};
  const item = context.scheduleItem;
  const lesson = context.catalogLesson;

  return `
Bạn là chuyên gia sư phạm tiểu học và giáo viên cốt cán theo Chương trình Giáo dục Phổ thông 2018 (GDPT 2018) tại Việt Nam.
Nhiệm vụ của bạn là soạn KẾ HOẠCH BÀI DẠY (Giáo án) chuẩn hóa sư phạm cho bài học sau:

THÔNG TIN BÀI HỌC:
- Môn học: ${context.canonicalSubject || item.subject}
- Khối lớp: Lớp ${context.grade}
- Bộ sách: ${context.bookSeriesId}
- Tên bài: ${lesson.title || item.lesson_title}
${item.lesson_part ? `- Tiết theo phân phối chương trình: ${item.lesson_part}` : ""}
- Thời lượng tiết dạy: ${totalDurationMinutes} phút
- Phạm vi trang SGK: Từ trang ${context.startPage} đến trang ${context.endPage}

ĐẶC THÙ SƯ PHẠM VÀ TIẾN TRÌNH DẠY HỌC MÔN ${context.canonicalSubject}:
${profile.pedagogyFocus || "Bám sát chuẩn kiến thức, kĩ năng GDPT 2018."}
Tiến trình đề xuất gồm 4 giai đoạn chuẩn: Khởi động, Khám phá, Luyện tập, Vận dụng.

NGỮ LIỆU NGUỒN TỪ SÁCH GIÁO KHOA (GROUNDED CONTEXT):
${context.contextText}

QUY TẮC BẮT BUỘC ĐẢM BẢO CHẤT LƯỢNG (QA CONTRACTS):
1. Mã mục tiêu yêu cầu cần đạt PHẢI có tiền tố "OBJ-" (ví dụ: "OBJ-1", "OBJ-2", ...).
2. TẤT CẢ các mục tiêu "OBJ-X" khai báo ở phần Yêu cầu cần đạt PHẢI được liên kết vào ít nhất một hoạt động (trong trường "objectiveIds" của hoạt động).
3. Mỗi hoạt động BẮT BUỘC phải có đầy đủ hoạt động của giáo viên ("teacherActions") và hoạt động của học sinh ("studentActions"). Học sinh là trung tâm của hoạt động.
4. Tổng thời lượng "durationMinutes" của tất cả các hoạt động PHẢI CHÍNH XÁC BẰNG ${totalDurationMinutes} phút. Không được lệch dù chỉ 1 phút.
5. Trích dẫn nguồn SGK ("sourceReferences"): "pdfPage" phải nằm trong khoảng [${context.startPage}, ${context.endPage}]. "evidence" PHẢI LÀ TRÍCH DẪN NGUYÊN VĂN từ nội dung của trang đó trong ngữ liệu SGK ở trên. Tuyệt đối không bịa đặt nội dung không có trong SGK.
6. Chỉ trả về JSON THUẦN TÚY tuân thủ cấu trúc lesson-plan-v1 dưới đây, không bọc thêm văn bản giải thích ngoài code block json:

{
  "schemaVersion": "lesson-plan-v1",
  "identity": {
    "subject": "${context.canonicalSubject || item.subject}",
    "grade": ${context.grade},
    "bookSeriesId": "${context.bookSeriesId}",
    "lessonTitle": "${lesson.title || item.lesson_title}",
    "lessonPart": ${item.lesson_part ? JSON.stringify(item.lesson_part) : "null"},
    "totalDurationMinutes": ${totalDurationMinutes}
  },
  "source": {
    "textbookId": "${context.textbook.id}",
    "catalogLessonId": "${lesson.id}",
    "startPage": ${context.startPage},
    "endPage": ${context.endPage},
    "revision": ${context.currentRevision}
  },
  "requirements": {
    "competencies": [
      { "id": "OBJ-1", "category": "specific", "description": "..." },
      { "id": "OBJ-2", "category": "general", "description": "..." }
    ],
    "qualities": ["Chăm chỉ", "Trách nhiệm"]
  },
  "materials": {
    "teacher": ["SGK, máy chiếu, đồ dùng..."],
    "students": ["SGK, vở ghi, bộ đồ dùng..."]
  },
  "activities": [
    {
      "id": "act-1",
      "name": "Hoạt động 1: Khởi động",
      "phase": "warm_up",
      "durationMinutes": 5,
      "objectiveIds": ["OBJ-1"],
      "teacherActions": "...",
      "studentActions": "...",
      "questions": ["Câu hỏi gợi mở?"],
      "expectedProducts": "...",
      "assessment": "...",
      "sourceReferences": [
        { "pdfPage": ${context.startPage}, "evidence": "trích dẫn thật từ ngữ liệu SGK" }
      ],
      "isAiSupplemented": false
    }
  ],
  "homework": "...",
  "adjustmentsAfterLesson": ""
}
`;
}

/**
 * Generates a grounded lesson plan with QA validation and single repair pass.
 */
async function generateGroundedLessonPlan(db, scheduleItemId, options = {}) {
  // 1. Build and validate source context
  const context = await buildGroundedLessonSourceContext(db, scheduleItemId, options);
  const totalDurationMinutes = Number(options.totalDurationMinutes) || 35;

  // 2. Prepare prompt
  const prompt = buildLessonPlanPrompt({ context, totalDurationMinutes });
  const systemInstruction = "Bạn là chuyên gia sư phạm tiểu học GDPT 2018 Việt Nam. Bạn luôn xuất dữ liệu JSON chuẩn xác, trích dẫn trung thực từ Sách giáo khoa.";

  // 3. AI Generation
  let rawAiText = "";
  if (options.mockAiResponse) {
    rawAiText = typeof options.mockAiResponse === "function"
      ? await options.mockAiResponse(prompt, context)
      : options.mockAiResponse;
  } else if (options.aiClient && typeof options.aiClient.callAi === "function") {
    rawAiText = await options.aiClient.callAi(prompt, systemInstruction, options);
  } else {
    const aiService = getTeacherAiService();
    rawAiText = await aiService.callAi(prompt, systemInstruction, options);
  }

  let parsedPlan = parseAiJson(rawAiText);

  // Normalize core metadata if AI omitted them
  parsedPlan.schemaVersion = "lesson-plan-v1";
  parsedPlan.identity = {
    subject: context.canonicalSubject || context.scheduleItem.subject,
    grade: context.grade,
    bookSeriesId: context.bookSeriesId,
    lessonTitle: context.catalogLesson.title || context.scheduleItem.lesson_title,
    lessonPart: context.scheduleItem.lesson_part || null,
    totalDurationMinutes,
    ...(parsedPlan.identity || {})
  };
  parsedPlan.identity.totalDurationMinutes = totalDurationMinutes;

  parsedPlan.source = {
    textbookId: context.textbook.id,
    catalogLessonId: context.catalogLesson.id,
    startPage: context.startPage,
    endPage: context.endPage,
    revision: context.currentRevision,
    ...(parsedPlan.source || {})
  };

  parsedPlan.metadata = {
    generatedAt: new Date().toISOString(),
    model: options.model || "gemini-2.5-flash",
    repairAttempted: false,
    ...(parsedPlan.metadata || {})
  };

  // 4. Initial QA Validation
  let qaResult = validateLessonPlan(parsedPlan, context);

  // 5. Single Repair Pass if QA has fatal errors
  if (!qaResult.isValid) {
    parsedPlan.metadata.repairAttempted = true;

    // A. Deterministic Auto-Repair: duration sum mismatch
    if (qaResult.fatalErrors.some(e => e.code === "DURATION_MISMATCH")) {
      parsedPlan.activities = adjustActivityDurations(parsedPlan.activities, totalDurationMinutes);
    }

    // B. Deterministic Auto-Repair: missing studentActions
    if (qaResult.fatalErrors.some(e => e.code === "ACTIVITY_MISSING_STUDENT_ACTION")) {
      for (const act of parsedPlan.activities) {
        if (!act.studentActions || !String(act.studentActions).trim()) {
          act.studentActions = "Học sinh chú ý quan sát, thực hiện nhiệm vụ học tập theo hướng dẫn của giáo viên và tích cực tương tác.";
        }
      }
    }

    // Re-check QA after deterministic repair
    qaResult = validateLessonPlan(parsedPlan, context);

    // C. AI Repair Pass if still failing
    if (!qaResult.isValid) {
      const errorList = qaResult.fatalErrors.map((e, idx) => `${idx + 1}. [${e.code}] ${e.message}`).join("\n");
      const repairPrompt = `
Bản thảo Kế hoạch bài dạy (Giáo án) bạn vừa tạo có các lỗi vi phạm nghiêm trọng cần sửa:
${errorList}

DỮ LIỆU BẢN THẢO HIỆN TẠI:
${JSON.stringify(parsedPlan, null, 2)}

YÊU CẦU SỬA:
Hãy sửa chữa toàn bộ các lỗi trên, đảm bảo:
- Tổng thời lượng durationMinutes của các hoạt động PHẢI BẰNG CHÍNH XÁC ${totalDurationMinutes} phút.
- Mọi hoạt động phải có đầy đủ teacherActions và studentActions.
- Mọi mã mục tiêu OBJ-X phải được liên kết trong objectiveIds của ít nhất một hoạt động.
- Trích dẫn SGK trong sourceReferences phải có pdfPage nằm trong khoảng [${context.startPage}, ${context.endPage}] và evidence là trích dẫn nguyên văn từ SGK.

Chỉ trả về JSON hoàn chỉnh đã sửa trong khối codeblock json.
`;

      let repairRaw = "";
      if (options.repairAiResponse) {
        repairRaw = typeof options.repairAiResponse === "function"
          ? await options.repairAiResponse(repairPrompt, parsedPlan)
          : options.repairAiResponse;
      } else if (options.aiClient && typeof options.aiClient.callAi === "function") {
        repairRaw = await options.aiClient.callAi(repairPrompt, systemInstruction, options);
      } else {
        const aiService = getTeacherAiService();
        repairRaw = await aiService.callAi(repairPrompt, systemInstruction, options);
      }

      try {
        const repairedCandidate = parseAiJson(repairRaw);
        repairedCandidate.schemaVersion = "lesson-plan-v1";
        repairedCandidate.identity = { ...parsedPlan.identity, ...(repairedCandidate.identity || {}), totalDurationMinutes };
        repairedCandidate.source = { ...parsedPlan.source, ...(repairedCandidate.source || {}) };
        repairedCandidate.metadata = { ...parsedPlan.metadata, repairAttempted: true, repairedAt: new Date().toISOString() };

        // Final deterministic adjust
        if (repairedCandidate.activities) {
          repairedCandidate.activities = adjustActivityDurations(repairedCandidate.activities, totalDurationMinutes);
        }

        const recheckQa = validateLessonPlan(repairedCandidate, context);
        if (recheckQa.isValid) {
          parsedPlan = repairedCandidate;
          qaResult = recheckQa;
        } else {
          qaResult = recheckQa;
        }
      } catch (_) {}
    }
  }

  // 6. If QA is still invalid after repair pass -> Reject and DO NOT overwrite DB
  if (!qaResult.isValid) {
    const fatal = qaResult.fatalErrors[0];
    const error = new Error(`Giáo án không vượt qua kiểm định chất lượng: ${fatal.message}`);
    error.code = "LESSON_PLAN_QA_FAILED";
    error.fatalErrors = qaResult.fatalErrors;
    error.qa = qaResult;
    error.draftPlan = parsedPlan;
    throw error;
  }

  // 7. Atomic Upsert to Database (1:1 mapping per schedule_item_id)
  const planId = db.upsertGeneratedLessonPlan({
    scheduleItemId,
    subject: context.canonicalSubject || context.scheduleItem.subject,
    grade: context.grade,
    bookSeriesId: context.bookSeriesId,
    lessonTitle: context.catalogLesson.title || context.scheduleItem.lesson_title,
    lessonPart: context.scheduleItem.lesson_part || "",
    plan: parsedPlan,
    qaStatus: "pass",
    qaWarnings: qaResult.warnings
  });

  // Update schedule item status
  try {
    if (typeof db.updateScheduleItemStatus === "function") {
      db.updateScheduleItemStatus(scheduleItemId, "planned");
    } else if (typeof db.updateScheduleItem === "function") {
      db.updateScheduleItem(scheduleItemId, { status: "planned" });
    }
  } catch (_) {}

  return {
    success: true,
    planId,
    scheduleItemId,
    plan: parsedPlan,
    qa: qaResult,
    freshness: checkLessonPlanFreshness(parsedPlan, context.textbook, context.scheduleItem)
  };
}

/**
 * Bulk generation for all eligible items in a weekly schedule with bounded concurrency (1-2).
 */
async function generateLessonPlansForSchedule(db, scheduleId, options = {}) {
  const items = db.getScheduleItems(scheduleId);
  if (!items || items.length === 0) {
    return {
      scheduleId,
      totalItems: 0,
      generatedCount: 0,
      skippedSpecialist: 0,
      skippedUngrounded: 0,
      failedCount: 0,
      results: []
    };
  }

  const results = [];
  let generatedCount = 0;
  let skippedSpecialist = 0;
  let skippedUngrounded = 0;
  let failedCount = 0;

  // Process sequentially to keep concurrency bounded and prevent LLM rate limit exhaustion
  for (const item of items) {
    const isSpecialist = item.teacher_type === "specialist" || item.is_specialist === 1 || item.should_generate === 0;
    if (isSpecialist) {
      skippedSpecialist++;
      results.push({
        scheduleItemId: item.id,
        skipped: true,
        reason: "SCHEDULE_ITEM_SKIPPED",
        message: "Tiết dạy của giáo viên bộ môn"
      });
      continue;
    }

    if (!item.matched_lesson_id) {
      skippedUngrounded++;
      results.push({
        scheduleItemId: item.id,
        skipped: true,
        reason: "LESSON_NOT_MATCHED",
        message: "Chưa đối chiếu với Sách giáo khoa"
      });
      continue;
    }

    try {
      const res = await generateGroundedLessonPlan(db, item.id, options);
      generatedCount++;
      results.push({
        scheduleItemId: item.id,
        success: true,
        planId: res.planId,
        qaWarningsCount: res.qa.warnings.length
      });
    } catch (err) {
      failedCount++;
      results.push({
        scheduleItemId: item.id,
        success: false,
        code: err.code || "GENERATION_FAILED",
        error: err.message
      });
    }
  }

  return {
    scheduleId,
    totalItems: items.length,
    generatedCount,
    skippedSpecialist,
    skippedUngrounded,
    failedCount,
    results
  };
}

module.exports = {
  checkLessonPlanFreshness,
  buildLessonPlanPrompt,
  parseAiJson,
  generateGroundedLessonPlan,
  generateLessonPlansForSchedule
};
