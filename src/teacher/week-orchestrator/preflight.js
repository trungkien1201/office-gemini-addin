"use strict";

const { validateTeachingProfileV2 } = require("../profile/teachingProfileV2");

/**
 * Performs preflight readiness check across all items and resources
 * before initiating generation. Groups issues to avoid multiple round-trips.
 */
function runPreflightReadiness({ profile, items = [], db = null } = {}) {
  const blockingIssues = [];
  const nonBlockingWarnings = [];
  const readyItems = [];

  // 1. Profile Level Validations
  const profileVal = validateTeachingProfileV2(profile);
  if (!profileVal.ready) {
    blockingIssues.push(...profileVal.blockingIssues);
  }
  if (profileVal.warnings && profileVal.warnings.length) {
    nonBlockingWarnings.push(...profileVal.warnings);
  }

  // If grade is completely unconfigured, entire run is blocked
  if (!profile || !profile.grade) {
    return {
      ready: false,
      readyItems: [],
      blockingIssues,
      nonBlockingWarnings
    };
  }

  const books = profile.subjectBooks || {};
  const specialRules = profile.specialLessonRules || {};

  // 2. Item-by-item checks
  for (const item of items) {
    const itemIssues = [];
    const itemWarnings = [];

    // Specialist skipped items are always ready (policy: SKIP_SPECIALIST)
    if (item.generationPolicy === "SKIP_SPECIALIST" || item.isSpecialist) {
      readyItems.push({ itemId: item.id, status: "skipped_specialist" });
      continue;
    }

    const subject = item.canonicalSubject;
    const tags = Array.isArray(item.tags) ? item.tags : [];

    // Check SGK configured for textbook-based items
    if (item.sourcePolicy === "textbook" || (!tags.includes("TC") && subject !== "HĐTN" && subject !== "Thư viện")) {
      const bookCfg = books[subject]
        || (subject === "TNXH" ? books["Tự nhiên và Xã hội"] : null)
        || (subject === "Tự nhiên và Xã hội" ? books["TNXH"] : null);
      if (!bookCfg || !bookCfg.series) {
        itemIssues.push({
          code: "TEXTBOOK_NOT_CONFIGURED",
          itemId: item.id,
          subject,
          message: `Chưa cấu hình bộ sách cho môn ${subject}.`
        });
      } else if (db && typeof db.getTextbookByGradeSubjectSeries === "function") {
        // Query database to check if textbook exists and is indexed
        try {
          const tb = db.getTextbookByGradeSubjectSeries(profile.grade, subject, bookCfg.series, bookCfg.volume || 1);
          if (!tb) {
            itemIssues.push({
              code: "TEXTBOOK_NOT_FOUND",
              itemId: item.id,
              subject,
              message: `Không tìm thấy SGK ${subject} lớp ${profile.grade} bộ "${bookCfg.series}" trong kho tài liệu.`
            });
          } else {
            if (tb.index_status !== "indexed" && tb.index_status !== "completed") {
              itemIssues.push({
                code: "TEXTBOOK_INDEX_PENDING",
                itemId: item.id,
                subject,
                textbookId: tb.id,
                message: `SGK ${tb.title} chưa hoàn tất chỉ mục (trạng thái: ${tb.index_status}).`
              });
            }
            if (tb.understanding_status && tb.understanding_status !== "completed") {
              itemWarnings.push({
                code: "TEXTBOOK_UNDERSTANDING_PARTIAL",
                itemId: item.id,
                subject,
                textbookId: tb.id,
                message: `SGK ${tb.title} có trạng thái hiểu đa phương thức chưa hoàn tất (trạng thái: ${tb.understanding_status}).`
              });
            }
          }
        } catch (_) {}
      }
    }

    // Check GDĐP (Local Education) source requirement
    if (item.parsedAdjustments && item.parsedAdjustments.type === "local_education") {
      const province = item.parsedAdjustments.province || profile.province || profile.locality;
      const approvedLocalRes = (profile.localEducationResources || []).find(r =>
        (!r.province || r.province.toLowerCase() === (province || "").toLowerCase()) && r.approved
      );
      if (!approvedLocalRes && (!profile.localEducationResources || profile.localEducationResources.length === 0)) {
        itemIssues.push({
          code: "LOCAL_EDUCATION_RESOURCE_MISSING",
          itemId: item.id,
          topic: item.parsedAdjustments.topic,
          province,
          message: `Chưa có tài liệu Giáo dục địa phương được phê duyệt cho chủ đề "${item.parsedAdjustments.topic}" (${province}).`
        });
      }
    }

    // Check STEM source requirement
    if (item.parsedAdjustments && item.parsedAdjustments.type === "stem") {
      const approvedStemRes = (profile.stemResources || []).find(r => r.approved);
      if (!approvedStemRes && (!profile.stemResources || profile.stemResources.length === 0)) {
        itemIssues.push({
          code: "STEM_RESOURCE_MISSING",
          itemId: item.id,
          topic: item.parsedAdjustments.topic,
          message: `Chưa có tài liệu hướng dẫn/vật liệu cho hoạt động STEM (${item.parsedAdjustments.topic}).`
        });
      }
    }

    // Check Library policy requirement
    if (item.canonicalSubject === "Thư viện") {
      const libPolicy = profile.libraryPolicy || specialRules.libraryPolicy;
      if (!libPolicy) {
        itemIssues.push({
          code: "LIBRARY_POLICY_UNCONFIGURED",
          itemId: item.id,
          message: "Tiết thư viện chưa có quy ước xử lý (chuẩn bị thư viện hay hoạt động đọc sách)."
        });
      }
    }

    // Check AI tag clarification if present
    if (tags.includes("AI")) {
      const aiPolicy = specialRules.aiTagPolicy;
      if (!aiPolicy) {
        itemWarnings.push({
          code: "AI_TAG_POLICY_MISSING",
          itemId: item.id,
          message: `Tiết ${item.canonicalSubject} có nhãn TC-AI chưa được xác định chính sách cụ thể trong hồ sơ.`
        });
      }
    }

    if (itemIssues.length > 0) {
      blockingIssues.push(...itemIssues);
    } else {
      readyItems.push({ itemId: item.id, status: "ready" });
    }

    if (itemWarnings.length > 0) {
      nonBlockingWarnings.push(...itemWarnings);
    }
  }

  return {
    ready: blockingIssues.length === 0,
    readyItems,
    blockingIssues,
    nonBlockingWarnings
  };
}

module.exports = {
  runPreflightReadiness
};
