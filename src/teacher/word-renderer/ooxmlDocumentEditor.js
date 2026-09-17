"use strict";

const {
  escapeXml,
  replacePlaceholdersInParagraph,
  replaceSemanticLabelsInParagraph
} = require("./ooxmlTextWriter");
const { renderActivityTableInDocumentXml } = require("./ooxmlTableRenderer");

/**
 * Builds standard formatted text for Section I (Requirements / Objectives).
 * @param {object} requirements 
 * @returns {string}
 */
function formatRequirementsText(requirements) {
  if (!requirements) return "";
  const lines = [];

  const comps = requirements.competencies || [];
  const specific = comps.filter(c => c.category === "specific" || !c.category);
  const general = comps.filter(c => c.category === "general");
  const qualities = requirements.qualities || [];

  lines.push("1. Về năng lực:");
  if (specific.length > 0) {
    lines.push("a) Năng lực đặc thù:");
    for (const s of specific) {
      lines.push(`- ${s.description || s.name || s}`);
    }
  }
  if (general.length > 0) {
    lines.push("b) Năng lực chung:");
    for (const g of general) {
      lines.push(`- ${g.description || g.name || g}`);
    }
  }

  if (qualities.length > 0) {
    lines.push("2. Về phẩm chất:");
    for (const q of qualities) {
      lines.push(`- ${typeof q === "string" ? q : (q.description || q.name || "")}`);
    }
  }

  return lines.join("\n");
}

/**
 * Builds standard formatted text for Section II (Materials / Equipment).
 * @param {object} materials 
 * @returns {string}
 */
function formatMaterialsText(materials) {
  if (!materials) return "";
  const lines = [];

  const teacher = materials.teacher || [];
  const students = materials.students || [];

  lines.push("1. Giáo viên:");
  if (teacher.length > 0) {
    for (const t of teacher) {
      lines.push(`- ${t}`);
    }
  } else {
    lines.push("- Kế hoạch bài dạy, bài giảng điện tử, thiết bị dạy học.");
  }

  lines.push("2. Học sinh:");
  if (students.length > 0) {
    for (const s of students) {
      lines.push(`- ${s}`);
    }
  } else {
    lines.push("- Sách giáo khoa, vở bài tập, đồ dùng học tập.");
  }

  return lines.join("\n");
}

/**
 * Builds placeholder dictionary from lesson plan, schedule item and options.
 * @param {object} plan 
 * @param {object} scheduleItem 
 * @param {object} options 
 * @returns {Record<string, string>}
 */
function buildPlaceholderDictionary(plan = {}, scheduleItem = {}, options = {}) {
  const identity = plan.identity || {};
  const lessonTitle = identity.lessonTitle || plan.lesson_title || plan.title || scheduleItem.lesson_title || "";
  const subject = identity.subject || plan.subject || scheduleItem.subject || "";
  const grade = identity.grade || plan.grade || scheduleItem.grade || "";
  const duration = identity.totalDurationMinutes || plan.duration_minutes || 35;
  const bookSeries = identity.bookSeriesId || plan.book_series_id || "";
  const lessonPart = identity.lessonPart || plan.lesson_part || scheduleItem.lesson_part || "";

  const reqText = formatRequirementsText(plan.requirements);
  const matText = formatMaterialsText(plan.materials);
  const adjText = plan.adjustmentsAfterLesson || scheduleItem.adjustment || "";

  const dict = {
    // Standard tags
    ten_bai: lessonTitle,
    mon: subject,
    lop: String(grade),
    thoi_luong: `${duration} phút`,
    bo_sach: bookSeries,
    phan_bai: lessonPart,
    hoc_ky: options.semester || "1",
    tuan: scheduleItem.week_number ? String(scheduleItem.week_number) : (options.weekNumber ? String(options.weekNumber) : ""),
    ngay_day: scheduleItem.date || options.date || "",
    tiet: scheduleItem.period_number ? String(scheduleItem.period_number) : (options.periodNumber ? String(options.periodNumber) : ""),
    
    // Content sections
    yeu_cau_can_dat: reqText,
    muc_tieu: reqText,
    do_dung_day_hoc: matText,
    thiet_bi: matText,
    chuan_bi: matText,
    dieu_chinh_sau_bai_day: adjText,
    rut_kinh_nghiem: adjText
  };

  return dict;
}

/**
 * Normalizes activity objects from either LessonPlanV1 schema or generic format.
 * @param {Array<object>} rawActivities 
 * @returns {Array<object>}
 */
function normalizeActivities(rawActivities = []) {
  return rawActivities.map((act, idx) => {
    const actNumber = act.activityNumber || idx + 1;
    const title = act.name || act.title || `Hoạt động ${actNumber}`;
    const phase = act.phase || "";
    const durationMinutes = act.durationMinutes || 0;
    const teacherActivity = act.teacherActions || act.teacherActivity || "";
    const studentActivity = act.studentActions || act.studentActivity || "";
    const expectedProduct = act.expectedProducts || act.expectedProduct || "";
    const objectives = act.objectives || (act.objectiveIds ? act.objectiveIds.join(", ") : "");
    const sourceReferences = (act.sourceReferences || []).map(r => ({
      textbook: r.textbook || "",
      page: r.pdfPage || r.page || null,
      quote: r.evidence || r.quote || ""
    }));

    return {
      activityNumber: actNumber,
      title,
      phase,
      durationMinutes,
      objectives,
      teacherActivity,
      studentActivity,
      expectedProduct,
      sourceReferences
    };
  });
}

/**
 * Orchestrates all edits on word/document.xml.
 * @param {string} documentXml 
 * @param {object} params
 * @param {object} params.plan Grounded LessonPlan
 * @param {object} params.scheduleItem Schedule Item
 * @param {object} params.analysis TemplateAnalysis
 * @param {object} params.options Render options
 * @returns {string} Updated word/document.xml
 */
function editDocumentXml(documentXml, { plan, scheduleItem = {}, analysis = {}, options = {} }) {
  if (!documentXml) return "";

  const placeholders = buildPlaceholderDictionary(plan, scheduleItem, options);
  const activities = normalizeActivities(plan.activities || []);

  // 1. Process paragraph-level tag replacements and semantic labels across all paragraphs
  const pRegex = /<w:p(?:\s[^>]*)?>([\s\S]*?)<\/w:p>/g;
  let modifiedXml = documentXml.replace(pRegex, (fullMatch) => {
    let p = fullMatch;

    // A. Replace explicit tags ({ten_bai}, etc.)
    p = replacePlaceholdersInParagraph(p, placeholders);

    // B. Semantic label replacement if explicit tags were not present
    const semanticLabels = [
      {
        patterns: [
          /^(?:Tên\s*bài(?:\s*học|\s*dạy)?|BÀI(?:\s*HỌC|\s*DẠY)?)\s*[:：]\s*/i,
          /^BÀI\s+\d+\s*[:：]\s*/i
        ],
        value: placeholders.ten_bai
      },
      {
        patterns: [
          /^(?:Môn(?:\s*học)?)\s*[:：]\s*/i
        ],
        value: placeholders.mon
      },
      {
        patterns: [
          /^(?:Lớp|Khối)\s*[:：]\s*/i
        ],
        value: placeholders.lop
      },
      {
        patterns: [
          /^(?:Thời\s*lượng|Số\s*tiết)\s*[:：]\s*/i
        ],
        value: placeholders.thoi_luong
      }
    ];

    p = replaceSemanticLabelsInParagraph(p, semanticLabels);

    return p;
  });

  // 2. Render activity table if table mapping exists
  const mappings = analysis.mappings || {};
  const tableMapping = mappings.activityTable || null;

  if (tableMapping && activities.length > 0) {
    modifiedXml = renderActivityTableInDocumentXml(modifiedXml, tableMapping, activities, options);
  }

  return modifiedXml;
}

module.exports = {
  formatRequirementsText,
  formatMaterialsText,
  buildPlaceholderDictionary,
  normalizeActivities,
  editDocumentXml
};
