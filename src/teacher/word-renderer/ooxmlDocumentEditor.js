"use strict";

const {
  escapeXml,
  replacePlaceholdersInParagraph,
  replaceSemanticLabelsInParagraph,
  parseDocumentParagraphs,
  locateDocumentParagraphByAnalysisIndex
} = require("./ooxmlTextWriter");
const { renderActivityTableInDocumentXml } = require("./ooxmlTableRenderer");

/**
 * Builds formatted lines for Section I (Requirements / Objectives).
 * @param {object} requirements 
 * @returns {string[]}
 */
function formatRequirementsLines(requirements) {
  if (!requirements) return [];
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

  return lines;
}

/**
 * Builds standard formatted text for Section I.
 * @param {object} requirements 
 * @returns {string}
 */
function formatRequirementsText(requirements) {
  return formatRequirementsLines(requirements).join("\n");
}

/**
 * Builds formatted lines for Section II (Materials / Equipment).
 * NEVER invents pedagogical content when materials lists are empty.
 * @param {object} materials 
 * @returns {string[]}
 */
function formatMaterialsLines(materials) {
  if (!materials) return [];
  const lines = [];

  const teacher = Array.isArray(materials.teacher) ? materials.teacher : [];
  const students = Array.isArray(materials.students) ? materials.students : [];

  if (teacher.length > 0) {
    lines.push("1. Giáo viên:");
    for (const t of teacher) {
      lines.push(`- ${t}`);
    }
  }

  if (students.length > 0) {
    lines.push("2. Học sinh:");
    for (const s of students) {
      lines.push(`- ${s}`);
    }
  }

  return lines;
}

/**
 * Builds standard formatted text for Section II (Materials / Equipment).
 * @param {object} materials 
 * @returns {string}
 */
function formatMaterialsText(materials) {
  return formatMaterialsLines(materials).join("\n");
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
  // Requirement 13: Use ONLY plan.adjustmentsAfterLesson. Do not use scheduleItem.adjustment.
  const adjText = plan.adjustmentsAfterLesson || "";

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
 * Preserves questions and assessment (Requirement 15).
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
    const questions = Array.isArray(act.questions) ? act.questions : [];
    const assessment = act.assessment || "";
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
      questions,
      assessment,
      expectedProduct,
      sourceReferences
    };
  });
}

/**
 * Resolves a safe replacement or insertion region for a semantic section body.
 * Invariants:
 * - Heading paragraph remains untouched.
 * - Direct body paragraphs after heading before any structural boundary (<w:tbl>, <w:sdt>) are replaceable.
 * - Never deletes or slices across table boundaries.
 * - If no safe direct body paragraph exists before the boundary, returns an "insert" action right after the heading.
 * 
 * @param {string} documentXml 
 * @param {object} mapping 
 * @param {Array<object>} [allParas] Pre-parsed paragraphs from parseDocumentParagraphs(documentXml)
 * @returns {{action: "replace"|"insert", replaceStart?: number, replaceEnd?: number, insertPos?: number, prototypeP: object, headingP: object, safeParas: Array<object>}|null}
 */
function resolveSafeSectionBodyRegion(documentXml, mapping, allParas) {
  if (!documentXml || !mapping || mapping.startParagraphIndex === undefined || mapping.startParagraphIndex === null) {
    return null;
  }

  const paras = allParas || parseDocumentParagraphs(documentXml);
  const headingIdx = mapping.startParagraphIndex;
  const headingP = paras[headingIdx];
  if (!headingP) return null;

  const startCandidateIdx = headingIdx + 1;
  const endCandidateIdx = (mapping.endParagraphIndex !== undefined && mapping.endParagraphIndex !== null)
    ? mapping.endParagraphIndex
    : headingIdx;

  const safeParas = [];
  let prevEnd = headingP.endIndex;

  for (let i = startCandidateIdx; i <= endCandidateIdx; i++) {
    const p = paras[i];
    if (!p) break;

    // Check if there is any table or content control opening tag between previous element and this paragraph
    const xmlBetween = documentXml.substring(prevEnd, p.startIndex);
    if (/<w:tbl(?:\s[^>]*)?>/i.test(xmlBetween) || /<w:sdt(?:\s[^>]*)?>/i.test(xmlBetween)) {
      break;
    }

    // Stop if paragraph itself is inside a table or content control
    if (!p.directBodyParagraph) {
      break;
    }

    safeParas.push(p);
    prevEnd = p.endIndex;
  }

  if (safeParas.length > 0) {
    const firstP = safeParas[0];
    const lastP = safeParas[safeParas.length - 1];
    return {
      action: "replace",
      replaceStart: firstP.startIndex,
      replaceEnd: lastP.endIndex,
      prototypeP: firstP,
      headingP,
      safeParas
    };
  }

  return {
    action: "insert",
    insertPos: headingP.endIndex,
    prototypeP: headingP,
    headingP,
    safeParas: []
  };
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
function editDocumentXml(documentXml, paramsOrPlan = {}, maybeAnalysis = {}, maybeOptions = {}) {
  if (!documentXml) return "";

  let plan;
  let scheduleItem = {};
  let analysis = {};
  let options = {};

  if (paramsOrPlan && paramsOrPlan.plan) {
    plan = paramsOrPlan.plan;
    scheduleItem = paramsOrPlan.scheduleItem || {};
    analysis = paramsOrPlan.analysis || {};
    options = paramsOrPlan.options || {};
  } else {
    plan = paramsOrPlan || {};
    scheduleItem = {};
    analysis = maybeAnalysis || {};
    options = maybeOptions || {};
  }

  const placeholders = buildPlaceholderDictionary(plan, scheduleItem, options);
  const activities = normalizeActivities(plan.activities || []);
  const mappings = analysis.mappings || {};

  // Reject explicit mapping into section tables if renderer cannot handle it (Requirement 12)
  const sectionKeys = ["requirementsSection", "materialsSection", "adjustmentsSection", "homeworkSection"];
  for (const key of sectionKeys) {
    const m = mappings[key];
    if (m && (m.targetType === "table" || m.insideTable || m.tableIndex !== undefined)) {
      const err = new Error(`UNSUPPORTED_SECTION_TABLE_MAPPING: Ánh xạ phần '${key}' nhắm vào bảng, hiện chưa được hỗ trợ.`);
      err.code = "UNSUPPORTED_SECTION_TABLE_MAPPING";
      err.sectionKey = key;
      throw err;
    }
  }

  let modifiedXml = documentXml;

  // 1. Process explicit tag replacements across paragraphs if tags exist
  const hasExplicitTags = /\{[#\/]?[a-zA-Z0-9_.\-]+\}/.test(modifiedXml);
  if (hasExplicitTags) {
    const pRegex = /<w:p(?:\s[^>]*)?>([\s\S]*?)<\/w:p>/g;
    modifiedXml = modifiedXml.replace(pRegex, (fullMatch) => {
      return replacePlaceholdersInParagraph(fullMatch, placeholders);
    });
  }

  // 2. Mapped metadata paragraph replacement (Requirement 9)
  // Only edit the specific mapped paragraph, preventing global replacement of words like "Bài:" inside body content
  const metadataMappings = [
    { mapping: mappings.lessonTitle, value: placeholders.ten_bai, patterns: [/^(?:Tên\s*bài(?:\s*học|\s*dạy)?|BÀI(?:\s*HỌC|\s*DẠY)?)\s*[:：]\s*/i, /^BÀI\s+\d+\s*[:：]\s*/i] },
    { mapping: mappings.subject, value: placeholders.mon, patterns: [/^(?:Môn(?:\s*học)?)\s*[:：]\s*/i] },
    { mapping: mappings.grade, value: placeholders.lop, patterns: [/^(?:Lớp|Khối)\s*[:：]\s*/i] },
    { mapping: mappings.duration, value: placeholders.thoi_luong, patterns: [/^(?:Thời\s*lượng|Số\s*tiết)\s*[:：]\s*/i] }
  ];

  for (const item of metadataMappings) {
    if (item.mapping && item.mapping.paragraphIndex !== undefined && item.mapping.paragraphIndex !== null && item.value) {
      const pIdx = item.mapping.paragraphIndex;
      const targetP = locateDocumentParagraphByAnalysisIndex(modifiedXml, pIdx);
      if (targetP) {
        const updatedP = replaceSemanticLabelsInParagraph(targetP.rawXml, [{ patterns: item.patterns, value: item.value }]);
        if (updatedP !== targetP.rawXml) {
          modifiedXml = modifiedXml.substring(0, targetP.startIndex) + updatedP + modifiedXml.substring(targetP.endIndex);
        }
      }
    }
  }

  // 3. Semantic section replacements for normal Word templates (Requirements 8, 9, 10, 11, 12, 13)
  // Replace body paragraphs of requirementsSection, materialsSection, adjustmentsSection while preserving headings
  const sectionReplacements = [];

  if (mappings.requirementsSection && mappings.requirementsSection.startParagraphIndex !== undefined) {
    const lines = formatRequirementsLines(plan.requirements);
    sectionReplacements.push({
      startParagraphIndex: mappings.requirementsSection.startParagraphIndex,
      endParagraphIndex: mappings.requirementsSection.endParagraphIndex,
      lines,
      name: "requirements"
    });
  }

  if (mappings.materialsSection && mappings.materialsSection.startParagraphIndex !== undefined) {
    const lines = formatMaterialsLines(plan.materials);
    sectionReplacements.push({
      startParagraphIndex: mappings.materialsSection.startParagraphIndex,
      endParagraphIndex: mappings.materialsSection.endParagraphIndex,
      lines,
      name: "materials"
    });
  }

  if (mappings.adjustmentsSection && mappings.adjustmentsSection.startParagraphIndex !== undefined) {
    const adj = plan.adjustmentsAfterLesson || "";
    const lines = adj ? [adj] : [];
    sectionReplacements.push({
      startParagraphIndex: mappings.adjustmentsSection.startParagraphIndex,
      endParagraphIndex: mappings.adjustmentsSection.endParagraphIndex,
      lines,
      name: "adjustments"
    });
  }

  // Homework mapping (Requirement 14)
  let hwRendered = false;
  let hwText = "";
  if (plan.homework) {
    if (typeof plan.homework === "string") {
      hwText = plan.homework.trim();
    } else if (typeof plan.homework === "object") {
      if (Array.isArray(plan.homework)) {
        hwText = plan.homework.map(item => (typeof item === "string" ? item : (item.description || item.content || JSON.stringify(item)))).join("; ");
      } else {
        hwText = plan.homework.description || plan.homework.content || JSON.stringify(plan.homework);
      }
    }
  }

  if (hwText) {
    if (mappings.homeworkSection && mappings.homeworkSection.startParagraphIndex !== undefined) {
      sectionReplacements.push({
        startParagraphIndex: mappings.homeworkSection.startParagraphIndex,
        endParagraphIndex: mappings.homeworkSection.endParagraphIndex,
        lines: [hwText],
        name: "homework"
      });
      hwRendered = true;
    }
  }

  // Process section replacements from highest paragraph index to lowest so earlier indices remain valid
  sectionReplacements.sort((a, b) => b.startParagraphIndex - a.startParagraphIndex);

  for (const sec of sectionReplacements) {
    const paras = parseDocumentParagraphs(modifiedXml);
    const region = resolveSafeSectionBodyRegion(modifiedXml, sec, paras);
    if (!region) continue;

    // Determine prototype pPr and rPr for new body paragraphs
    let protoPPr = "";
    let protoRPr = "";
    if (region.prototypeP) {
      const pInner = region.prototypeP.innerXml;
      const pPrM = pInner.match(/<w:pPr(?:\s[^>]*)?>[\s\S]*?<\/w:pPr>/i);
      if (pPrM) protoPPr = pPrM[0];
      const rPrM = pInner.match(/<w:rPr(?:\s[^>]*)?>[\s\S]*?<\/w:rPr>/i);
      if (rPrM) protoRPr = rPrM[0];
    }

    let newXml = "";
    if (sec.lines.length > 0) {
      newXml = sec.lines.map(line => {
        const escaped = escapeXml(line);
        return `<w:p>${protoPPr}<w:r>${protoRPr}<w:t xml:space="preserve">${escaped}</w:t></w:r></w:p>`;
      }).join("");
    } else {
      newXml = `<w:p>${protoPPr}</w:p>`;
    }

    if (region.action === "replace") {
      modifiedXml = modifiedXml.substring(0, region.replaceStart) + newXml + modifiedXml.substring(region.replaceEnd);
    } else if (region.action === "insert") {
      modifiedXml = modifiedXml.substring(0, region.insertPos) + newXml + modifiedXml.substring(region.insertPos);
    }
  }

  // Safe fallback for homework if not rendered in a dedicated section (Requirements 14 & 15)
  if (hwText && !hwRendered) {
    let inserted = false;
    if (mappings.adjustmentsSection && mappings.adjustmentsSection.startParagraphIndex !== undefined) {
      const paras = parseDocumentParagraphs(modifiedXml);
      const adjHeadingP = paras[mappings.adjustmentsSection.startParagraphIndex];
      if (adjHeadingP && adjHeadingP.directBodyParagraph) {
        let protoPPr = "";
        let protoRPr = "";
        const pInner = adjHeadingP.innerXml;
        const pPrM = pInner.match(/<w:pPr(?:\s[^>]*)?>[\s\S]*?<\/w:pPr>/i);
        if (pPrM) protoPPr = pPrM[0];
        const rPrM = pInner.match(/<w:rPr(?:\s[^>]*)?>[\s\S]*?<\/w:rPr>/i);
        if (rPrM) protoRPr = rPrM[0];

        const hwXml = `<w:p>${protoPPr}<w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">Bài tập về nhà: </w:t></w:r><w:r>${protoRPr}<w:t xml:space="preserve">${escapeXml(hwText)}</w:t></w:r></w:p>`;
        modifiedXml = modifiedXml.substring(0, adjHeadingP.startIndex) + hwXml + modifiedXml.substring(adjHeadingP.startIndex);
        inserted = true;
        hwRendered = true;
      }
    }

    if (!inserted) {
      if (options.warnings && Array.isArray(options.warnings)) {
        options.warnings.push("HOMEWORK_NOT_RENDERED: Không tìm thấy vị trí an toàn để chèn bài tập về nhà.");
      }
    }
  }

  // 4. Render activity table if table mapping exists
  const tableMapping = mappings.activityTable || null;
  if (tableMapping && activities.length > 0) {
    modifiedXml = renderActivityTableInDocumentXml(modifiedXml, tableMapping, activities, options);
  }

  return modifiedXml;
}

module.exports = {
  formatRequirementsLines,
  formatRequirementsText,
  formatMaterialsLines,
  formatMaterialsText,
  buildPlaceholderDictionary,
  normalizeActivities,
  resolveSafeSectionBodyRegion,
  editDocumentXml
};

