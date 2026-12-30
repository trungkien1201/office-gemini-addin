"use strict";

const { normalizeLessonContentText } = require("../utils");
const {
  escapeXml,
  replacePlaceholdersInParagraph,
  replaceContextualPlaceholdersInParagraph,
  replaceSemanticLabelsInParagraph,
  parseDocumentParagraphs,
  locateDocumentParagraphByAnalysisIndex,
  forEachOuterParagraphSafely,
  normalizeParagraphAlignmentLeftXml,
  normalizeParagraphsInXml,
  standardizeRuns14ptInXml
} = require("./ooxmlTextWriter");
const { renderActivityTableInDocumentXml } = require("./ooxmlTableRenderer");

/**
 * Extracts text from a requirement/material entry and normalizes it with normalizeLessonContentText.
 * @param {string|object} entry
 * @returns {string}
 */
function normalizeEntryText(entry) {
  const raw = typeof entry === "string"
    ? entry
    : (entry && (entry.description || entry.name)) || (entry == null ? "" : String(entry));
  return normalizeLessonContentText(String(raw));
}

/**
 * Converts a list of requirement/material entries into normalized bullet lines.
 * Multi-line entries are split cleanly so each line maps to a standalone paragraph.
 * @param {Array<string|object>} items
 * @returns {string[]}
 */
function toNormalizedBulletLines(items) {
  const lines = [];
  for (const item of items) {
    const normalized = normalizeEntryText(item);
    if (!normalized) continue;
    const subLines = normalized.split("\n").filter(Boolean);
    subLines.forEach((part, idx) => {
      lines.push(idx === 0 ? `- ${part}` : part);
    });
  }
  return lines;
}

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

  const specificLines = toNormalizedBulletLines(specific);
  const generalLines = toNormalizedBulletLines(general);
  const qualityLines = toNormalizedBulletLines(qualities);

  lines.push("1. Về năng lực:");
  if (specificLines.length > 0) {
    lines.push("a) Năng lực đặc thù:");
    lines.push(...specificLines);
  }
  if (generalLines.length > 0) {
    lines.push("b) Năng lực chung:");
    lines.push(...generalLines);
  }

  if (qualityLines.length > 0) {
    lines.push("2. Về phẩm chất:");
    lines.push(...qualityLines);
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
  const teacherLines = toNormalizedBulletLines(teacher);
  const studentLines = toNormalizedBulletLines(students);

  if (teacherLines.length > 0) {
    lines.push("1. Giáo viên:");
    lines.push(...teacherLines);
  }

  if (studentLines.length > 0) {
    lines.push("2. Học sinh:");
    lines.push(...studentLines);
  }

  return lines;
}

/**
 * Replaces the standard [Nội dung cần đạt] placeholder in a paragraph using normalized content.
 * @param {string} pXml
 * @param {string} val
 * @returns {string}
 */
function replaceRequirementContentPlaceholder(pXml, val) {
  const normVal = normalizeLessonContentText(val == null ? "" : String(val));
  return replacePlaceholdersInParagraph(pXml, {
    "[Nội dung cần đạt]": normVal,
    "[nội dung cần đạt]": normVal
  });
}

/**
 * In-place replacement for Section I (Requirements) when template paragraphs contain fillable placeholders.
 * Returns updated XML if handled in-place; returns null if no placeholders exist.
 */
function fillRequirementsSectionInPlace(documentXml, mapping, plan) {
  if (!documentXml || !mapping || mapping.startParagraphIndex === undefined) return null;
  const paras = parseDocumentParagraphs(documentXml);
  const region = resolveSafeSectionBodyRegion(documentXml, mapping, paras);
  if (!region || !region.safeParas || region.safeParas.length === 0) return null;

  const hasPlaceholders = region.safeParas.some(p =>
    /\[(?:Yêu\s*cầu\s*cần\s*đạt|Nội\s*dung\s*(?:cần\s*đạt|yêu\s*cầu)|Mục\s*tiêu)[^\]]*\]/i.test(p.text) ||
    /\[(?:Năng\s*lực|Phẩm\s*chất)[^\]]*\]/i.test(p.text)
  );
  if (!hasPlaceholders) return null;

  const comps = (plan && plan.requirements && Array.isArray(plan.requirements.competencies)) ? plan.requirements.competencies : [];
  const specific = comps.filter(c => c.category === "specific" || !c.category);
  const general = comps.filter(c => c.category === "general");
  const qualities = (plan && plan.requirements && Array.isArray(plan.requirements.qualities)) ? plan.requirements.qualities : [];

  const specificPool = specific.map(normalizeEntryText).filter(Boolean);
  const generalPool = general.map(normalizeEntryText).filter(Boolean);
  const qualityPool = qualities.map(normalizeEntryText).filter(Boolean);
  const allPool = [...specificPool, ...generalPool, ...qualityPool];

  let modified = documentXml;

  for (let i = region.safeParas.length - 1; i >= 0; i--) {
    const p = region.safeParas[i];
    let updatedP = p.rawXml;

    if (/tự\s*chủ|tự\s*học/i.test(p.text) && /\[(?:Nội\s*dung\s*cần\s*đạt|.*?)\]/i.test(p.text)) {
      const val = generalPool.find(x => /tự\s*chủ|tự\s*học/i.test(x)) || generalPool[0] || (allPool.length > 0 ? allPool.shift() : "");
      updatedP = replaceRequirementContentPlaceholder(updatedP, val);
    } else if (/giải\s*quyết\s*vấn\s*đề|sáng\s*tạo/i.test(p.text) && /\[(?:Nội\s*dung\s*cần\s*đạt|.*?)\]/i.test(p.text)) {
      const val = generalPool.find(x => /giải\s*quyết|sáng\s*tạo/i.test(x)) || generalPool[1] || (allPool.length > 0 ? allPool.shift() : "");
      updatedP = replaceRequirementContentPlaceholder(updatedP, val);
    } else if (/giao\s*tiếp|hợp\s*tác/i.test(p.text) && /\[(?:Nội\s*dung\s*cần\s*đạt|.*?)\]/i.test(p.text)) {
      const val = generalPool.find(x => /giao\s*tiếp|hợp\s*tác/i.test(x)) || generalPool[2] || (allPool.length > 0 ? allPool.shift() : "");
      updatedP = replaceRequirementContentPlaceholder(updatedP, val);
    } else if (/nhân\s*ái/i.test(p.text) && /\[(?:Nội\s*dung\s*cần\s*đạt|.*?)\]/i.test(p.text)) {
      const val = qualityPool.find(x => /nhân\s*ái/i.test(x)) || qualityPool[0] || (allPool.length > 0 ? allPool.shift() : "");
      updatedP = replaceRequirementContentPlaceholder(updatedP, val);
    } else if (/chăm\s*chỉ/i.test(p.text) && /\[(?:Nội\s*dung\s*cần\s*đạt|.*?)\]/i.test(p.text)) {
      const val = qualityPool.find(x => /chăm\s*chỉ/i.test(x)) || qualityPool[1] || (allPool.length > 0 ? allPool.shift() : "");
      updatedP = replaceRequirementContentPlaceholder(updatedP, val);
    } else if (/trách\s*nhiệm/i.test(p.text) && /\[(?:Nội\s*dung\s*cần\s*đạt|.*?)\]/i.test(p.text)) {
      const val = qualityPool.find(x => /trách\s*nhiệm/i.test(x)) || qualityPool[2] || (allPool.length > 0 ? allPool.shift() : "");
      updatedP = replaceRequirementContentPlaceholder(updatedP, val);
    } else if (/công\s*nghệ/i.test(p.text) && /\[(?:Nội\s*dung\s*cần\s*đạt|.*?)\]/i.test(p.text)) {
      const val = specificPool.find(x => /công\s*nghệ/i.test(x)) || specificPool[0] || (allPool.length > 0 ? allPool.shift() : "");
      updatedP = replaceRequirementContentPlaceholder(updatedP, val);
    } else if (/kỹ\s*năng\s*sống/i.test(p.text) && /\[(?:Nội\s*dung\s*cần\s*đạt|.*?)\]/i.test(p.text)) {
      const val = qualityPool.find(x => /kỹ\s*năng|thói\s*quen|tự\s*giác/i.test(x)) || qualityPool[qualityPool.length - 1] || (allPool.length > 0 ? allPool.shift() : "");
      updatedP = replaceRequirementContentPlaceholder(updatedP, val);
    } else if (/\[(?:Yêu\s*cầu\s*cần\s*đạt|Nội\s*dung\s*cần\s*đạt)[^\]]*\]/i.test(p.text)) {
      if (allPool.length > 0) {
        const itemVal = normalizeLessonContentText(allPool.shift());
        const placeholderMatch = p.text.match(/\[(?:Yêu\s*cầu\s*cần\s*đạt[^\]]*|Nội\s*dung\s*cần\s*đạt[^\]]*)\]/i);
        if (placeholderMatch) {
          const map = {}; map[placeholderMatch[0]] = itemVal;
          updatedP = replacePlaceholdersInParagraph(updatedP, map);
        }
      } else {
        // Hết mục yêu cầu cần đạt, loại bỏ dòng placeholder thừa để tránh còn dấu "- " rỗng
        updatedP = "";
      }
    }

    if (updatedP === "") {
      modified = modified.substring(0, p.startIndex) + modified.substring(p.endIndex);
    } else if (updatedP !== p.rawXml) {
      modified = modified.substring(0, p.startIndex) + updatedP + modified.substring(p.endIndex);
    }
  }

  return modified;
}

/**
 * In-place replacement for Section II (Materials) when template paragraphs contain fillable placeholders.
 * Returns updated XML if handled in-place; returns null if no placeholders exist.
 */
function fillMaterialsSectionInPlace(documentXml, mapping, plan) {
  if (!documentXml || !mapping) return null;
  const paras = parseDocumentParagraphs(documentXml);

  // Dynamic heading lookup to avoid index drift from earlier section edits
  let effectiveMapping = Object.assign({}, mapping);
  const matHeadingIdx = paras.findIndex(p =>
    /^(?:II|2)\s*[\.:]\s*ĐỒ\s*DÙNG/i.test(p.text) ||
    /ĐỒ\s*DÙNG\s*DẠY\s*HỌC|THIẾT\s*BỊ\s*DẠY\s*HỌC/i.test(p.text)
  );
  if (matHeadingIdx !== -1) {
    effectiveMapping.startParagraphIndex = matHeadingIdx;
    const nextHeadingIdx = paras.findIndex((p, idx) =>
      idx > matHeadingIdx && (
        /^(?:III|3)\s*[\.:]/i.test(p.text) ||
        /HOẠT\s*ĐỘNG\s*DẠY\s*HỌC/i.test(p.text) ||
        !p.directBodyParagraph
      )
    );
    effectiveMapping.endParagraphIndex = (nextHeadingIdx !== -1 && nextHeadingIdx > matHeadingIdx)
      ? nextHeadingIdx - 1
      : (paras.length - 1);
  }

  const region = resolveSafeSectionBodyRegion(documentXml, effectiveMapping, paras);
  if (!region || !region.safeParas || region.safeParas.length === 0) return null;

  const hasPlaceholders = region.safeParas.some(p =>
    /\[(?:Đồ\s*dùng|Thiết\s*bị|Chuẩn\s*bị)[^\]]*\]/i.test(p.text)
  );
  if (!hasPlaceholders) return null;

  const mats = (plan && plan.materials) || {};
  const teacherList = (Array.isArray(mats.teacher) ? mats.teacher : []).map(normalizeEntryText).filter(Boolean);
  const studentList = (Array.isArray(mats.students) ? mats.students : []).map(normalizeEntryText).filter(Boolean);
  const teacherMats = normalizeLessonContentText(teacherList.join("; ")) || "SGK, kế hoạch bài dạy, bài giảng điện tử / tranh ảnh.";
  const studentMats = normalizeLessonContentText(studentList.join("; ")) || "SGK, vở bài tập, đồ dùng học tập.";

  let modified = documentXml;

  for (let i = region.safeParas.length - 1; i >= 0; i--) {
    const p = region.safeParas[i];
    let updatedP = p.rawXml;

    if (/GV|giáo\s*viên/i.test(p.text) && /\[(?:Đồ\s*dùng|Học\s*liệu|Chuẩn\s*bị)[^\]]*\]/i.test(p.text)) {
      const ph = (p.text.match(/\[(?:Đồ\s*dùng|Học\s*liệu|Chuẩn\s*bị)[^\]]*\]/i) || [])[0];
      if (ph) {
        const map = {}; map[ph] = teacherMats;
        updatedP = replacePlaceholdersInParagraph(updatedP, map);
      }
    } else if (/HS|học\s*sinh/i.test(p.text) && /\[(?:Đồ\s*dùng|Học\s*liệu|Chuẩn\s*bị)[^\]]*\]/i.test(p.text)) {
      const ph = (p.text.match(/\[(?:Đồ\s*dùng|Học\s*liệu|Chuẩn\s*bị)[^\]]*\]/i) || [])[0];
      if (ph) {
        const map = {}; map[ph] = studentMats;
        updatedP = replacePlaceholdersInParagraph(updatedP, map);
      }
    } else if (/\[(?:Đồ\s*dùng|Thiết\s*bị|Chuẩn\s*bị)[^\]]*\]/i.test(p.text)) {
      const ph = (p.text.match(/\[(?:Đồ\s*dùng|Thiết\s*bị|Chuẩn\s*bị)[^\]]*\]/i) || [])[0];
      if (ph) {
        const map = {};
        map[ph] = (i === region.safeParas.length - 1) ? `Học sinh: ${studentMats}` : `Giáo viên: ${teacherMats}`;
        updatedP = replacePlaceholdersInParagraph(updatedP, map);
      }
    }

    if (updatedP !== p.rawXml) {
      modified = modified.substring(0, p.startIndex) + updatedP + modified.substring(p.endIndex);
    }
  }

  return modified;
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
  const rawLessonTitle = identity.lessonTitle || plan.lesson_title || plan.title || scheduleItem.lesson_title || "";
  const rawSubject = identity.subject || plan.subject || scheduleItem.subject || "";
  const lessonTitle = rawLessonTitle;
  const subject = rawSubject;
  const upperLessonTitle = String(rawLessonTitle || "").toUpperCase();
  const upperSubject = String(rawSubject || "").toUpperCase();
  const grade = identity.grade || plan.grade || scheduleItem.grade || "";
  const duration = identity.totalDurationMinutes || plan.duration_minutes || 35;
  const bookSeries = identity.bookSeriesId || plan.book_series_id || "";
  const lessonPart = identity.lessonPart || plan.lesson_part || scheduleItem.lesson_part || "";

  const reqText = formatRequirementsText(plan.requirements);
  const matText = formatMaterialsText(plan.materials);
  // Default Section IV (Adjustments after lesson) to 2 dotted lines if not provided (95 dots fits 1 line at 14pt without wrapping)
  const dotLine = ".".repeat(95);
  const rawAdj = plan.adjustmentsAfterLesson || `${dotLine}\n${dotLine}`;
  const adjText = rawAdj
    .split("\n")
    .map(l => (/^\.{10,}$/.test(l.trim()) ? dotLine : normalizeLessonContentText(l)))
    .filter(Boolean)
    .join("\n");

  const dict = {
    // Standard tags
    ten_bai: lessonTitle,
    mon: subject,
    lop: String(grade),
    thoi_luong: duration ? `${duration} phút` : "",
    bo_sach: bookSeries,
    phan_bai: lessonPart,
    hoc_ky: options.semester || "1",
    tuan: scheduleItem.week_number ? String(scheduleItem.week_number) : (options.weekNumber ? String(options.weekNumber) : ""),
    ngay_day: scheduleItem.date || options.date || "",
    tiet: scheduleItem.period_number ? String(scheduleItem.period_number) : (options.periodNumber ? String(options.periodNumber) : ""),

    // Square bracket template aliases
    "[Tên bài/chủ đề]": upperLessonTitle,
    "[Tên bài dạy]": upperLessonTitle,
    "[Tên bài học]": upperLessonTitle,
    "[Tên bài]": upperLessonTitle,
    "[Chủ đề]": upperLessonTitle,
    "[Tên chủ đề]": upperLessonTitle,
    "[Tên chủ điểm/chủ đề]": upperLessonTitle,
    "[Tên chủ điểm]": upperLessonTitle,
    "[Tên bài luyện tập]": upperLessonTitle,
    "[Nội dung bài dạy]": upperLessonTitle,
    "[Môn]": upperSubject,
    "[Môn học]": upperSubject,
    "[Lớp]": String(grade),
    "[Khối]": String(grade),
    "[Thời lượng]": duration ? `${duration} phút` : "",
    "[Ngày dạy]": scheduleItem.date || options.date || "",
    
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
const HEADER_OPAQUE_CONTAINER_REGEX = /<(\/?)(mc:AlternateContent|w:drawing|w:pict|w:object|w:txbxContent)(?=[/>\s])((?:\s(?:[^>"'/]|"[^"]*"|'[^']*'|\/(?!>))*)?)(\/?)>/gi;

/**
 * Masks opaque nested-paragraph containers so heading normalization only inspects/edits outer paragraph XML.
 * @param {string} xml
 * @returns {{masked: string, blocks: Array<{token: string, content: string}>}}
 */
function maskHeaderOpaqueBlocks(xml) {
  if (!xml || typeof xml !== "string") {
    return { masked: xml || "", blocks: [] };
  }
  const regex = new RegExp(HEADER_OPAQUE_CONTAINER_REGEX.source, "gi");
  const ranges = [];
  const stack = [];
  let m;
  while ((m = regex.exec(xml)) !== null) {
    const isClosing = m[1] === "/";
    const tagName = m[2].toLowerCase();
    const isSelfClosing = !isClosing && m[4] === "/";
    if (isSelfClosing) continue;
    if (!isClosing) {
      stack.push({ tagName, startIndex: m.index });
    } else if (stack.length > 0) {
      let matchIdx = -1;
      for (let i = stack.length - 1; i >= 0; i--) {
        if (stack[i].tagName === tagName) {
          matchIdx = i;
          break;
        }
      }
      if (matchIdx !== -1) {
        const opened = stack[matchIdx];
        stack.length = matchIdx;
        if (stack.length === 0) {
          ranges.push({ start: opened.startIndex, end: regex.lastIndex });
        }
      }
    }
  }
  if (ranges.length === 0) {
    return { masked: xml, blocks: [] };
  }
  let prefix = "__hdr_opaque_";
  while (xml.includes(prefix)) {
    prefix += "x_";
  }
  const blocks = [];
  let masked = "";
  let cursor = 0;
  for (let i = 0; i < ranges.length; i++) {
    const r = ranges[i];
    masked += xml.slice(cursor, r.start);
    const token = `<${prefix}${i}/>`;
    blocks.push({ token, content: xml.slice(r.start, r.end) });
    masked += token;
    cursor = r.end;
  }
  masked += xml.slice(cursor);
  return { masked, blocks };
}

/**
 * Restores masked opaque containers back to their original XML blocks.
 * @param {string} xml
 * @param {Array<{token: string, content: string}>} blocks
 * @returns {string}
 */
function unmaskHeaderOpaqueBlocks(xml, blocks) {
  if (!xml || !blocks || blocks.length === 0) return xml || "";
  let out = xml;
  for (const b of blocks) {
    out = out.split(b.token).join(b.content);
  }
  return out;
}

/**
 * Inserts a child property element into <w:pPr> inside a <w:p> element, creating <w:pPr> if absent.
 * @param {string} pXml
 * @param {string} childXml
 * @returns {string}
 */
function insertParagraphPropertyChild(pXml, childXml) {
  if (/<w:pPr(?=[/>\s])(?:\s(?:[^>"'/]|"[^"]*"|'[^']*'|\/(?!>))*)?\/>/i.test(pXml)) {
    return pXml.replace(/<w:pPr(?=[/>\s])((?:\s(?:[^>"'/]|"[^"]*"|'[^']*'|\/(?!>))*)?)\/>/i, `<w:pPr$1>${childXml}</w:pPr>`);
  }
  if (/<w:pPr(?=[>\s])(?:\s(?:[^>"'/]|"[^"]*"|'[^']*'|\/(?!>))*)?>/i.test(pXml)) {
    return pXml.replace(/<w:pPr(?=[>\s])(?:\s(?:[^>"'/]|"[^"]*"|'[^']*'|\/(?!>))*)?>/i, m => `${m}${childXml}`);
  }
  return pXml.replace(/^(<w:p(?=[>\s])(?:\s(?:[^>"'/]|"[^"]*"|'[^']*'|\/(?!>))*)?>)/i, `$1<w:pPr>${childXml}</w:pPr>`);
}

/**
 * Normalizes heading paragraphs before Section I to center subject names with tab stops or center alignment.
 * @param {string} documentXml 
 * @returns {string}
 */
function normalizeAndCenterHeadingParagraphs(documentXml) {
  if (!documentXml) return documentXml;
  const reqMatch = documentXml.match(/I\.\s*YÊU\s*CẦU\s*CẦN\s*ĐẠT/i);
  const cutoffIndex = reqMatch ? reqMatch.index : 3000;
  const headerRegion = documentXml.substring(0, cutoffIndex);
  const remainder = documentXml.substring(cutoffIndex);

  const updatedHeader = forEachOuterParagraphSafely(headerRegion, (pXml) => {
    const { masked, blocks } = maskHeaderOpaqueBlocks(pXml);
    let xml = masked;
    const textContent = xml.replace(/<[^>]+>/g, "").trim();

    if (/^(?:Tiết|TIẾT)\s*(?:\d+|\[\.\.\.\])/i.test(textContent)) {
      if (/<w:tabs(?=[/>\s])(?:\s(?:[^>"'/]|"[^"]*"|'[^']*'|\/(?!>))*)?(?:\/>|>[\s\S]*?<\/w:tabs\s*>)/i.test(xml)) {
        xml = xml.replace(/<w:tabs(?=[/>\s])(?:\s(?:[^>"'/]|"[^"]*"|'[^']*'|\/(?!>))*)?(?:\/>|>[\s\S]*?<\/w:tabs\s*>)/i, '<w:tabs><w:tab w:val="center" w:pos="4700"/></w:tabs>');
      } else {
        xml = insertParagraphPropertyChild(xml, '<w:tabs><w:tab w:val="center" w:pos="4700"/></w:tabs>');
      }

      // Ensure uppercase TIẾT and colon : in any "Tiết [x]" or "TIẾT [x]"
      xml = xml.replace(/(<w:t(?:\s[^>]*)?>\s*)(?:Tiết|tiết|TIẾT)\s*(\d+|\[\.\.\.\])[\.:]?(\s*<\/w:t>)/gi, '$1TIẾT $2:$3');
      xml = xml.replace(/(<w:t(?:\s[^>]*)?>\s*)(?:Tiết|tiết|TIẾT)\s*(\d+|\[\.\.\.\])[\.:]?\s{2,}/gi, '$1TIẾT $2:  ');

      // Strip residual dots in subsequent run, e.g. <w:t>.</w:t> or <w:t>.   </w:t>
      xml = xml.replace(/(TIẾT\s*(?:\d+|\[\.\.\.\]):<\/w:t>\s*<\/w:r>(?:\s*<w:r(?:\s[^>]*)?>\s*<w:t(?:\s[^>]*)?><\/w:t>\s*<\/w:r>)*\s*<w:r(?:\s[^>]*)?>\s*<w:t(?:\s[^>]*)?>)\s*[\.:]\s*(<\/w:t>\s*<\/w:r>)/gi, '$1$2');
      xml = xml.replace(/(TIẾT\s*(?:\d+|\[\.\.\.\]):<\/w:t>\s*<\/w:r>(?:\s*<w:r(?:\s[^>]*)?>\s*<w:t(?:\s[^>]*)?><\/w:t>\s*<\/w:r>)*\s*<w:r(?:\s[^>]*)?>\s*<w:t(?:\s[^>]*)?>)\s*[\.:]\s{2,}/gi, '$1  ');
      xml = xml.replace(/(TIẾT\s*(?:\d+|\[\.\.\.\]):)\s*[\.:]+/gi, '$1');

      // Case A: spaces in same <w:t>
      xml = xml.replace(/(<w:t(?:\s[^>]*)?>[\s\S]*?TIẾT\s*(?:\d+|\[\.\.\.\]):)\s{2,}([\s\S]*?<\/w:t>)/gi, (m, prefix, suffix) => {
        return `${prefix}</w:t></w:r><w:r><w:tab/></w:r><w:r><w:t xml:space="preserve">${suffix.trimStart()}`;
      });

      // Case B: spaces in separate run, safe non-crossing regex
      xml = xml.replace(/<w:r(?:\s[^>]*)>(?:(?!<w:r[\s>])[\s\S])*?<w:t(?:\s[^>]*)?>\s{2,}<\/w:t>\s*<\/w:r>/gi, '<w:r><w:tab/></w:r>');

    } else if (/^\s{2,}(?:TOÁN|TIẾNG VIỆT|HĐTCĐ|CÔNG NGHỆ|ĐẠO ĐỨC|TỰ NHIÊN|CHỦ ĐIỂM|CHỦ ĐỀ|BÀI|LUYỆN ĐỌC|LUYỆN TẬP)/i.test(textContent) ||
               /^(?:TOÁN|TIẾNG VIỆT|HĐTCĐ|CÔNG NGHỆ|ĐẠO ĐỨC|TỰ NHIÊN|CHỦ ĐIỂM|CHỦ ĐỀ|BÀI|LUYỆN ĐỌC|LUYỆN TẬP)/i.test(textContent)) {
      if (/<w:jc(?=[/>\s])(?:\s(?:[^>"'/]|"[^"]*"|'[^']*'|\/(?!>))*)?(?:\/>|>[\s\S]*?<\/w:jc\s*>)/i.test(xml)) {
        xml = xml.replace(/<w:jc(?=[/>\s])(?:\s(?:[^>"'/]|"[^"]*"|'[^']*'|\/(?!>))*)?(?:\/>|>[\s\S]*?<\/w:jc\s*>)/i, '<w:jc w:val="center"/>');
      } else {
        xml = insertParagraphPropertyChild(xml, '<w:jc w:val="center"/>');
      }
      xml = xml.replace(/(<w:t(?:\s[^>]*)?>)\s{2,}/gi, '$1');
      xml = xml.replace(/<w:r(?:\s[^>]*)>(?:(?!<w:r[\s>])[\s\S])*?<w:t(?:\s[^>]*)?>\s{2,}<\/w:t>\s*<\/w:r>/gi, '');

      // Clean up duplicate prefix labels if any
      xml = xml.replace(/(LUYỆN\s*ĐỌC\s*[:：]\s*)+LUYỆN\s*ĐỌC\s*[:：]\s*/gi, 'LUYỆN ĐỌC: ');
      xml = xml.replace(/(HĐTCĐ\s*[:：]\s*)+HĐTCĐ\s*[:：]\s*/gi, 'HĐTCĐ: ');
    }
    return unmaskHeaderOpaqueBlocks(xml, blocks);
  });

  return updatedHeader + remainder;
}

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

  // 1. Process explicit tag and bracket placeholder replacements across paragraphs
  const hasPlaceholders = modifiedXml.includes("[") || modifiedXml.includes("{");
  if (hasPlaceholders) {
    modifiedXml = forEachOuterParagraphSafely(modifiedXml, (fullMatch) => {
      let replaced = replacePlaceholdersInParagraph(fullMatch, placeholders);
      replaced = replaceContextualPlaceholdersInParagraph(replaced, scheduleItem, placeholders);
      return replaced;
    });
  }

  // 1.1 Center subject names and set tab stop for period headers
  modifiedXml = normalizeAndCenterHeadingParagraphs(modifiedXml);

  // 2. Mapped metadata paragraph replacement (Requirement 9)
  // Dynamic fallback mapping for lessonTitle if not pre-mapped
  let effectiveLessonTitleMapping = mappings.lessonTitle;
  if (!effectiveLessonTitleMapping) {
    const paras = parseDocumentParagraphs(modifiedXml);
    for (let idx = 0; idx < Math.min(10, paras.length); idx++) {
      const p = paras[idx];
      if (/\[(?:Tên\s*bài(?:\s*(?:dạy|học|\/chủ đề|\/nội dung))?|Chủ đề)\]/i.test(p.text) ||
          /^(?:LUYỆN\s*ĐỌC|LUYỆN\s*TẬP|LUYỆN\s*TỪ\s*VÀ\s*CÂU|VIẾT|NGHE\s*-\s*VIẾT|HĐTCĐ|SINH\s*HOẠT\s*LỚP|BÀI\s*\[\.\.\.\])\s*[:：]/i.test(p.text)) {
        effectiveLessonTitleMapping = { paragraphIndex: idx };
        break;
      }
    }
  }

  // Only edit the specific mapped paragraph, preventing global replacement of words like "Bài:" inside body content
  const metadataMappings = [
    { mapping: effectiveLessonTitleMapping, value: placeholders.ten_bai, patterns: [
      /^(?:Tên\s*bài(?:\s*học|\s*dạy)?|BÀI(?:\s*HỌC|\s*DẠY)?)\s*[:：]\s*/i,
      /^BÀI\s+\d+\s*[:：]\s*/i,
      /^BÀI\s*\[\.\.\.\]\s*[:：]\s*/i,
      /^(?:LUYỆN\s*ĐỌC|LUYỆN\s*TẬP|LUYỆN\s*TỪ\s*VÀ\s*CÂU|VIẾT|NGHE\s*-\s*VIẾT|KỂ\s*CHUYỆN|HĐTCĐ|SINH\s*HOẠT\s*LỚP|SINH\s*HOẠT\s*DƯỚI\s*CỜ)\s*[:：]\s*/i
    ] },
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
  // Check if Section I and Section II have fillable placeholders
  let reqInPlaceHandled = false;
  if (mappings.requirementsSection && mappings.requirementsSection.startParagraphIndex !== undefined) {
    const filledReq = fillRequirementsSectionInPlace(modifiedXml, mappings.requirementsSection, plan);
    if (filledReq) {
      modifiedXml = filledReq;
      reqInPlaceHandled = true;
    }
  }

  let matInPlaceHandled = false;
  if (mappings.materialsSection && mappings.materialsSection.startParagraphIndex !== undefined) {
    const filledMat = fillMaterialsSectionInPlace(modifiedXml, mappings.materialsSection, plan);
    if (filledMat) {
      modifiedXml = filledMat;
      matInPlaceHandled = true;
    }
  }

  const sectionReplacements = [];

  if (!reqInPlaceHandled && mappings.requirementsSection && mappings.requirementsSection.startParagraphIndex !== undefined) {
    const lines = formatRequirementsLines(plan.requirements);
    sectionReplacements.push({
      startParagraphIndex: mappings.requirementsSection.startParagraphIndex,
      endParagraphIndex: mappings.requirementsSection.endParagraphIndex,
      lines,
      name: "requirements"
    });
  }

  if (!matInPlaceHandled && mappings.materialsSection && mappings.materialsSection.startParagraphIndex !== undefined) {
    const lines = formatMaterialsLines(plan.materials);
    const curParas = parseDocumentParagraphs(modifiedXml);
    let startIdx = mappings.materialsSection.startParagraphIndex;
    let endIdx = mappings.materialsSection.endParagraphIndex;
    const matHeadingIdx = curParas.findIndex(p =>
      /^(?:II|2)\s*[\.:]\s*ĐỒ\s*DÙNG/i.test(p.text) ||
      /ĐỒ\s*DÙNG\s*DẠY\s*HỌC|THIẾT\s*BỊ\s*DẠY\s*HỌC/i.test(p.text)
    );
    if (matHeadingIdx !== -1) {
      startIdx = matHeadingIdx;
      const nextHeadingIdx = curParas.findIndex((p, idx) =>
        idx > matHeadingIdx && (
          /^(?:III|3)\s*[\.:]/i.test(p.text) ||
          /HOẠT\s*ĐỘNG\s*DẠY\s*HỌC/i.test(p.text) ||
          !p.directBodyParagraph
        )
      );
      endIdx = (nextHeadingIdx !== -1 && nextHeadingIdx > matHeadingIdx)
        ? nextHeadingIdx - 1
        : (curParas.length - 1);
    }
    sectionReplacements.push({
      startParagraphIndex: startIdx,
      endParagraphIndex: endIdx,
      lines,
      name: "materials"
    });
  }

  // Dynamic resolution for adjustmentsSection in case paragraph indices shifted after table replacement
  let effectiveAdjustmentsMapping = mappings.adjustmentsSection;
  const curParasForAdj = parseDocumentParagraphs(modifiedXml);
  const dynAdjIdx = curParasForAdj.findIndex(p => p.directBodyParagraph && /IV\.\s*ĐIỀU\s*CHỈNH\s*SAU\s*BÀI\s*DẠY/i.test(p.text));
  if (dynAdjIdx !== -1) {
    let dynEndIdx = dynAdjIdx;
    for (let i = dynAdjIdx + 1; i < curParasForAdj.length; i++) {
      if (!curParasForAdj[i].directBodyParagraph) break;
      if (/^[I|V|X]+\.\s*[A-ZÀ-Ỹ]/i.test(curParasForAdj[i].text)) break;
      dynEndIdx = i;
    }
    effectiveAdjustmentsMapping = {
      startParagraphIndex: dynAdjIdx,
      endParagraphIndex: dynEndIdx
    };
  }

  if (effectiveAdjustmentsMapping && effectiveAdjustmentsMapping.startParagraphIndex !== undefined) {
    const dotLine = ".".repeat(95);
    const adj = plan.adjustmentsAfterLesson ? normalizeLessonContentText(String(plan.adjustmentsAfterLesson)) : "";
    const rawLines = adj ? adj.split("\n").filter(Boolean) : [dotLine, dotLine];
    const lines = rawLines.map(l => /^\.{10,}$/.test(l.trim()) ? dotLine : l);
    sectionReplacements.push({
      startParagraphIndex: effectiveAdjustmentsMapping.startParagraphIndex,
      endParagraphIndex: effectiveAdjustmentsMapping.endParagraphIndex,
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
  hwText = normalizeLessonContentText(hwText);

  if (hwText) {
    if (mappings.homeworkSection && mappings.homeworkSection.startParagraphIndex !== undefined) {
      sectionReplacements.push({
        startParagraphIndex: mappings.homeworkSection.startParagraphIndex,
        endParagraphIndex: mappings.homeworkSection.endParagraphIndex,
        lines: hwText.split("\n").filter(Boolean),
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
    let protoRPr = '<w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="28"/><w:szCs w:val="28"/></w:rPr>';
    if (region.prototypeP) {
      const pInner = region.prototypeP.innerXml;
      const pPrM = pInner.match(/<w:pPr(?:\s[^>]*)?>[\s\S]*?<\/w:pPr>/i);
      if (pPrM) protoPPr = normalizeParagraphAlignmentLeftXml(pPrM[0]);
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
        if (pPrM) protoPPr = normalizeParagraphAlignmentLeftXml(pPrM[0]);
        const rPrM = pInner.match(/<w:rPr(?:\s[^>]*)?>[\s\S]*?<\/w:rPr>/i);
        if (rPrM) protoRPr = rPrM[0];

        const hwLines = hwText.split("\n").filter(Boolean);
        const hwXml = hwLines.map((line, idx) => idx === 0
          ? `<w:p>${protoPPr}<w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">Bài tập về nhà: </w:t></w:r><w:r>${protoRPr}<w:t xml:space="preserve">${escapeXml(line)}</w:t></w:r></w:p>`
          : `<w:p>${protoPPr}<w:r>${protoRPr}<w:t xml:space="preserve">${escapeXml(line)}</w:t></w:r></w:p>`
        ).join("");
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

  // 5. Clean residual duration/minutes notations throughout all text runs
  modifiedXml = modifiedXml.replace(/<w:t(\b[^>]*)>([\s\S]*?)<\/w:t>/gi, (match, attrs, text) => {
    const cleaned = text
      .replace(/\s*\(\s*(?:khoảng\s*)?\d+(?:[–\-]\d+)?\s*phút\s*\)/gi, "")
      .replace(/\s*-\s*\d+\s*phút/gi, "")
      .replace(/Thời\s*lượng\s*:\s*\d+\s*phút/gi, "");
    if (cleaned !== text) {
      return `<w:t${attrs}>${cleaned}</w:t>`;
    }
    return match;
  });

  // 5.5 Normalize soft breaks, alignment, whitespace, and math operator spacing across all paragraphs
  modifiedXml = normalizeParagraphsInXml(modifiedXml);

  // 6. Standardize all font sizes across document to 14pt (w:val="28" in half-points)
  modifiedXml = standardizeRuns14ptInXml(modifiedXml);

  // 7. Clamp any long dotted lines to exactly 95 dots to prevent wrapping onto line 2
  const maxDotLine = ".".repeat(95);
  modifiedXml = modifiedXml.replace(/(<w:t(?:\s[^>]*)?>)\s*\.{96,}\s*(<\/w:t>)/gi, `$1${maxDotLine}$2`);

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

