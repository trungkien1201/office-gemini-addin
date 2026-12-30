"use strict";

const crypto = require("crypto");
const { resolveLessonType } = require("./lessonTypeResolver");
const { detectSpecialistMarker } = require("./scheduleRowNormalizer");

/**
 * Normalizes subject names into canonical form and extracts tags.
 * Preserves originalSubject for auditing and debugging.
 */
function normalizeSubjectV2(rawSubject) {
  if (!rawSubject || typeof rawSubject !== "string") {
    return { canonicalSubject: "", originalSubject: "", tags: [] };
  }
  const originalSubject = rawSubject.trim();
  const tags = [];

  // Check tags
  if (/\b(?:tc|tăng\s*cường)\b/i.test(originalSubject) || /\(tc[^\)]*\)/i.test(originalSubject) || /-tc\b/i.test(originalSubject)) {
    tags.push("TC");
  }
  if (/\bai\b/i.test(originalSubject) || /\b(?:tc-ai)\b/i.test(originalSubject) || /\(tc-ai\)/i.test(originalSubject)) {
    if (!tags.includes("AI")) tags.push("AI");
  }
  if (originalSubject.includes("*")) {
    tags.push("*");
  }

  // Remove tag markers for canonical subject matching
  let cleanSubj = originalSubject
    .replace(/\s*\(tc[^\)]*\)/gi, "")
    .replace(/\s*-tc\b/gi, "")
    .replace(/\s*\*/g, "")
    .trim();

  // Canonical mappings
  const lower = cleanSubj.toLowerCase();
  let canonicalSubject = cleanSubj;

  if (lower === "tiếng việt" || lower === "t.việt" || lower === "tv") {
    canonicalSubject = "Tiếng Việt";
  } else if (lower === "toán") {
    canonicalSubject = "Toán";
  } else if (lower === "tnxh" || lower === "tự nhiên và xã hội") {
    canonicalSubject = "TNXH";
  } else if (lower === "hđtn" || lower === "hoạt động trải nghiệm") {
    canonicalSubject = "HĐTN";
  } else if (lower === "gdtc" || lower === "giáo dục thể chất") {
    canonicalSubject = "GDTC";
  } else if (lower === "tiếng anh" || lower === "tieng anh" || lower === "ta") {
    canonicalSubject = "Tiếng Anh";
  } else if (lower === "tin học" || lower === "tin hoc") {
    canonicalSubject = "Tin học";
  } else if (lower === "mĩ thuật" || lower === "mỹ thuật") {
    canonicalSubject = "Mĩ thuật";
  } else if (lower === "âm nhạc" || lower === "am nhac") {
    canonicalSubject = "Âm nhạc";
  } else if (lower === "công nghệ" || lower === "cong nghe") {
    canonicalSubject = "Công nghệ";
  } else if (lower === "đạo đức" || lower === "dao duc") {
    canonicalSubject = "Đạo đức";
  } else if (lower === "thư viện" || lower === "thu vien") {
    canonicalSubject = "Thư viện";
  }

  return {
    canonicalSubject,
    originalSubject,
    tags
  };
}

/**
 * Extracts lesson number, lesson part (T1..T4), and clean title from raw title string.
 * Handles both trailing periods like "(T1)" and inline periods like "Bài 1: (T3):Nghe-viết: ...".
 */
function extractLessonNumberAndPart(rawTitle) {
  if (!rawTitle || typeof rawTitle !== "string") {
    return { lessonNumber: null, lessonPart: null, normalizedTitle: "" };
  }
  let str = rawTitle.trim();
  let lessonNumber = null;
  let lessonPart = null;

  // 1. Extract lesson number: "Bài 1:", "Bài 02 -", "Bài1:"
  const numMatch = str.match(/^bài\s*(\d+)[\s:\-.]*/i);
  if (numMatch) {
    lessonNumber = parseInt(numMatch[1], 10);
    str = str.slice(numMatch[0].length).trim();
  }

  // 2. Extract lesson part anywhere in the string:
  // e.g. "(T1)", "(T2)", "(T3):", "(T4):", "Tiết 1", etc.
  const partMatch = str.match(/(?:[\(\[\{]\s*(?:tiết|tiet|t)?\s*(\d+)\s*[\)\]\}]|(?:\b(?:tiết|tiet|t)\s*(\d+)\b))/i);
  if (partMatch) {
    const pNum = partMatch[1] || partMatch[2];
    lessonPart = "T" + parseInt(pNum, 10);
    // Remove the part tag from title
    str = (str.slice(0, partMatch.index) + " " + str.slice(partMatch.index + partMatch[0].length))
      .replace(/^[\s:\-–—]+/, "")
      .replace(/[\s:\-–—]+$/, "")
      .replace(/\s+/g, " ")
      .trim();
  }

  // 3. Clean remaining punctuation at boundaries
  str = str.replace(/^[:\-–—\.]+\s*/, "").replace(/\s*[:\-–—\.]+$/, "").trim();

  return {
    lessonNumber,
    lessonPart,
    normalizedTitle: str || rawTitle.trim()
  };
}

/**
 * Parses raw adjustments for GDĐP (local education) and STEM integrations.
 */
function parseAdjustmentsV2(rawAdjustment = "") {
  if (!rawAdjustment || typeof rawAdjustment !== "string") {
    return {
      type: null,
      topic: "",
      integrationPart: null,
      province: null,
      sourceRequired: false,
      details: null
    };
  }

  const trimmed = rawAdjustment.trim();

  // 1. Local Education (GDĐP)
  const gddpMatch = trimmed.match(/(?:tích\s*hợp\s*)?gdđp\s*[:\-–—]?\s*(.*)/i);
  if (gddpMatch) {
    const topic = gddpMatch[1].trim();
    const provinceMatch = topic.match(/(?:tỉnh|thành\s*phố)\s+([A-ZÀ-Ỹa-zà-ỹ\s]+?)(?:$|[\,\.\;])/i);
    return {
      type: "local_education",
      topic,
      integrationPart: null,
      province: provinceMatch ? provinceMatch[1].trim() : "Bắc Ninh",
      sourceRequired: true,
      details: { raw: trimmed }
    };
  }

  // 2. STEM Integration
  const stemMatch = trimmed.match(/(?:bài\s*học\s*)?stem(?:\s*[\(\[\{]\s*(?:tiết|tiet|t)?\s*(\d+)\s*[\)\]\}])?/i);
  if (stemMatch) {
    const partNum = stemMatch[1];
    return {
      type: "stem",
      topic: trimmed,
      integrationPart: partNum ? "T" + parseInt(partNum, 10) : "T1",
      province: null,
      sourceRequired: true,
      details: { raw: trimmed }
    };
  }

  return {
    type: "other",
    topic: trimmed,
    integrationPart: null,
    province: null,
    sourceRequired: false,
    details: { raw: trimmed }
  };
}

/**
 * Checks whether candidate subject matches a specialist subject or its known aliases.
 */
function matchesSpecialistSubject(candidateSubject, targetSubject) {
  if (!candidateSubject || !targetSubject) return false;
  const c = String(candidateSubject).trim().toLowerCase();
  const t = String(targetSubject).trim().toLowerCase();
  if (c === t) return true;
  if ((c.includes("thư viện") || c.includes("thu vien")) && (t.includes("thư viện") || t.includes("thu vien"))) return true;
  if ((c.includes("tiếng anh") || c.includes("tieng anh") || c === "anh") && (t.includes("tiếng anh") || t.includes("tieng anh") || t === "anh")) return true;
  if ((c.includes("tin học") || c === "tin") && (t.includes("tin học") || t === "tin")) return true;
  if ((c.includes("âm nhạc") || c === "nhạc") && (t.includes("âm nhạc") || t === "nhạc")) return true;
  if ((c.includes("mĩ thuật") || c.includes("mỹ thuật")) && (t.includes("mĩ thuật") || t.includes("mỹ thuật"))) return true;
  if ((c.includes("thể dục") || c.includes("gdtc") || c.includes("thể chất")) && (t.includes("thể dục") || t.includes("gdtc") || t.includes("thể chất"))) return true;
  return false;
}

/**
 * Factory creating ScheduleItemV2 with complete preservation of raw data.
 */
function createScheduleItemV2({
  id = null,
  rawCells = [],
  sourceTable = 0,
  sourceRow = 0,
  teachingDate = "",
  dayOfWeek = "",
  schedulePeriod = 1,
  rawSubject = "",
  rawTitle = "",
  rawAdjustment = "",
  profile = null,
  tableIndex = 0,
  rowIndex = 0
} = {}) {
  const itemId = id || crypto.randomUUID();
  const sRow = sourceRow || rowIndex;
  const sTable = sourceTable || tableIndex;

  // 1. Subject normalization
  const { canonicalSubject, originalSubject, tags } = normalizeSubjectV2(rawSubject);

  // 2. Title & Lesson part extraction
  const { lessonNumber, lessonPart, normalizedTitle } = extractLessonNumberAndPart(rawTitle);

  // 3. Adjustment parsing
  const parsedAdjustments = parseAdjustmentsV2(rawAdjustment);

  // 4. Specialist determination:
  // Marker GVBM takes precedence, followed by profile.specialistTeachers and profile.subjectOwnership
  const isSpecialistMarker = detectSpecialistMarker(rawTitle) || detectSpecialistMarker(rawAdjustment) || detectSpecialistMarker(rawSubject) || /gvbm\s*dạy/i.test(rawTitle);
  let isSpecialist = Boolean(isSpecialistMarker);

  let specialistReasonCode = "";
  let specialistReasonMessage = "";

  const specTeachers = (profile && profile.specialistTeachers) || {};
  const specKeys = Object.keys(specTeachers);
  const matchedSpecKey = specKeys.find(k =>
    matchesSpecialistSubject(k, canonicalSubject) ||
    matchesSpecialistSubject(k, originalSubject) ||
    matchesSpecialistSubject(k, rawSubject)
  );

  if (isSpecialistMarker) {
    specialistReasonCode = "SPECIALIST_MARKER";
    specialistReasonMessage = "Dòng ghi nhận giáo viên bộ môn phụ trách (GVBM dạy / soạn giảng)";
  } else if (matchedSpecKey) {
    isSpecialist = true;
    specialistReasonCode = "PROFILE_SPECIALIST_TEACHER_LIST";
    specialistReasonMessage = `Môn ${canonicalSubject || matchedSpecKey} thuộc danh sách phân công GVBM (${specTeachers[matchedSpecKey] || "GVBM"})`;
  } else if (profile && profile.subjectOwnership && (
    profile.subjectOwnership[canonicalSubject] === "specialist" ||
    profile.subjectOwnership[originalSubject] === "specialist" ||
    profile.subjectOwnership[rawSubject] === "specialist"
  )) {
    isSpecialist = true;
    specialistReasonCode = "PROFILE_SPECIALIST_OWNERSHIP";
    specialistReasonMessage = `Môn ${canonicalSubject} thuộc phân công giáo viên bộ môn theo hồ sơ dạy học`;
  }

  // 5. Lesson Type Classification
  const classification = resolveLessonType({
    canonicalSubject,
    originalSubject,
    lessonTitle: normalizedTitle,
    originalLessonTitle: rawTitle,
    lessonPart,
    tags,
    rawAdjustment,
    isSpecialist
  });

  // 6. Generation & Source Policies
  let generationPolicy = "GENERATE";
  let sourcePolicy = "textbook";

  const issues = [];
  let requiresInput = false;

  if (isSpecialist) {
    generationPolicy = "SKIP_SPECIALIST";
    sourcePolicy = "none";
  } else {
    if (tags.includes("TC")) {
      sourcePolicy = "reinforcement";
    } else if (canonicalSubject === "HĐTN") {
      sourcePolicy = "school_rule";
    } else if (canonicalSubject === "Thư viện") {
      sourcePolicy = "library_policy";
      if (!profile || !profile.libraryPolicy) {
        requiresInput = true;
        issues.push({
          code: "LIBRARY_POLICY_MISSING",
          message: "Chưa cấu hình quy ước cho tiết thư viện (chuẩn bị hay hoạt động đọc sách)."
        });
      }
    } else if (parsedAdjustments.type === "local_education") {
      sourcePolicy = "local_resource";
    } else if (parsedAdjustments.type === "stem") {
      sourcePolicy = "stem_resource";
    }

    // AI tag clarification check (Section 23)
    if (tags.includes("AI")) {
      if (!profile || !profile.specialLessonRules || !profile.specialLessonRules.aiTagPolicy) {
        issues.push({
          code: "AI_TAG_UNRESOLVED",
          message: "Nhãn 'AI' trong tiết tăng cường chưa được định nghĩa trong hồ sơ dạy học."
        });
      }
    }
  }

  return {
    id: itemId,
    rawCells: Array.isArray(rawCells) ? [...rawCells] : [],
    sourceTable: sTable,
    sourceRow: sRow,
    teachingDate,
    dayOfWeek,
    schedulePeriod: typeof schedulePeriod === "number" ? schedulePeriod : parseInt(schedulePeriod, 10) || 1,
    originalSubject,
    canonicalSubject,
    originalLessonTitle: rawTitle.trim(),
    normalizedLessonTitle: normalizedTitle,
    lessonNumber,
    lessonPart,
    lessonType: classification.lessonType,
    componentType: classification.componentType,
    tags,
    rawAdjustments: rawAdjustment ? rawAdjustment.trim() : "",
    parsedAdjustments,
    generationPolicy,
    sourcePolicy,
    parseConfidence: 0.95,
    parseReason: "Tự động trích xuất từ bảng DOCX qua OOXML cell mapping",
    classificationConfidence: classification.confidence,
    classificationReason: classification.reason,
    isSpecialist,
    specialistReason: isSpecialist ? { code: specialistReasonCode, message: specialistReasonMessage } : null,
    requiresInput,
    issues
  };
}

module.exports = {
  normalizeSubjectV2,
  extractLessonNumberAndPart,
  parseAdjustmentsV2,
  matchesSpecialistSubject,
  createScheduleItemV2
};
