"use strict";

const crypto = require("crypto");

const DEFAULT_HOMEROOM_SUBJECTS = [
  "Tiếng Việt",
  "Toán",
  "Tự nhiên và Xã hội",
  "TNXH",
  "Đạo đức",
  "Công nghệ",
  "Hoạt động trải nghiệm",
  "HĐTN",
  "Thư viện"
];

const DEFAULT_SPECIALIST_SUBJECTS = [
  "Tiếng Anh",
  "Tin học",
  "Mĩ thuật",
  "Âm nhạc",
  "Giáo dục thể chất",
  "GDTC"
];

/**
 * Creates a standard TeachingProfileV2 object.
 * Strictly preserves versioning and explicit configuration.
 * Grade and textbook series MUST NOT be guessed.
 */
function createTeachingProfileV2(data = {}) {
  const now = new Date().toISOString();
  const profileId = data.profileId || data.id || crypto.randomUUID();

  const subjectOwnership = Object.assign({}, data.subjectOwnership || {});
  // Seed default ownership if not specified
  if (Object.keys(subjectOwnership).length === 0) {
    DEFAULT_HOMEROOM_SUBJECTS.forEach(s => { subjectOwnership[s] = "homeroom"; });
    DEFAULT_SPECIALIST_SUBJECTS.forEach(s => { subjectOwnership[s] = "specialist"; });
  }

  const durationByType = Object.assign({
    reading: 35,
    reading_practice: 35,
    spelling_listen_write: 35,
    vocabulary_grammar: 35,
    writing: 35,
    speaking_listening: 35,
    storytelling: 35,
    concept: 35,
    practice: 35,
    review: 35,
    reinforcement: 35,
    discovery: 35,
    integrated_stem: 35,
    moral_discovery: 35,
    moral_practice: 35,
    technology_discovery: 35,
    technology_practice: 35,
    flag_ceremony: 35,
    thematic_activity: 35,
    class_meeting: 35,
    library_activity: 35,
    library_preparation: 35,
    default: 35
  }, data.durationByType || {});

  const schoolVal = data.school || data.schoolName || data.school_name || "";
  const teacherVal = data.teacher || data.teacherName || data.teacher_name || "";

  const specialistTeachers = (data.specialistTeachers !== undefined && data.specialistTeachers !== null)
    ? Object.assign({}, data.specialistTeachers)
    : (data.specialist_teachers ? Object.assign({}, data.specialist_teachers) : {});

  for (const s of Object.keys(specialistTeachers)) {
    subjectOwnership[s] = "specialist";
  }

  return {
    schemaVersion: "teaching-profile-v2",
    profileId,
    school: schoolVal,
    schoolName: schoolVal,
    teacher: teacherVal,
    teacherName: teacherVal,
    specialistTeachers,
    grade: typeof data.grade === "number" ? data.grade : (data.grade ? parseInt(data.grade, 10) : null),
    className: data.className || "",
    schoolYear: data.schoolYear || "2026-2027",
    province: data.province || data.locality || "",
    locality: data.locality || data.province || "",
    defaultDuration: typeof data.defaultDuration === "number" ? data.defaultDuration : 35,
    durationByType,
    subjectOwnership,
    subjectBooks: Object.assign({}, data.subjectBooks || {}),
    textbookVolume: data.textbookVolume || 1,
    templatePolicy: data.templatePolicy || "default",
    subjectTemplatePolicy: Object.assign({}, data.subjectTemplatePolicy || {}),
    specialLessonRules: Object.assign({
      reinforcementPolicy: "follow_weekly_anchor",
      aiTagPolicy: null, // "none" | "clarify" | "enrichment"
      libraryPolicy: null // "library_preparation" | "reading_activity"
    }, data.specialLessonRules || {}),
    approvedResources: Array.isArray(data.approvedResources) ? [...data.approvedResources] : [],
    localEducationResources: Array.isArray(data.localEducationResources) ? [...data.localEducationResources] : [],
    stemResources: Array.isArray(data.stemResources) ? [...data.stemResources] : [],
    libraryPolicy: data.libraryPolicy || (data.specialLessonRules && data.specialLessonRules.libraryPolicy) || null,
    reinforcementPolicy: data.reinforcementPolicy || "follow_weekly_anchor",
    specialistSubjects: Array.isArray(data.specialistSubjects) ? [...data.specialistSubjects] : [...DEFAULT_SPECIALIST_SUBJECTS],
    revision: typeof data.revision === "number" ? data.revision : 1,
    createdAt: data.createdAt || now,
    updatedAt: now
  };
}

/**
 * Validates a profile against strict V2 requirements.
 * Note: Never infers grade from lesson names or assumptions.
 */
function validateTeachingProfileV2(profile) {
  const blockingIssues = [];
  const warnings = [];

  if (!profile || typeof profile !== "object") {
    return {
      ready: false,
      blockingIssues: [{ code: "PROFILE_NULL", message: "Hồ sơ giáo viên không hợp lệ hoặc bị trống." }],
      warnings: []
    };
  }

  // 1. Grade check
  if (!profile.grade || typeof profile.grade !== "number" || profile.grade < 1 || profile.grade > 5) {
    blockingIssues.push({
      code: "GRADE_NOT_CONFIGURED",
      field: "grade",
      message: "Hồ sơ chưa có thông tin khối lớp (1-5). Vui lòng cấu hình trước khi soạn."
    });
  }

  // 2. Class check
  if (!profile.className || typeof profile.className !== "string" || !profile.className.trim()) {
    warnings.push({
      code: "CLASS_NAME_EMPTY",
      field: "className",
      message: "Tên lớp học đang để trống."
    });
  }

  // 3. Subject books check for homeroom subjects
  const books = profile.subjectBooks || {};
  const ownership = profile.subjectOwnership || {};
  const activeHomeroomSubjects = Object.keys(ownership).filter(s => ownership[s] === "homeroom");

  const coreSubjectsNeedingBooks = ["Tiếng Việt", "Toán"];
  coreSubjectsNeedingBooks.forEach(subj => {
    if (activeHomeroomSubjects.includes(subj) && (!books[subj] || !books[subj].series)) {
      blockingIssues.push({
        code: "BOOK_SERIES_MISSING",
        subject: subj,
        message: `Chưa chọn bộ SGK cho môn ${subj}.`
      });
    }
  });

  return {
    ready: blockingIssues.length === 0,
    blockingIssues,
    warnings
  };
}

/**
 * Migrates a V1 profile (or partial config) to V2 format.
 */
function migrateTeachingProfileV1ToV2(v1Profile = {}) {
  const safeV1 = (v1Profile && typeof v1Profile === "object") ? v1Profile : {};

  // Read grade from grade ?? defaultGrade ?? default_grade (valid integer or null)
  const rawGrade = safeV1.grade !== undefined && safeV1.grade !== null && safeV1.grade !== ""
    ? safeV1.grade
    : (safeV1.defaultGrade !== undefined && safeV1.defaultGrade !== null && safeV1.defaultGrade !== ""
        ? safeV1.defaultGrade
        : safeV1.default_grade);

  let parsedGrade = null;
  if (rawGrade !== undefined && rawGrade !== null && rawGrade !== "") {
    const n = parseInt(rawGrade, 10);
    if (Number.isInteger(n) && n >= 1 && n <= 12) {
      parsedGrade = n;
    }
  }

  // Build subjectBooks from defaultBookSeriesId + subjectOverrides when missing/incomplete
  const DEFAULT_BOOK_SUBJECTS = [
    "Tiếng Việt",
    "Toán",
    "Tự nhiên và Xã hội",
    "TNXH",
    "Đạo đức",
    "Công nghệ",
    "Hoạt động trải nghiệm",
    "HĐTN"
  ];

  const defaultVolume = Number(safeV1.textbookVolume) || 1;
  const subjectBooks = {};

  // 1. Seed from defaultBookSeriesId / default_book_series_id
  const defaultSeriesRaw = safeV1.defaultBookSeriesId || safeV1.default_book_series_id || "";
  if (typeof defaultSeriesRaw === "string" && defaultSeriesRaw.trim()) {
    const defaultSeries = defaultSeriesRaw.trim();
    for (const subj of DEFAULT_BOOK_SUBJECTS) {
      subjectBooks[subj] = { series: defaultSeries, volume: defaultVolume };
    }
  }

  // 2. Apply subjectOverrides / subject_overrides (supports string slug or { series, volume })
  const rawOverrides = safeV1.subjectOverrides || safeV1.subject_overrides;
  if (rawOverrides && typeof rawOverrides === "object") {
    for (const [subjKey, rawVal] of Object.entries(rawOverrides)) {
      if (!rawVal) continue;
      let entry = null;
      if (typeof rawVal === "string" && rawVal.trim()) {
        entry = { series: rawVal.trim(), volume: defaultVolume };
      } else if (typeof rawVal === "object" && rawVal.series && String(rawVal.series).trim()) {
        entry = {
          series: String(rawVal.series).trim(),
          volume: Number(rawVal.volume) || defaultVolume
        };
      }
      if (entry) {
        subjectBooks[subjKey] = entry;
        if (subjKey === "Tự nhiên và Xã hội" && !rawOverrides["TNXH"]) {
          subjectBooks["TNXH"] = { ...entry };
        } else if (subjKey === "TNXH" && !rawOverrides["Tự nhiên và Xã hội"]) {
          subjectBooks["Tự nhiên và Xã hội"] = { ...entry };
        } else if (subjKey === "Hoạt động trải nghiệm" && !rawOverrides["HĐTN"]) {
          subjectBooks["HĐTN"] = { ...entry };
        } else if (subjKey === "HĐTN" && !rawOverrides["Hoạt động trải nghiệm"]) {
          subjectBooks["Hoạt động trải nghiệm"] = { ...entry };
        }
      }
    }
  }

  // 3. Preserve explicit subjectBooks from v1Profile if provided
  if (safeV1.subjectBooks && typeof safeV1.subjectBooks === "object") {
    for (const [subjKey, rawVal] of Object.entries(safeV1.subjectBooks)) {
      if (!rawVal) continue;
      if (typeof rawVal === "string" && rawVal.trim()) {
        subjectBooks[subjKey] = { series: rawVal.trim(), volume: defaultVolume };
      } else if (typeof rawVal === "object" && rawVal.series && String(rawVal.series).trim()) {
        subjectBooks[subjKey] = {
          ...rawVal,
          series: String(rawVal.series).trim(),
          volume: Number(rawVal.volume) || defaultVolume
        };
      }
    }
  }

  const v2 = createTeachingProfileV2({
    profileId: safeV1.id || safeV1.profileId,
    school: safeV1.school || safeV1.schoolName || safeV1.school_name || "",
    schoolName: safeV1.school || safeV1.schoolName || safeV1.school_name || "",
    teacher: safeV1.teacher || safeV1.teacherName || safeV1.teacher_name || "",
    teacherName: safeV1.teacher || safeV1.teacherName || safeV1.teacher_name || "",
    grade: parsedGrade,
    className: safeV1.className || safeV1.class || "",
    schoolYear: safeV1.schoolYear || "2026-2027",
    province: safeV1.province || "",
    locality: safeV1.locality || safeV1.province || "",
    defaultDuration: safeV1.defaultDuration || safeV1.duration || 35,
    subjectBooks,
    templatePolicy: safeV1.templatePolicy || "default",
    revision: (safeV1.revision || 0) + 1
  });
  return v2;
}

module.exports = {
  DEFAULT_HOMEROOM_SUBJECTS,
  DEFAULT_SPECIALIST_SUBJECTS,
  createTeachingProfileV2,
  validateTeachingProfileV2,
  migrateTeachingProfileV1ToV2
};
