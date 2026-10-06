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

  return {
    schemaVersion: "teaching-profile-v2",
    profileId,
    school: data.school || "",
    teacher: data.teacher || "",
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
  const v2 = createTeachingProfileV2({
    profileId: v1Profile.id || v1Profile.profileId,
    school: v1Profile.school || "",
    teacher: v1Profile.teacher || "",
    grade: v1Profile.grade ? parseInt(v1Profile.grade, 10) : null,
    className: v1Profile.className || v1Profile.class || "",
    schoolYear: v1Profile.schoolYear || "2026-2027",
    province: v1Profile.province || "",
    locality: v1Profile.locality || v1Profile.province || "",
    defaultDuration: v1Profile.duration || 35,
    subjectBooks: v1Profile.subjectBooks || {},
    templatePolicy: v1Profile.templatePolicy || "default",
    revision: (v1Profile.revision || 0) + 1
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
