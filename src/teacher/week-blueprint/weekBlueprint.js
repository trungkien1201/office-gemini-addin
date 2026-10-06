"use strict";

const crypto = require("crypto");
const { buildLessonGroups } = require("./lessonFamily");

/**
 * Creates the high-level WeekBlueprint coordinating the entire week's pedagogy.
 */
function createWeekBlueprint({
  weekId = null,
  weekNumber = 1,
  dateRange = {},
  profile = null,
  scheduleRevision = 1,
  items = []
} = {}) {
  const id = weekId || crypto.randomUUID();

  // 1. Group lessons and construct dependencies
  const { lessonGroups, dependencyGraph } = buildLessonGroups(items);

  // 2. Identify excluded specialist items
  const excludedItems = items
    .filter(i => i.generationPolicy === "SKIP_SPECIALIST" || i.isSpecialist)
    .map(i => ({
      id: i.id,
      dayOfWeek: i.dayOfWeek,
      teachingDate: i.teachingDate,
      schedulePeriod: i.schedulePeriod,
      canonicalSubject: i.canonicalSubject,
      originalSubject: i.originalSubject,
      reasonCode: (i.specialistReason && i.specialistReason.code) || "SPECIALIST_TEACHER",
      reasonMessage: (i.specialistReason && i.specialistReason.message) || "Tiết do giáo viên bộ môn phụ trách"
    }));

  // 3. Identify unresolved items requiring user inputs
  const unresolvedItems = items
    .filter(i => i.requiresInput || (i.issues && i.issues.length > 0))
    .map(i => ({
      id: i.id,
      canonicalSubject: i.canonicalSubject,
      lessonTitle: i.normalizedLessonTitle,
      issues: i.issues
    }));

  // 4. Collect integration requirements across the week
  const integrationRequirements = [];
  for (const item of items) {
    if (item.parsedAdjustments && item.parsedAdjustments.type) {
      integrationRequirements.push({
        itemId: item.id,
        dayOfWeek: item.dayOfWeek,
        teachingDate: item.teachingDate,
        schedulePeriod: item.schedulePeriod,
        subject: item.canonicalSubject,
        lessonTitle: item.normalizedLessonTitle,
        lessonPart: item.lessonPart,
        type: item.parsedAdjustments.type,
        topic: item.parsedAdjustments.topic,
        province: item.parsedAdjustments.province,
        integrationPart: item.parsedAdjustments.integrationPart
      });
    }
  }

  // 5. Compute required resources
  const requiredResources = {
    textbooks: [],
    localResources: [],
    stemResources: [],
    libraryPolicies: []
  };

  const processedSubjects = new Set();
  for (const item of items) {
    if (item.generationPolicy === "SKIP_SPECIALIST" || item.isSpecialist) continue;
    const subj = item.canonicalSubject;
    if (item.sourcePolicy === "textbook" && !processedSubjects.has(subj)) {
      processedSubjects.add(subj);
      const bookCfg = (profile && profile.subjectBooks && profile.subjectBooks[subj]) || {};
      requiredResources.textbooks.push({
        subject: subj,
        series: bookCfg.series || null,
        volume: bookCfg.volume || 1,
        grade: profile ? profile.grade : null
      });
    }
  }

  integrationRequirements.forEach(intReq => {
    if (intReq.type === "local_education") {
      requiredResources.localResources.push({
        topic: intReq.topic,
        province: intReq.province
      });
    } else if (intReq.type === "stem") {
      requiredResources.stemResources.push({
        topic: intReq.topic,
        integrationPart: intReq.integrationPart
      });
    }
  });

  // 5. Construct knowledge map overview by subject
  const knowledgeMap = {};
  for (const grp of lessonGroups) {
    if (!knowledgeMap[grp.subject]) {
      knowledgeMap[grp.subject] = {
        subject: grp.subject,
        totalPeriods: 0,
        groups: []
      };
    }
    knowledgeMap[grp.subject].totalPeriods += grp.items.length;
    knowledgeMap[grp.subject].groups.push(grp.groupKey);
  }

  return {
    schemaVersion: "week-blueprint-v2",
    weekId: id,
    weekNumber,
    dateRange: {
      startDate: dateRange.startDate || "",
      endDate: dateRange.endDate || "",
      headingYear: dateRange.headingYear || (dateRange.startDate ? parseInt(dateRange.startDate.slice(0, 4), 10) : 2026)
    },
    profileSnapshot: profile ? {
      profileId: profile.profileId,
      grade: profile.grade,
      className: profile.className,
      school: profile.school,
      teacher: profile.teacher,
      province: profile.province,
      revision: profile.revision
    } : null,
    scheduleRevision,
    lessonGroups,
    dependencyGraph,
    knowledgeMap,
    excludedItems,
    unresolvedItems,
    requiredResources,
    integrationRequirements,
    createdAt: new Date().toISOString()
  };
}

/**
 * Creates multi-session blueprint ensuring distinct objectives, sections,
 * and continuity between sessions (e.g. T1 vs T2 vs T3).
 */
function createMultiSessionBlueprint({ lessonGroup = {}, sessionIndex = 1, totalSessions = 1, currentItem = {} } = {}) {
  const part = currentItem.lessonPart || `T${sessionIndex}`;
  const subject = lessonGroup.subject || currentItem.canonicalSubject;
  const isLastSession = sessionIndex === totalSessions;

  return {
    groupKey: lessonGroup.groupKey || "",
    lessonNumber: lessonGroup.lessonNumber || currentItem.lessonNumber,
    lessonPart: part,
    sessionIndex,
    totalSessions,
    continuityDirective: sessionIndex > 1 ? `Kế thừa tiến trình và kiến thức từ phần T${sessionIndex - 1}` : "Khởi động tiếp cận bài học mới",
    contentNotToRepeat: sessionIndex > 1 ? [
      `Không đọc lại toàn bộ bài đọc từ đầu nếu đã hoàn thành ở phần T${sessionIndex - 1}`,
      `Không lặp lại các bài tập đã giao ở tiết trước`
    ] : [],
    expectedFocus: currentItem.lessonType || "concept",
    homeworkRelationship: isLastSession ? "Dặn dò ôn tập toàn bài và củng cố" : "Dặn dò chuẩn bị cho tiết tiếp theo của bài"
  };
}

/**
 * Constructs a structured lesson knowledge map from textbook content.
 */
function buildLessonKnowledgeMap({
  lessonTitle = "",
  lessonNumber = null,
  subject = "",
  grade = 3,
  sections = [],
  exercises = [],
  readings = [],
  visuals = []
} = {}) {
  return {
    lessonIdentity: {
      subject,
      grade,
      lessonNumber,
      lessonTitle
    },
    sections: Array.isArray(sections) ? [...sections] : [],
    learningContent: [],
    verifiedExercises: Array.isArray(exercises) ? [...exercises] : [],
    verifiedReadings: Array.isArray(readings) ? [...readings] : [],
    verifiedVisuals: Array.isArray(visuals) ? [...visuals] : [],
    rulesOrConcepts: [],
    sessionHints: [],
    sourceCoverage: [],
    warnings: []
  };
}

module.exports = {
  createWeekBlueprint,
  createMultiSessionBlueprint,
  buildLessonKnowledgeMap
};
