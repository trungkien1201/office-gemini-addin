"use strict";

const { slugifyVietnamese } = require("../utils");

/**
 * Normalizes title for grouping comparison.
 */
function normalizeGroupTitle(title) {
  if (!title || typeof title !== "string") return "";
  return title
    .normalize("NFC")
    .toLowerCase()
    .replace(/^bài\s*\d+[\s:\-–—\.]*/i, "")
    .replace(/^luyện\s*đọc[\s:\-–—\.]*/i, "")
    .replace(/^nghe\s*[-–—:]?\s*viết[\s:\-–—\.]*/i, "")
    .replace(/[\(\[\{][^\)\]\}]*[\)\]\}]/g, "")
    .replace(/[\s\-_:,.]+/g, " ")
    .trim();
}

/**
 * Builds lesson groups and chronological dependency graph from schedule items.
 */
function buildLessonGroups(items = []) {
  const groupsMap = new Map();
  const dependencyGraph = {};

  // Sort items chronologically by date and period
  const sortedItems = [...items].sort((a, b) => {
    if (a.teachingDate !== b.teachingDate) {
      return (a.teachingDate || "").localeCompare(b.teachingDate || "");
    }
    return (a.schedulePeriod || 0) - (b.schedulePeriod || 0);
  });

  // 1. Group items
  for (const item of sortedItems) {
    if (item.generationPolicy === "SKIP_SPECIALIST" || item.isSpecialist) {
      continue;
    }

    const subject = item.canonicalSubject;
    let groupKey = "";
    let groupTitle = "";

    // A. Explicit Lesson Number grouping (e.g. Bài 1, Bài 2)
    if (item.lessonNumber !== null && item.lessonNumber !== undefined) {
      const baseSlug = slugifyVietnamese(normalizeGroupTitle(item.normalizedLessonTitle) || `bai_${item.lessonNumber}`);
      groupKey = `${slugifyVietnamese(subject)}_bai_${item.lessonNumber}_${baseSlug}`;
      groupTitle = `Bài ${item.lessonNumber}: ${item.normalizedLessonTitle}`;
    }
    // B. Tiếng Việt TC linking to primary anchor (e.g. "Luyện đọc: Ngày gặp lại" -> attaches to "Ngày gặp lại")
    else if (subject === "Tiếng Việt" && (item.tags || []).includes("TC")) {
      const matchAnchor = normalizeGroupTitle(item.normalizedLessonTitle);
      let foundParentGroupKey = "";

      for (const [key, grp] of groupsMap.entries()) {
        if (grp.subject === "Tiếng Việt") {
          const grpNorm = normalizeGroupTitle(grp.title);
          if (grpNorm && matchAnchor && (grpNorm.includes(matchAnchor) || matchAnchor.includes(grpNorm))) {
            foundParentGroupKey = key;
            break;
          }
        }
      }

      if (foundParentGroupKey) {
        groupKey = foundParentGroupKey;
      } else {
        const slug = slugifyVietnamese(item.normalizedLessonTitle || "tang_cuong");
        groupKey = `tieng_viet_tc_${slug}`;
        groupTitle = item.normalizedLessonTitle;
      }
    }
    // C. Toán Reinforcement (e.g. "Luyện tập chung")
    else if (subject === "Toán" && ((item.tags || []).includes("TC") || /luyện\s*tập\s*chung/i.test(item.normalizedLessonTitle))) {
      groupKey = `toan_tc_luyen_tap_chung_${item.teachingDate}_p${item.schedulePeriod}`;
      groupTitle = item.normalizedLessonTitle;
    }
    // D. Generic grouping by Subject + Base Title
    else {
      const norm = normalizeGroupTitle(item.normalizedLessonTitle) || "tiet_hoc";
      groupKey = `${slugifyVietnamese(subject)}_${slugifyVietnamese(norm)}`;
      groupTitle = item.normalizedLessonTitle;
    }

    if (!groupsMap.has(groupKey)) {
      groupsMap.set(groupKey, {
        groupKey,
        subject,
        title: groupTitle,
        lessonNumber: item.lessonNumber,
        items: []
      });
    }

    groupsMap.get(groupKey).items.push(item);
  }

  // 2. Build intra-group and chronological dependencies
  const lessonGroups = Array.from(groupsMap.values());

  for (const group of lessonGroups) {
    const grpItems = group.items;
    for (let i = 0; i < grpItems.length; i++) {
      const current = grpItems[i];
      const prerequisites = [];

      // Intra-group sequential dependency (e.g. T2 depends on T1)
      if (i > 0) {
        prerequisites.push(grpItems[i - 1].id);
      }

      // Chronological dependencies for Math Reinforcement (cannot depend on future lessons)
      if (group.subject === "Toán" && (current.tags || []).includes("TC")) {
        const priorMathItems = sortedItems.filter(it =>
          it.canonicalSubject === "Toán" &&
          it.id !== current.id &&
          it.generationPolicy !== "SKIP_SPECIALIST" &&
          (it.teachingDate < current.teachingDate ||
           (it.teachingDate === current.teachingDate && it.schedulePeriod < current.schedulePeriod))
        );
        priorMathItems.forEach(pm => {
          if (!prerequisites.includes(pm.id)) {
            prerequisites.push(pm.id);
          }
        });
      }

      dependencyGraph[current.id] = {
        groupKey: group.groupKey,
        sequenceIndex: i + 1,
        totalInGroup: grpItems.length,
        prerequisites,
        dependsOn: prerequisites,
        contentNotToRepeat: i > 0 ? grpItems.slice(0, i).map(p => ({
          lessonPart: p.lessonPart,
          title: p.normalizedLessonTitle
        })) : []
      };
    }
  }

  return {
    lessonGroups,
    dependencyGraph
  };
}

function groupLessonsIntoFamilies(items = []) {
  const { lessonGroups } = buildLessonGroups(items);
  return lessonGroups.map(grp => ({
    groupKey: grp.groupKey,
    canonicalSubject: grp.subject,
    title: grp.title,
    lessonNumber: grp.lessonNumber,
    items: grp.items,
    totalSessions: grp.items.length,
    isMultiSession: grp.items.length > 1
  }));
}

module.exports = {
  buildLessonGroups,
  groupLessonsIntoFamilies,
  normalizeGroupTitle
};
