"use strict";

const crypto = require("crypto");
const { normalizeLessonTitle } = require("../utils");

/**
 * Creates a standard SourceBundle adhering to V2 discriminated union.
 */
function createSourceBundle({
  subject = "",
  references = [],
  resolvedParts = [],
  supplementalPolicy = "standard"
} = {}) {
  return {
    schemaVersion: "source-bundle-v2",
    subject,
    references: Array.isArray(references) ? [...references] : [],
    resolvedParts: Array.isArray(resolvedParts) ? [...resolvedParts] : [],
    supplementalPolicy,
    resolvedAt: new Date().toISOString()
  };
}

/**
 * Creates a single source reference entry.
 */
function createSourceReference({
  id = null,
  type = "textbook",
  resourceId = "",
  revision = 1,
  title = "",
  pageRange = null,
  sectionIds = [],
  contentHash = "",
  trustLevel = "approved",
  sourceStatus = "ready"
} = {}) {
  return {
    id: id || crypto.randomUUID(),
    type,
    resourceId,
    revision,
    title,
    pageRange: pageRange || { startPage: 1, endPage: 1 },
    sectionIds: Array.isArray(sectionIds) ? [...sectionIds] : [],
    contentHash: contentHash || "",
    trustLevel,
    sourceStatus
  };
}

function scoreTextbookCandidate(candidate = {}, queryTitle = "") {
  const cNorm = normalizeLessonTitle(candidate.title || candidate.normalized_title || "");
  const normTitle = normalizeLessonTitle(queryTitle);
  if (!normTitle || !cNorm) return 0;
  if (cNorm === normTitle) return 1.0;
  if (cNorm.includes(normTitle) || normTitle.includes(cNorm)) {
    const lenRatio = Math.min(cNorm.length, normTitle.length) / Math.max(cNorm.length, normTitle.length);
    return Number((0.85 + (0.10 * lenRatio)).toFixed(3));
  }
  const wordsA = new Set(normTitle.split(" ").filter(w => w.length > 2));
  const wordsB = new Set(cNorm.split(" ").filter(w => w.length > 2));
  let overlap = 0;
  wordsA.forEach(w => { if (wordsB.has(w)) overlap++; });
  const score = (overlap / Math.max(1, Math.max(wordsA.size, wordsB.size))) * 0.80;
  return Number(score.toFixed(3));
}

/**
 * Strict SGK Lesson Matcher with Ambiguity Detection.
 * Section 17: Score is NOT probability. If runner-up is within margin (0.05),
 * match is marked ambiguous and requires user confirmation.
 */
function resolveTextbookSource({
  item = {},
  profile = {},
  catalogEntries = [],
  ambiguityMargin = 0.05,
  minApprovalScore = 0.85
} = {}) {
  const normTitle = normalizeLessonTitle(item.normalizedLessonTitle || item.originalLessonTitle);
  const subject = item.canonicalSubject;

  // Filter catalog by grade and subject
  const candidates = catalogEntries.filter(entry => {
    if (entry.grade && profile.grade && entry.grade !== profile.grade) return false;
    if (entry.subject && subject && entry.subject.toLowerCase() !== subject.toLowerCase()) return false;
    return true;
  });

  if (candidates.length === 0) {
    return {
      status: "missing",
      matchedEntry: null,
      score: 0,
      requiresInput: true,
      reason: `Không tìm thấy mục bài học phù hợp cho ${subject} trong danh mục SGK.`
    };
  }

  // Score candidates based on title match
  const scored = candidates.map(c => ({
    candidate: c,
    score: scoreTextbookCandidate(c, normTitle)
  })).sort((a, b) => b.score - a.score);

  const best = scored[0];
  const runnerUp = scored[1] || null;

  // Ambiguity Detection (Section 17)
  const isAmbiguous = runnerUp && (best.score - runnerUp.score < ambiguityMargin) && (best.score >= minApprovalScore);

  if (isAmbiguous) {
    return {
      status: "ambiguous",
      matchedEntry: best.candidate,
      runnerUpEntry: runnerUp.candidate,
      score: best.score,
      runnerUpScore: runnerUp.score,
      margin: Number((best.score - runnerUp.score).toFixed(3)),
      requiresInput: true,
      reason: `Phát hiện nhiều bài học tương đồng sát nhau (điểm: ${best.score} vs ${runnerUp.score}). Cần giáo viên xác nhận.`,
      resolverVersion: "v2"
    };
  }

  if (best.score >= minApprovalScore) {
    return {
      status: "matched",
      matchedEntry: best.candidate,
      runnerUpEntry: runnerUp ? runnerUp.candidate : null,
      score: best.score,
      runnerUpScore: runnerUp ? runnerUp.score : 0,
      margin: runnerUp ? Number((best.score - runnerUp.score).toFixed(3)) : 1.0,
      requiresInput: false,
      reason: "Khớp chính xác với bài học SGK",
      resolverVersion: "v2"
    };
  }

  return {
    status: "low_confidence",
    matchedEntry: best.candidate,
    score: best.score,
    requiresInput: true,
    reason: `Độ tin cậy khớp tên bài thấp (${best.score} < ${minApprovalScore}). Cần giáo viên chỉ định.`,
    resolverVersion: "v2"
  };
}

/**
 * Resolves complete SourceBundle for a schedule item.
 */
function resolveItemSourceBundle({ item = {}, profile = {}, catalogEntries = [], candidateTextbooks = [], referenceResources = [] } = {}) {
  const references = [];
  const issues = [];
  let requiresInput = false;

  const entries = (catalogEntries && catalogEntries.length > 0) ? catalogEntries : (candidateTextbooks || []);
  const isTextbookPolicy = item.sourcePolicy === "textbook" || (!item.sourcePolicy && item.canonicalSubject && !["Thư viện", "HĐTN"].includes(item.canonicalSubject));

  // 1. SGK Reference for textbook items
  if (isTextbookPolicy) {
    const matchRes = resolveTextbookSource({ item, profile, catalogEntries: entries });
    if (matchRes.status === "matched") {
      references.push(createSourceReference({
        type: "textbook",
        resourceId: matchRes.matchedEntry.textbook_id || matchRes.matchedEntry.id,
        title: matchRes.matchedEntry.title,
        pageRange: {
          startPage: matchRes.matchedEntry.start_page || 1,
          endPage: matchRes.matchedEntry.end_page || 1
        },
        trustLevel: "approved",
        sourceStatus: "ready"
      }));
    } else {
      requiresInput = true;
      issues.push({
        code: matchRes.status === "ambiguous" ? "TEXTBOOK_MATCH_AMBIGUOUS" : "TEXTBOOK_MATCH_FAILED",
        reason: matchRes.reason,
        candidates: [matchRes.matchedEntry, matchRes.runnerUpEntry].filter(Boolean)
      });
    }
  }

  // 2. Local Education Reference (GDĐP)
  if (item.parsedAdjustments && item.parsedAdjustments.type === "local_education") {
    const localRes = referenceResources.find(r => r.type === "local_resource" && r.province === item.parsedAdjustments.province);
    if (localRes) {
      references.push(createSourceReference({
        type: "local_resource",
        resourceId: localRes.id,
        title: localRes.title,
        trustLevel: "approved",
        sourceStatus: "ready"
      }));
    } else {
      requiresInput = true;
      issues.push({
        code: "LOCAL_RESOURCE_UNRESOLVED",
        message: `Chưa có tài liệu nguồn cho nội dung GDĐP: ${item.parsedAdjustments.topic}`
      });
    }
  }

  // 3. STEM Reference
  if (item.parsedAdjustments && item.parsedAdjustments.type === "stem") {
    const stemRes = referenceResources.find(r => r.type === "stem_resource");
    if (stemRes) {
      references.push(createSourceReference({
        type: "stem_resource",
        resourceId: stemRes.id,
        title: stemRes.title,
        trustLevel: "approved",
        sourceStatus: "ready"
      }));
    } else {
      requiresInput = true;
      issues.push({
        code: "STEM_RESOURCE_UNRESOLVED",
        message: `Chưa có tài liệu nguồn cho bài học STEM: ${item.parsedAdjustments.topic}`
      });
    }
  }

  // 4. Thư viện Reference
  if (item.canonicalSubject === "Thư viện") {
    references.push(createSourceReference({
      type: "school_rule",
      resourceId: "library_rule",
      title: "Quy ước thư viện trường học",
      trustLevel: "approved",
      sourceStatus: "ready"
    }));
  }

  // 5. HĐTN Reference
  if (item.canonicalSubject === "HĐTN") {
    references.push(createSourceReference({
      type: "school_rule",
      resourceId: "homeroom_activity_guideline",
      title: "Khung hướng dẫn Hoạt động trải nghiệm tiểu học",
      trustLevel: "approved",
      sourceStatus: "ready"
    }));
  }

  return {
    sourceBundle: createSourceBundle({ subject: item.canonicalSubject, references }),
    requiresInput,
    issues
  };
}

module.exports = {
  createSourceBundle,
  createSourceReference,
  scoreTextbookCandidate,
  resolveTextbookSource,
  resolveItemSourceBundle
};
