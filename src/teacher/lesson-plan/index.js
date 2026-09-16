"use strict";

const {
  LessonPlanV1Schema,
  IdentitySchema,
  SourceMetadataSchema,
  RequirementsSchema,
  MaterialsSchema,
  ActivitySchema,
  SourceReferenceSchema,
  CompetencySchema
} = require("./lessonPlanSchema");

const {
  SUBJECT_PROFILES,
  DEFAULT_QUALITIES,
  getSubjectProfile
} = require("./subjectTeachingProfiles");

const {
  verifyDurationSum,
  planActivityDurations,
  adjustActivityDurations
} = require("./durationPlanner");

const {
  normalizeForMatching,
  validateSourceReferences
} = require("./sourceReferenceValidator");

const {
  validateLessonPlan
} = require("./lessonPlanQa");

const {
  MAX_LESSON_SOURCE_CHARS,
  buildGroundedLessonSourceContext
} = require("./lessonPlanContextBuilder");

const {
  lockGroundedPlanMetadata,
  checkLessonPlanFreshness,
  buildLessonPlanPrompt,
  parseAiJson,
  generateGroundedLessonPlan,
  generateLessonPlansForSchedule
} = require("./lessonPlanGenerator");

module.exports = {
  // Schema
  LessonPlanV1Schema,
  IdentitySchema,
  SourceMetadataSchema,
  RequirementsSchema,
  MaterialsSchema,
  ActivitySchema,
  SourceReferenceSchema,
  CompetencySchema,

  // Subject profiles
  SUBJECT_PROFILES,
  DEFAULT_QUALITIES,
  getSubjectProfile,

  // Duration
  verifyDurationSum,
  planActivityDurations,
  adjustActivityDurations,

  // Source references
  normalizeForMatching,
  validateSourceReferences,

  // QA
  validateLessonPlan,

  // Context builder
  MAX_LESSON_SOURCE_CHARS,
  buildGroundedLessonSourceContext,

  // Generator & Bulk
  lockGroundedPlanMetadata,
  checkLessonPlanFreshness,
  buildLessonPlanPrompt,
  parseAiJson,
  generateGroundedLessonPlan,
  generateLessonPlansForSchedule
};
