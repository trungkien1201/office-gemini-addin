"use strict";

const crypto = require("crypto");
const { z } = require("zod");

const EvidenceLessonIdentitySchema = z.object({
  textbookId: z.string().min(1, { message: "ID sách giáo khoa không được để trống" }),
  catalogLessonId: z.string().min(1, { message: "ID bài học không được để trống" }),
  subject: z.string().min(1, { message: "Môn học không được để trống" }),
  grade: z.number().int().min(1).max(12, { message: "Khối lớp phải từ 1 đến 12" }),
  bookSeriesId: z.string().optional().default(""),
  title: z.string().min(1, { message: "Tên bài học không được để trống" }),
  lessonPart: z.string().nullable().optional()
});

const EvidencePageRangeSchema = z.object({
  startPage: z.number().int().positive({ message: "Trang bắt đầu phải là số nguyên dương" }),
  endPage: z.number().int().positive({ message: "Trang kết thúc phải là số nguyên dương" })
}).refine(data => data.endPage >= data.startPage, {
  message: "Trang kết thúc phải lớn hơn hoặc bằng trang bắt đầu"
});

const EvidencePageItemSchema = z.object({
  pageNumber: z.number().int().positive(),
  printedPageNumber: z.number().int().nullable().optional(),
  understandingVersion: z.string().default("v1"),
  headings: z.array(z.string()).default([]),
  textSummary: z.string().default(""),
  warnings: z.array(z.string()).default([])
});

const VerifiedExerciseSchema = z.object({
  id: z.string().min(1),
  pageNumber: z.number().int().positive(),
  label: z.string().min(1),
  prompt: z.string().min(1),
  subQuestions: z.array(z.string()).default([]),
  hasVisual: z.boolean().default(false),
  visualRefs: z.array(z.string()).default([])
});

const VerifiedReadingSchema = z.object({
  id: z.string().min(1),
  pageNumber: z.number().int().positive(),
  type: z.string().default("paragraph"),
  text: z.string().min(1)
});

const VerifiedVisualSchema = z.object({
  id: z.string().min(1),
  pageNumber: z.number().int().positive(),
  type: z.string().default("illustration"),
  description: z.string().min(1),
  pedagogicalRole: z.string().default("supporting_context"),
  labels: z.array(z.string()).default([]),
  bbox: z.object({
    x: z.number(),
    y: z.number(),
    width: z.number(),
    height: z.number()
  }).optional(),
  confidence: z.number().min(0).max(1).optional()
});

const LessonEvidencePackV1Schema = z.object({
  schemaVersion: z.literal("evidence-v1").default("evidence-v1"),
  lessonIdentity: EvidenceLessonIdentitySchema,
  pageRange: EvidencePageRangeSchema,
  pages: z.array(EvidencePageItemSchema).default([]),
  verifiedExercises: z.array(VerifiedExerciseSchema).default([]),
  verifiedReadings: z.array(VerifiedReadingSchema).default([]),
  verifiedVisuals: z.array(VerifiedVisualSchema).default([]),
  warnings: z.array(z.string()).default([]),
  corpusHash: z.string().min(1, { message: "Mã băm ngữ liệu (corpusHash) không được để trống" })
});

/**
 * Calculates deterministic SHA-256 hash of an evidence pack's content.
 * @param {object} pack - Evidence pack data.
 * @returns {string} SHA-256 hex string.
 */
function computeCorpusHash(pack) {
  const hashObj = {
    identity: pack.lessonIdentity,
    pages: pack.pages,
    exercises: pack.verifiedExercises,
    readings: pack.verifiedReadings,
    visuals: pack.verifiedVisuals
  };
  return crypto.createHash("sha256").update(JSON.stringify(hashObj)).digest("hex");
}

/**
 * Validates candidate against LessonEvidencePackV1Schema.
 * @param {object} candidate - Data to validate.
 * @returns {{ success: boolean, data?: object, errors?: string[] }}
 */
function validateLessonEvidencePack(candidate) {
  const res = LessonEvidencePackV1Schema.safeParse(candidate);
  if (res.success) {
    return { success: true, data: res.data };
  }
  const errors = res.error.issues.map(iss => `${iss.path.join(".")}: ${iss.message}`);
  return { success: false, errors };
}

module.exports = {
  LessonEvidencePackV1Schema,
  EvidenceLessonIdentitySchema,
  EvidencePageRangeSchema,
  EvidencePageItemSchema,
  VerifiedExerciseSchema,
  VerifiedReadingSchema,
  VerifiedVisualSchema,
  computeCorpusHash,
  validateLessonEvidencePack
};
