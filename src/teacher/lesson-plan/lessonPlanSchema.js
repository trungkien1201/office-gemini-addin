"use strict";

const { z } = require("zod");

const SourceReferenceSchema = z.object({
  pdfPage: z.number().int().positive({ message: "Số trang PDF phải là số nguyên dương" }),
  sourceType: z.enum(["text", "exercise", "visual"]).default("text"),
  evidenceId: z.string().optional(),
  evidence: z.string().optional(),
  note: z.string().optional()
}).superRefine((val, ctx) => {
  const type = val.sourceType || "text";
  if (type === "text") {
    if (!val.evidence || !String(val.evidence).trim()) {
      ctx.addIssue({
        code: z.ZodIssueCode.custom,
        message: "Nguồn text yêu cầu evidence là trích dẫn nguyên văn từ SGK",
        path: ["evidence"]
      });
    }
  } else if (type === "exercise" || type === "visual") {
    if (!val.evidenceId || !String(val.evidenceId).trim()) {
      ctx.addIssue({
        code: z.ZodIssueCode.custom,
        message: `Nguồn ${type} yêu cầu evidenceId hợp lệ`,
        path: ["evidenceId"]
      });
    }
  }
});

const CompetencySchema = z.object({
  id: z.string().regex(/^OBJ-\d+$/, { message: "ID mục tiêu phải có định dạng OBJ-1, OBJ-2, ..." }),
  category: z.string().default("specific"),
  description: z.string().min(3, { message: "Mô tả mục tiêu phải có ít nhất 3 ký tự" })
});

const ActivitySchema = z.object({
  id: z.string().min(1, { message: "Mã hoạt động không được để trống" }),
  name: z.string().min(1, { message: "Tên hoạt động không được để trống" }),
  phase: z.string().min(1, { message: "Tiến trình hoạt động không được để trống" }),
  durationMinutes: z.number().int().positive({ message: "Thời lượng hoạt động phải là số phút dương" }),
  objectiveIds: z.array(z.string().regex(/^OBJ-\d+$/)).min(1, { message: "Hoạt động phải liên kết với ít nhất 1 mục tiêu (OBJ-X)" }),
  teacherActions: z.string().min(1, { message: "Hoạt động của giáo viên không được để trống" }),
  studentActions: z.string().min(1, { message: "Hoạt động của học sinh không được để trống" }),
  questions: z.array(z.string()).default([]),
  expectedProducts: z.string().default(""),
  assessment: z.string().default(""),
  sourceReferences: z.array(SourceReferenceSchema).default([]),
  isAiSupplemented: z.boolean().default(false)
});

const IdentitySchema = z.object({
  subject: z.string().min(1, { message: "Môn học không được để trống" }),
  grade: z.number().int().min(1).max(12, { message: "Khối lớp phải từ 1 đến 12" }),
  bookSeriesId: z.string().min(1, { message: "Bộ sách không được để trống" }),
  lessonTitle: z.string().min(1, { message: "Tên bài học không được để trống" }),
  lessonPart: z.string().nullable().optional(),
  totalDurationMinutes: z.number().int().positive().default(35)
});

const SourceMetadataSchema = z.object({
  textbookId: z.string().min(1, { message: "ID sách giáo khoa không được để trống" }),
  catalogLessonId: z.string().min(1, { message: "ID bài học trong mục lục không được để trống" }),
  startPage: z.number().int().positive({ message: "Trang bắt đầu phải là số nguyên dương" }),
  endPage: z.number().int().positive({ message: "Trang kết thúc phải là số nguyên dương" }),
  revision: z.number().int().nonnegative().default(0)
});

const RequirementsSchema = z.object({
  competencies: z.array(CompetencySchema).min(1, { message: "Yêu cầu cần đạt phải có ít nhất 1 năng lực" }),
  qualities: z.array(z.string()).default([])
});

const MaterialsSchema = z.object({
  teacher: z.array(z.string()).default([]),
  students: z.array(z.string()).default([])
});

const MetadataSchema = z.object({
  schemaVersion: z.literal("lesson-plan-v1").default("lesson-plan-v1"),
  provider: z.string().default("9router"),
  model: z.string().default("ag/gemini-3.8-flash-high"),
  scheduleItemId: z.string().optional(),
  catalogLessonId: z.string().optional(),
  textbookId: z.string().optional(),
  textbookIndexRevision: z.number().int().nonnegative().default(0),
  generatedAt: z.string().default(() => new Date().toISOString()),
  repairAttempted: z.boolean().default(false),
  promptTokens: z.number().optional(),
  outputTokens: z.number().optional(),
  evidenceCorpusHash: z.string().optional()
}).strict();

const LessonPlanV1Schema = z.object({
  schemaVersion: z.literal("lesson-plan-v1").default("lesson-plan-v1"),
  identity: IdentitySchema,
  source: SourceMetadataSchema,
  requirements: RequirementsSchema,
  materials: MaterialsSchema,
  activities: z.array(ActivitySchema).min(1, { message: "Giáo án phải có ít nhất 1 hoạt động dạy học" }),
  homework: z.union([z.string(), z.record(z.any()), z.null()]).optional(),
  adjustmentsAfterLesson: z.string().default(""),
  metadata: MetadataSchema.optional()
});

module.exports = {
  LessonPlanV1Schema,
  IdentitySchema,
  SourceMetadataSchema,
  RequirementsSchema,
  MaterialsSchema,
  ActivitySchema,
  SourceReferenceSchema,
  CompetencySchema,
  MetadataSchema
};
