"use strict";

const { z } = require("zod");

const CompetencyV2Schema = z.object({
  id: z.string().regex(/^OBJ-\d+$/, { message: "ID mục tiêu phải có định dạng OBJ-1, OBJ-2, ..." }),
  category: z.string().default("specific"),
  description: z.string().min(3, { message: "Mô tả mục tiêu phải có ít nhất 3 ký tự" })
});

const ActivityV2Schema = z.object({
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
  differentiationActions: z.string().optional().default(""),
  isAiSupplemented: z.boolean().default(false)
});

const IdentityV2Schema = z.object({
  subject: z.string().min(1, { message: "Môn học không được để trống" }),
  grade: z.number().int().min(1).max(12, { message: "Khối lớp phải từ 1 đến 12" }),
  className: z.string().optional().default(""),
  schoolYear: z.string().optional().default("2026-2027"),
  bookSeriesId: z.string().optional().default(""),
  lessonTitle: z.string().min(1, { message: "Tên bài học không được để trống" }),
  lessonPart: z.string().nullable().optional(),
  lessonType: z.string().default("concept"),
  schedulePeriod: z.number().int().nullable().optional(),
  teachingDate: z.string().nullable().optional(),
  dayOfWeek: z.string().nullable().optional(),
  totalDurationMinutes: z.number().int().positive().default(35)
});

const RequirementsV2Schema = z.object({
  competencies: z.array(CompetencyV2Schema).min(1, { message: "Yêu cầu cần đạt phải có ít nhất 1 năng lực" }),
  qualities: z.array(z.string()).default([]),
  differentiation: z.object({
    strugglingStudents: z.string().default("Hỗ trợ thao tác cụ thể, động viên kịp thời"),
    advancedStudents: z.string().default("Giao nhiệm vụ mở rộng, phát triển tư duy sáng tạo")
  }).default({
    strugglingStudents: "Hỗ trợ thao tác cụ thể, động viên kịp thời",
    advancedStudents: "Giao nhiệm vụ mở rộng, phát triển tư duy sáng tạo"
  })
});

const MaterialsV2Schema = z.object({
  teacher: z.array(z.string()).default([]),
  students: z.array(z.string()).default([])
});

const MetadataV2Schema = z.object({
  schemaVersion: z.literal("lesson-plan-v2").default("lesson-plan-v2"),
  provider: z.string().default("gemini"),
  model: z.string().default("gemini-2.5-flash"),
  scheduleItemId: z.string().optional(),
  generatedAt: z.string().default(() => new Date().toISOString()),
  repairCount: z.number().int().nonnegative().default(0),
  qaSummary: z.object({
    mathVerified: z.boolean().default(true),
    genericPhrasesClean: z.boolean().default(true),
    durationVerified: z.boolean().default(true),
    differentiationVerified: z.boolean().default(true)
  }).optional()
});

const LessonPlanV2Schema = z.object({
  schemaVersion: z.literal("lesson-plan-v2").default("lesson-plan-v2"),
  identity: IdentityV2Schema,
  strategy: z.object({
    type: z.string().default("concept"),
    name: z.string().default("Chiến lược dạy học tiêu chuẩn")
  }).default({ type: "concept", name: "Chiến lược dạy học tiêu chuẩn" }),
  blueprintRef: z.object({
    groupKey: z.string().nullable().optional(),
    sequenceIndex: z.number().nullable().optional(),
    totalInGroup: z.number().nullable().optional(),
    dependsOn: z.array(z.string()).optional().default([]),
    continuityDirective: z.string().nullable().optional()
  }).optional(),
  requirements: RequirementsV2Schema,
  materials: MaterialsV2Schema,
  activities: z.array(ActivityV2Schema).min(1, { message: "Giáo án phải có ít nhất 1 hoạt động" }),
  metadata: MetadataV2Schema
});

module.exports = {
  LessonPlanV2Schema,
  IdentityV2Schema,
  ActivityV2Schema,
  CompetencyV2Schema,
  RequirementsV2Schema,
  MaterialsV2Schema,
  MetadataV2Schema
};
