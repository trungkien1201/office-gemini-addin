"use strict";

const { z } = require("zod");

const HeadingSchema = z.object({
  text: z.string().min(1, { message: "Tiêu đề không được để trống" }),
  level: z.number().int().min(1).max(4).default(1),
  sectionType: z.enum([
    "unit_header",
    "lesson_title",
    "activity_heading",
    "exercise_label",
    "other"
  ]).default("other")
});

const ContentBlockSchema = z.object({
  id: z.string().min(1, { message: "ID khối nội dung không được để trống" }),
  type: z.enum([
    "paragraph",
    "reading_passage",
    "rule_box",
    "dialogue",
    "poem",
    "table",
    "instructions"
  ]),
  text: z.string().min(1, { message: "Nội dung văn bản không được để trống" })
});

const ExerciseSchema = z.object({
  id: z.string().min(1, { message: "ID bài tập không được để trống" }),
  label: z.string().min(1, { message: "Nhãn bài tập không được để trống" }),
  prompt: z.string().min(1, { message: "Yêu cầu bài tập không được để trống" }),
  subQuestions: z.array(z.string()).default([]),
  visualDependency: z.boolean().default(false)
});

const VisualElementSchema = z.object({
  id: z.string().min(1, { message: "ID yếu tố trực quan không được để trống" }),
  type: z.enum([
    "illustration",
    "diagram",
    "chart",
    "map",
    "photo",
    "icon",
    "callout"
  ]),
  description: z.string().min(1, { message: "Mô tả yếu tố trực quan không được để trống" }),
  caption: z.string().nullable().optional(),
  labels: z.array(z.string()).default([]),
  pedagogicalRole: z.enum([
    "primary_source",
    "supporting_context",
    "exercise_target",
    "decorative"
  ]).default("supporting_context")
});

const PageUnderstandingV1Schema = z.object({
  schemaVersion: z.literal("v1").default("v1"),
  pageNumber: z.number().int().positive({ message: "Số trang PDF phải là số nguyên dương" }),
  printedPageNumber: z.number().int().nullable().optional(),
  extractionMethod: z.preprocess(
    (val) => (val === "pdfjs" ? "native" : val),
    z.enum(["native", "ocr", "vision", "hybrid"])
  ),
  hasVisualTriggers: z.boolean().default(false),
  visualRoutingReason: z.string().optional(),
  headings: z.array(HeadingSchema).default([]),
  contentBlocks: z.array(ContentBlockSchema).default([]),
  exercises: z.array(ExerciseSchema).default([]),
  visualElements: z.array(VisualElementSchema).default([])
});

/**
 * Validates a candidate object against PageUnderstandingV1Schema.
 * @param {object} candidate - Data to validate.
 * @returns {{ success: boolean, data?: object, errors?: string[] }}
 */
function validatePageUnderstanding(candidate) {
  const res = PageUnderstandingV1Schema.safeParse(candidate);
  if (res.success) {
    return { success: true, data: res.data };
  }
  const errors = res.error.issues.map(iss => `${iss.path.join(".")}: ${iss.message}`);
  return { success: false, errors };
}

/**
 * Creates an initial/fallback PageUnderstandingV1 object from plain text.
 * @param {number} pageNumber - Page number.
 * @param {object} options - Options including text, printedPageNumber, method.
 * @returns {object} Validated PageUnderstandingV1 object.
 */
function createFallbackPageUnderstanding(pageNumber, options = {}) {
  const text = (options.text || "").trim();
  const contentBlocks = [];
  if (text.length > 0) {
    contentBlocks.push({
      id: `block_p${pageNumber}_1`,
      type: "paragraph",
      text
    });
  }

  return PageUnderstandingV1Schema.parse({
    schemaVersion: "v1",
    pageNumber: Number(pageNumber),
    printedPageNumber: options.printedPageNumber !== undefined ? options.printedPageNumber : null,
    extractionMethod: options.extractionMethod || "native",
    hasVisualTriggers: Boolean(options.hasVisualTriggers),
    visualRoutingReason: options.visualRoutingReason || "text_fallback",
    headings: options.headings || [],
    contentBlocks,
    exercises: options.exercises || [],
    visualElements: options.visualElements || []
  });
}

module.exports = {
  PageUnderstandingV1Schema,
  HeadingSchema,
  ContentBlockSchema,
  ExerciseSchema,
  VisualElementSchema,
  validatePageUnderstanding,
  createFallbackPageUnderstanding
};
