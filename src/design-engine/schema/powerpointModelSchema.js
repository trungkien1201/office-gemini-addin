"use strict";

const { z } = require("zod");
const { DESIGN_ENGINE_REVISION, DESIGN_ENGINE_MODEL_VERSION } = require("../version");

/**
 * Neutral PowerPoint Model Schema
 * Produced by Layout Engine + Theme Engine + Visual Engine.
 * Consumed by PptxGenRenderer and Aspose.Slides service.
 * Coordinates are in INCHES (canonical 10.0 x 5.625 standard).
 */

const BoxSchema = z.object({
  x: z.number().min(0).max(10.0),
  y: z.number().min(0).max(5.625),
  width: z.number().min(0.01).max(10.0),
  height: z.number().min(0.01).max(5.625)
}).refine(b => b.x + b.width <= 10.01, {
  message: "Element extends beyond slide width (10.0 inches)"
}).refine(b => b.y + b.height <= 5.63, {
  message: "Element extends beyond slide height (5.625 inches)"
});

const TextStyleSchema = z.object({
  fontFace: z.string().default("Arial"),
  fontSize: z.number().min(12).max(100).default(24),
  fontColor: z.string().default("0F172A"),
  bold: z.boolean().default(false),
  italic: z.boolean().default(false),
  underline: z.boolean().default(false),
  align: z.enum(["left", "center", "right", "justify"]).default("left"),
  valign: z.enum(["top", "middle", "bottom"]).default("middle"),
  lineSpacing: z.number().optional(),
  margin: z.number().optional(),
  bullet: z.boolean().default(false)
});

const ShapeStyleSchema = z.object({
  fillColor: z.string().default("3B82F6"),
  fillOpacity: z.number().min(0).max(1).default(1),
  strokeColor: z.string().default("1D4ED8"),
  strokeWidth: z.number().min(0).default(1),
  radius: z.number().min(0).default(0)
});

const PptElementSchema = z.object({
  id: z.string(),
  stableId: z.string().optional(), // Prefixed with !! for PowerPoint Morph matching
  type: z.enum(["text", "shape", "image", "svg", "table", "chart", "container"]),
  box: BoxSchema,
  style: z.record(z.any()).default({}),
  content: z.any().optional(),
  imageUrl: z.string().optional(),
  imagePath: z.string().optional(),
  sourcePath: z.string().optional(),
  prepared: z.boolean().optional(),
  svgContent: z.string().optional(),
  shapeType: z.enum(["rect", "roundRect", "circle", "ellipse", "arrow", "triangle", "card"]).default("rect"),
  tableData: z.array(z.array(z.string())).optional(),
  chartType: z.enum(["bar", "line", "pie"]).optional(),
  chartData: z.any().optional(),
  animation: z.object({
    effect: z.enum(["appear", "fade", "wipe", "flyIn", "zoom"]).default("fade"),
    trigger: z.enum(["onClick", "withPrev", "afterPrev"]).default("onClick"),
    delayMs: z.number().default(0),
    durationMs: z.number().default(500)
  }).optional()
});

const TransitionSchema = z.object({
  type: z.enum(["none", "fade", "push", "wipe", "split", "reveal", "cut", "morph"]).default("fade"),
  durationMs: z.number().default(500),
  morphOption: z.enum(["byObject", "byWord", "byChar"]).default("byObject")
});

const SlideModelSchema = z.object({
  id: z.string(),
  slideNumber: z.number().int().positive(),
  component: z.string().optional(),
  variant: z.string().optional(),
  background: z.object({
    color: z.string().default("FFFFFF"),
    imagePath: z.string().optional()
  }).default({ color: "FFFFFF" }),
  elements: z.array(PptElementSchema),
  animationPlan: z.array(z.record(z.any())).default([]),
  transition: TransitionSchema.default({ type: "fade", durationMs: 500 }),
  notes: z.string().default(""),
  layoutProvider: z.enum(["yoga", "legacy"]).optional()
});

const PowerPointModelSchema = z.object({
  version: z.literal(DESIGN_ENGINE_MODEL_VERSION).default(DESIGN_ENGINE_MODEL_VERSION),
  engineRevision: z.number().int().default(DESIGN_ENGINE_REVISION),
  deckId: z.string(),
  aspectRatio: z.literal("16:9").default("16:9"),
  dimensions: z.object({
    width: z.literal(10.0).default(10.0),
    height: z.literal(5.625).default(5.625)
  }).default({ width: 10.0, height: 5.625 }),
  slides: z.array(SlideModelSchema).min(1)
});

module.exports = {
  BoxSchema,
  TextStyleSchema,
  ShapeStyleSchema,
  PptElementSchema,
  TransitionSchema,
  SlideModelSchema,
  PowerPointModelSchema
};
