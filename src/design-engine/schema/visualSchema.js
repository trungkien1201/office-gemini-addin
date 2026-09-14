"use strict";

const { z } = require("zod");

const VisualSourceEnum = z.enum(["textbook", "asset_library", "iconify", "generated", "local"]);
const VisualTypeEnum = z.enum(["image", "illustration", "icon", "diagram", "chart", "latex"]);

const FocalPointSchema = z.object({
  x: z.number().min(0).max(1).default(0.5),
  y: z.number().min(0).max(1).default(0.5)
});

const VisualAssetSchema = z.object({
  assetId: z.string(),
  type: VisualTypeEnum.default("illustration"),
  path: z.string().optional(),
  dataUri: z.string().optional(),
  svgContent: z.string().optional(),
  width: z.number().positive().default(800),
  height: z.number().positive().default(600),
  aspectRatio: z.number().positive().default(1.333),
  source: VisualSourceEnum.default("generated"),
  copyrightMetadata: z.string().optional(),
  focalPoint: FocalPointSchema.default({ x: 0.5, y: 0.5 }),
  altText: z.string().optional()
});

module.exports = {
  VisualSourceEnum,
  VisualTypeEnum,
  FocalPointSchema,
  VisualAssetSchema
};
