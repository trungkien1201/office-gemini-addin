"use strict";

const { z } = require("zod");

const HexColorRegex = /^#?([0-9A-Fa-f]{3}|[0-9A-Fa-f]{6}|[0-9A-Fa-f]{8})$/;

const ColorSchema = z.object({
  background: z.string().regex(HexColorRegex).default("#FFFFFF"),
  surface: z.string().regex(HexColorRegex).default("#F8FAFC"),
  surfaceElevated: z.string().regex(HexColorRegex).default("#EFF6FF"),
  primary: z.string().regex(HexColorRegex).default("#2563EB"),
  secondary: z.string().regex(HexColorRegex).default("#7C3AED"),
  accent: z.string().regex(HexColorRegex).default("#F59E0B"),
  success: z.string().regex(HexColorRegex).default("#10B981"),
  warning: z.string().regex(HexColorRegex).default("#F59E0B"),
  danger: z.string().regex(HexColorRegex).default("#EF4444"),
  textPrimary: z.string().regex(HexColorRegex).default("#0F172A"),
  textSecondary: z.string().regex(HexColorRegex).default("#475569"),
  textOnPrimary: z.string().regex(HexColorRegex).default("#FFFFFF")
});

const TypographySchema = z.object({
  headingFont: z.string().default("Arial"),
  bodyFont: z.string().default("Calibri"),
  keywordFont: z.string().default("Arial")
});

const RadiusSchema = z.object({
  none: z.number().default(0),
  small: z.number().default(0.08),
  medium: z.number().default(0.16),
  large: z.number().default(0.28),
  full: z.number().default(999)
});

const SpacingSchema = z.object({
  xs: z.number().default(0.1),
  sm: z.number().default(0.2),
  md: z.number().default(0.35),
  lg: z.number().default(0.5),
  xl: z.number().default(0.75)
});

const ThemeSchema = z.object({
  id: z.string(),
  name: z.string(),
  description: z.string().optional(),
  targetGrades: z.array(z.string()).default(["all"]),
  colors: ColorSchema,
  typography: TypographySchema,
  radius: RadiusSchema.default({}),
  spacing: SpacingSchema.default({}),
  shadow: z.record(z.any()).default({})
});

module.exports = {
  HexColorRegex,
  ColorSchema,
  TypographySchema,
  RadiusSchema,
  SpacingSchema,
  ThemeSchema
};
