"use strict";

const { z } = require("zod");
const { VisualAssetSchema } = require("./visualSchema");
const { AnimationIntentEnum } = require("./slideIntentSchema");

/**
 * Slide Design Schema
 * Intermediate representation binding component, theme, content, and visuals before layout.
 * Still does NOT contain x/y/w/h. Layout Engine generates those.
 */

const ComponentRefSchema = z.object({
  type: z.string(),
  variant: z.string().default("default"),
  customProps: z.record(z.any()).default({})
});

const SlideDesignSchema = z.object({
  id: z.string(),
  slideNumber: z.number().int().positive().optional(),
  title: z.string().default(""),
  subtitle: z.string().optional(),
  component: ComponentRefSchema,
  theme: z.string().default("PRIMARY_PLAYFUL"),
  content: z.record(z.any()).default({}),
  visuals: z.array(VisualAssetSchema).default([]),
  emphasis: z.array(z.string()).default([]),
  animationIntent: AnimationIntentEnum.default("NONE"),
  speakerNotes: z.string().default(""),
  metadata: z.object({
    sourcePage: z.number().optional(),
    sourceReference: z.string().optional(),
    subject: z.string().default("Tiếng Việt"),
    grade: z.union([z.number(), z.string()]).default(1),
    isAiSupplemented: z.boolean().default(false),
    activityId: z.string().optional()
  }).default({})
});

const DeckDesignSchema = z.object({
  deckId: z.string(),
  topic: z.string(),
  theme: z.string().default("PRIMARY_PLAYFUL"),
  slides: z.array(SlideDesignSchema).min(1)
});

module.exports = {
  ComponentRefSchema,
  SlideDesignSchema,
  DeckDesignSchema
};
