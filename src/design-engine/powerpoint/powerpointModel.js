"use strict";

const { PowerPointModelSchema } = require("../schema/powerpointModelSchema");
const { layoutEngine } = require("../layout/layoutEngine");
const { componentRegistry } = require("../components/registry");
const { themeRegistry } = require("../theme/themeRegistry");
const { visualEngine: defaultVisualEngine, createVisualEngine } = require("../visuals/visualEngine");
const { animationPlanner } = require("../animation/animationPlanner");
const { resolveAndValidateSlideIntent } = require("../schema/componentContentSchemas");

/**
 * Builds a neutral PowerPointModel from a DeckIntent or array of SlideDesigns
 */
async function buildPowerPointModel({
  deckIntent,
  theme = null,
  storage = null,
  db = null,
  aiService = null,
  visualEngine = null,
  designContext = null
} = {}) {
  if (!deckIntent || !Array.isArray(deckIntent.slides)) {
    throw new Error("Invalid deckIntent passed to buildPowerPointModel");
  }

  const activeTheme = theme ? themeRegistry.get(theme) : themeRegistry.get(deckIntent.theme || "PRIMARY_PLAYFUL");
  const activeVisualEngine = visualEngine || (storage || db || aiService
    ? createVisualEngine({ storage, db, aiService })
    : defaultVisualEngine);

  const previousComponents = [];
  const previousVariants = [];
  const slides = [];

  for (let idx = 0; idx < deckIntent.slides.length; idx++) {
    const rawSlideIntent = deckIntent.slides[idx];
    const slideNumber = rawSlideIntent.slideNumber || (idx + 1);
    const slideId = rawSlideIntent.slideId || `slide-${slideNumber}`;

    // 1. Resolve and Validate Slide Intent (strict Component Contract + Variant Selection)
    const validated = resolveAndValidateSlideIntent(rawSlideIntent, {
      grade: deckIntent.grade || (rawSlideIntent.audience && rawSlideIntent.audience.grade) || 1,
      subject: deckIntent.subject || (rawSlideIntent.audience && rawSlideIntent.audience.subject) || "Bài học",
      purpose: rawSlideIntent.purpose || "general",
      previousComponents: [...previousComponents],
      previousVariants: [...previousVariants]
    });

    const sIntent = validated.slideIntent;
    const resolvedCompId = validated.resolvedComponentId;
    const resolvedVariant = validated.resolvedVariant;
    const comp = componentRegistry.get(resolvedCompId);

    previousComponents.push(resolvedCompId);
    previousVariants.push(resolvedVariant);

    // 2. Resolve Visuals
    const visuals = [];
    if (sIntent.visualIntent && sIntent.visualIntent.type !== "none") {
      const resolvedVis = await activeVisualEngine.resolveVisual(sIntent.visualIntent, {
        projectId: deckIntent.deckId,
        sourceId: sIntent.metadata && sIntent.metadata.sourceId,
        sourcePage: sIntent.metadata && sIntent.metadata.sourcePage,
        grade: sIntent.audience && sIntent.audience.grade,
        subject: sIntent.audience && sIntent.audience.subject,
        theme: activeTheme,
        designContext
      });
      visuals.push(resolvedVis);
    }

    // 3. Layout Component (passing variant!)
    const layoutContext = {
      theme: activeTheme,
      grade: sIntent.audience && sIntent.audience.grade,
      subject: sIntent.audience && sIntent.audience.subject
    };

    const layoutResult = layoutEngine.layoutComponent(comp, {
      title: sIntent.title,
      subtitle: sIntent.subtitle,
      content: sIntent.content,
      visuals,
      variant: resolvedVariant,
      emphasis: sIntent.emphasis,
      speakerNotes: sIntent.speakerNotes
    }, layoutContext);

    // 4. Resolve Transition
    let transition = { type: "fade", durationMs: 500, morphOption: "byObject" };
    if (sIntent.animationIntent === "BUILD_WORD" || sIntent.animationIntent === "TRANSFORM") {
      transition = { type: "morph", durationMs: 700, morphOption: "byObject" };
    }

    const slideModel = {
      id: slideId,
      slideNumber,
      background: { color: activeTheme.colors.background.replace("#", "") },
      elements: layoutResult.elements,
      animationPlan: layoutResult.animationPlan || [],
      transition,
      notes: layoutResult.notes || sIntent.speakerNotes || "",
      layoutProvider: layoutResult.layoutProvider || "yoga"
    };

    const planned = animationPlanner.planSlideAnimations(slideModel, sIntent.animationIntent || "REVEAL");
    if (planned && planned.length > 0) {
      slideModel.animationPlan = planned;
    }

    slides.push(slideModel);
  }

  const model = {
    version: "2.0",
    deckId: deckIntent.deckId || "deck-1",
    aspectRatio: "16:9",
    dimensions: { width: 10.0, height: 5.625 },
    slides
  };

  return PowerPointModelSchema.parse(model);
}

module.exports = {
  buildPowerPointModel
};
