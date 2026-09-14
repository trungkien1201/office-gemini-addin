"use strict";

const { PowerPointModelSchema } = require("../schema/powerpointModelSchema");
const { layoutEngine } = require("../layout/layoutEngine");
const { componentRegistry } = require("../components/registry");
const { themeRegistry } = require("../theme/themeRegistry");
const { visualEngine: defaultVisualEngine, createVisualEngine } = require("../visuals/visualEngine");
const { animationPlanner } = require("../animation/animationPlanner");

/**
 * Builds a neutral PowerPointModel from a DeckIntent or array of SlideDesigns
 */
async function buildPowerPointModel({ deckIntent, theme = null, storage = null, db = null, visualEngine = null, designContext = null } = {}) {
  if (!deckIntent || !Array.isArray(deckIntent.slides)) {
    throw new Error("Invalid deckIntent passed to buildPowerPointModel");
  }

  const activeTheme = theme ? themeRegistry.get(theme) : themeRegistry.get(deckIntent.theme || "PRIMARY_PLAYFUL");
  const activeVisualEngine = visualEngine || (storage ? createVisualEngine({ storage, db }) : defaultVisualEngine);
  const slides = [];

  for (let idx = 0; idx < deckIntent.slides.length; idx++) {
    const sIntent = deckIntent.slides[idx];
    const slideNumber = sIntent.slideNumber || (idx + 1);
    const slideId = sIntent.slideId || `slide-${slideNumber}`;

    // 1. Resolve Component
    const suggestedComp = sIntent.designIntent && sIntent.designIntent.component;
    const comp = componentRegistry.selectComponent({
      purpose: sIntent.purpose,
      grade: sIntent.audience && sIntent.audience.grade,
      suggestedComponent: suggestedComp
    });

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

    // 3. Layout Component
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
      notes: layoutResult.notes || sIntent.speakerNotes || ""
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
