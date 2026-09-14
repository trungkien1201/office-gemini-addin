"use strict";

const { PowerPointModelSchema } = require("../schema/powerpointModelSchema");
const { DESIGN_ENGINE_MODEL_VERSION, DESIGN_ENGINE_REVISION } = require("../version");
const { layoutEngine } = require("../layout/layoutEngine");
const { componentRegistry } = require("../components/registry");
const { themeRegistry } = require("../theme/themeRegistry");
const { visualEngine: defaultVisualEngine, createVisualEngine } = require("../visuals/visualEngine");
const { animationPlanner } = require("../animation/animationPlanner");
const { resolveAndValidateSlideIntent, paginateDeckIntent } = require("../schema/componentContentSchemas");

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

  // Ensure items exceeding visual thresholds are paginated across slides without data loss
  const paginatedDeck = paginateDeckIntent(deckIntent);

  const activeTheme = theme ? themeRegistry.get(theme) : themeRegistry.get(paginatedDeck.theme || "PRIMARY_PLAYFUL");
  const activeVisualEngine = visualEngine || (storage || db || aiService
    ? createVisualEngine({ storage, db, aiService })
    : defaultVisualEngine);

  const previousComponents = [];
  const previousVariants = [];
  const slides = [];

  for (let idx = 0; idx < paginatedDeck.slides.length; idx++) {
    const rawSlideIntent = paginatedDeck.slides[idx];
    const slideNumber = rawSlideIntent.slideNumber || (idx + 1);
    const slideId = rawSlideIntent.slideId || `slide-${slideNumber}`;

    // 1. Resolve and Validate Slide Intent (strict Component Contract + Variant Selection)
    const validated = resolveAndValidateSlideIntent(rawSlideIntent, {
      grade: paginatedDeck.grade || (rawSlideIntent.audience && rawSlideIntent.audience.grade) || 1,
      subject: paginatedDeck.subject || (rawSlideIntent.audience && rawSlideIntent.audience.subject) || "Bài học",
      purpose: rawSlideIntent.purpose || "general",
      previousComponents: [...previousComponents],
      previousVariants: [...previousVariants]
    });

    // Production wiring: INVALID content must block render and fail clearly
    if (validated.validationStatus === "INVALID") {
      const errorMsg = `[ComponentContentValidationError] Slide ${slideId} (${validated.resolvedComponentId}) has INVALID content and cannot be rendered: ${validated.validationErrors.join("; ")}`;
      const err = new Error(errorMsg);
      err.code = "INVALID_COMPONENT_CONTENT";
      err.slideId = slideId;
      err.componentId = validated.resolvedComponentId;
      err.validationErrors = validated.validationErrors;
      throw err;
    }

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
        projectId: paginatedDeck.deckId,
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

    // Production wiring: prepareVisualAsset runs after final image box is calculated by layout
    if (activeVisualEngine && typeof activeVisualEngine.prepareVisualAsset === "function") {
      for (const el of layoutResult.elements) {
        if (el.type === "image" && (el.imagePath || el.imageUrl)) {
          const targetWidth = Math.max(100, Math.round((el.box?.width || 4.0) * 150));
          const targetHeight = Math.max(100, Math.round((el.box?.height || 3.0) * 150));
          const fit = (el.style && el.style.fit) || "cover";
          const radius = (el.style && el.style.radius) || 0;

          if (!el.sourcePath && el.imagePath) {
            el.sourcePath = el.imagePath;
          }

          const prepared = await activeVisualEngine.prepareVisualAsset({
            path: el.imagePath,
            imageUrl: el.imageUrl
          }, {
            targetWidth,
            targetHeight,
            fit,
            radius
          });

          if (prepared && prepared.path) {
            el.imagePath = prepared.path;
            el.prepared = true;
          }
        }
      }
    }

    // 4. Resolve Transition
    let transition = { type: "fade", durationMs: 500, morphOption: "byObject" };
    if (sIntent.animationIntent === "BUILD_WORD" || sIntent.animationIntent === "TRANSFORM") {
      transition = { type: "morph", durationMs: 700, morphOption: "byObject" };
    }

    const slideModel = {
      id: slideId,
      slideNumber,
      component: resolvedCompId,
      variant: resolvedVariant,
      background: { color: activeTheme.colors.background.replace("#", "") },
      elements: layoutResult.elements,
      animationPlan: layoutResult.animationPlan || [],
      transition,
      notes: layoutResult.notes || sIntent.speakerNotes || "",
      layoutProvider: layoutResult.layoutProvider || "legacy"
    };

    const planned = animationPlanner.planSlideAnimations(slideModel, sIntent.animationIntent || "REVEAL");
    if (planned && planned.length > 0) {
      slideModel.animationPlan = planned;
    }

    slides.push(slideModel);
  }

  const model = {
    version: DESIGN_ENGINE_MODEL_VERSION,
    engineRevision: DESIGN_ENGINE_REVISION,
    deckId: deckIntent.deckId || "deck-1",
    aspectRatio: "16:9",
    dimensions: { width: 10.0, height: 5.625 },
    slides
  };

  return PowerPointModelSchema.parse(model);
}

function isReusableV2Model(model) {
  if (!model || typeof model !== "object") return false;
  return model.version === DESIGN_ENGINE_MODEL_VERSION && model.engineRevision === DESIGN_ENGINE_REVISION;
}

module.exports = {
  buildPowerPointModel,
  isReusableV2Model
};
