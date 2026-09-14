"use strict";

const config = require("./config");
const versionModule = require("./version");
const slideMetrics = require("./layout/slideMetrics");
const colorUtils = require("./utils/color");
const geometryUtils = require("./utils/geometry");
const { logger } = require("./utils/logger");

const slideIntentSchema = require("./schema/slideIntentSchema");
const slideDesignSchema = require("./schema/slideDesignSchema");
const themeSchema = require("./schema/themeSchema");
const visualSchema = require("./schema/visualSchema");
const powerpointModelSchema = require("./schema/powerpointModelSchema");
const componentContentSchemas = require("./schema/componentContentSchemas");

const { themeRegistry, ThemeRegistry } = require("./theme/themeRegistry");
const { themeEngine, ThemeEngine } = require("./theme/themeEngine");
const { validateThemeContrast } = require("./theme/contrast");

const { layoutEngine, LayoutEngine } = require("./layout/layoutEngine");
const safeArea = require("./layout/safeArea");
const yogaAdapter = require("./layout/yogaAdapter");
const typographyProfiles = require("./typography/typographyProfiles");
const { textMeasurer, TextMeasurer } = require("./typography/textMeasurer");
const { fitText } = require("./typography/textFit");

const { HeroKeywordComponent } = require("./components/heroKeyword");
const { HeroImageComponent } = require("./components/heroImage");
const { ImageLeftComponent } = require("./components/imageLeft");
const { ImageRightComponent } = require("./components/imageRight");
const { TwoColumnComponent } = require("./components/twoColumn");
const { LetterDiscoveryComponent } = require("./components/letterDiscovery");
const { WordBuildComponent } = require("./components/wordBuild");
const { Quiz4OptionsComponent } = require("./components/quiz4Options");
const { VocabularyComponent } = require("./components/vocabulary");
const { CompareComponent } = require("./components/compare");
const { Process3StepComponent } = require("./components/process3Step");
const { ThreeCardsComponent } = require("./components/threeCards");
const { ImageGridComponent } = require("./components/imageGrid");
const { SummaryComponent } = require("./components/summary");
const { HomeworkComponent } = require("./components/homework");

const { componentRegistry, ComponentRegistry } = require("./components/registry");
const { BaseComponent } = require("./components/baseComponent");

const { visualEngine, VisualEngine, createVisualEngine } = require("./visuals/visualEngine");
const { iconProvider, IconProvider } = require("./visuals/iconProvider");
const { imageProcessor, ImageProcessor } = require("./visuals/imageProcessor");
const { assetCache, AssetCache } = require("./visuals/assetCache");
const { TextbookAssetProvider, LocalAssetProvider, GeminiImageProvider } = require("./visuals/imageProvider");

const { storyboardService, StoryboardService } = require("./ai/storyboardService");
const designPrompt = require("./ai/designPrompt");
const designResponseParser = require("./ai/designResponseParser");

const { getStableId } = require("./animation/stableId");
const { animationPlanner, AnimationPlanner } = require("./animation/animationPlanner");

const { buildPowerPointModel, isReusableV2Model } = require("./powerpoint/powerpointModel");
const { renderPowerPointModelToPptx } = require("./powerpoint/pptxGenRenderer");
const { formatPresenterNotes } = require("./powerpoint/notesRenderer");
const { asposeClient, AsposeClient } = require("./powerpoint/asposeClient");

const { designQa, DesignQaEngine } = require("./qa/designQa");
const { autoFixSlide, autoFixDeck } = require("./qa/autoFix");
const { visionReview, VisionReviewService, DesignFixTranslator } = require("./qa/visionReview");

const adapter = require("./adapter");

module.exports = {
  // Config & Flag
  isDesignEngineV2Enabled: config.isDesignEngineV2Enabled,
  setDesignEngineV2Override: config.setDesignEngineV2Override,
  isDesignEngineV2FallbackEnabled: config.isDesignEngineV2FallbackEnabled,

  // Layout & Metrics
  SLIDE_METRICS: slideMetrics.SLIDE_METRICS,
  inchToPx: slideMetrics.inchToPx,
  pxToInch: slideMetrics.pxToInch,
  ptToInch: slideMetrics.ptToInch,
  inchToPt: slideMetrics.inchToPt,
  clampToSlide: slideMetrics.clampToSlide,
  isInsideSlide: slideMetrics.isInsideSlide,
  isInsideSafeArea: slideMetrics.isInsideSafeArea,
  layoutEngine,
  LayoutEngine,
  getSlideSafeArea: safeArea.getSlideSafeArea,
  getHeaderBodyZones: safeArea.getHeaderBodyZones,
  splitColumns: safeArea.splitColumns,
  createFlexNode: yogaAdapter.createFlexNode,
  FlexNode: yogaAdapter.FlexNode,

  // Typography
  typographyProfiles,
  TYPOGRAPHY_PROFILES: typographyProfiles.TYPOGRAPHY_PROFILES,
  getTypographyProfile: typographyProfiles.getTypographyProfile,
  textMeasurer,
  TextMeasurer,
  fitText,

  // Schemas
  SlideIntentSchema: slideIntentSchema.SlideIntentSchema,
  DeckIntentSchema: slideIntentSchema.DeckIntentSchema,
  SlideDesignSchema: slideDesignSchema.SlideDesignSchema,
  DeckDesignSchema: slideDesignSchema.DeckDesignSchema,
  ThemeSchema: themeSchema.ThemeSchema,
  VisualAssetSchema: visualSchema.VisualAssetSchema,
  PowerPointModelSchema: powerpointModelSchema.PowerPointModelSchema,
  SlideModelSchema: powerpointModelSchema.SlideModelSchema,
  PptElementSchema: powerpointModelSchema.PptElementSchema,

  // Theme
  themeRegistry,
  ThemeRegistry,
  themeEngine,
  ThemeEngine,
  validateThemeContrast,

  // Components
  componentRegistry,
  ComponentRegistry,
  BaseComponent,
  HeroKeywordComponent,
  HeroImageComponent,
  ImageLeftComponent,
  ImageRightComponent,
  TwoColumnComponent,
  LetterDiscoveryComponent,
  WordBuildComponent,
  Quiz4OptionsComponent,
  VocabularyComponent,
  CompareComponent,
  Process3StepComponent,
  ThreeCardsComponent,
  ImageGridComponent,
  SummaryComponent,
  HomeworkComponent,

  // Visual Engine
  createVisualEngine,
  visualEngine,
  VisualEngine,
  iconProvider,
  IconProvider,
  imageProcessor,
  ImageProcessor,
  assetCache,
  AssetCache,
  TextbookAssetProvider,
  LocalAssetProvider,
  GeminiImageProvider,

  // AI Storyboard
  storyboardService,
  StoryboardService,
  buildStoryboardSystemInstruction: designPrompt.buildStoryboardSystemInstruction,
  buildStoryboardPrompt: designPrompt.buildStoryboardPrompt,
  buildRepairPrompt: designPrompt.buildRepairPrompt,
  extractJsonBlock: designResponseParser.extractJsonBlock,
  sanitizeAndValidateDeckIntent: designResponseParser.sanitizeAndValidateDeckIntent,
  resolveAndValidateSlideIntent: componentContentSchemas.resolveAndValidateSlideIntent,
  getComponentPageCapacity: componentContentSchemas.getComponentPageCapacity,
  paginateComponentContent: componentContentSchemas.paginateComponentContent,
  paginateDeckIntent: componentContentSchemas.paginateDeckIntent,
  repairComponentContent: componentContentSchemas.repairComponentContent,

  // Animation & Morph
  getStableId,
  animationPlanner,
  AnimationPlanner,

  // PowerPoint Model & Rendering
  buildPowerPointModel,
  isReusableV2Model,
  renderPowerPointModelToPptx,
  formatPresenterNotes,
  asposeClient,
  AsposeClient,

  // QA & AutoFix
  designQa,
  DesignQaEngine,
  autoFixSlide,
  autoFixDeck,
  visionReview,
  VisionReviewService,
  DesignFixTranslator,

  // Adapter
  adapter,
  legacySlideDeckToSlideIntents: adapter.legacySlideDeckToSlideIntents,
  powerPointModelToLegacySlideDeck: adapter.powerPointModelToLegacySlideDeck,

  // Version
  DESIGN_ENGINE_MODEL_VERSION: versionModule.DESIGN_ENGINE_MODEL_VERSION,
  DESIGN_ENGINE_REVISION: versionModule.DESIGN_ENGINE_REVISION,

  // Utilities
  colorUtils,
  geometryUtils,
  logger
};
