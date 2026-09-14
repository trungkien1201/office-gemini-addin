"use strict";

const test = require("node:test");
const assert = require("node:assert/strict");

const {
  SLIDE_METRICS,
  inchToPx,
  pxToInch,
  ptToInch,
  inchToPt,
  clampToSlide,
  isInsideSlide,
  isInsideSafeArea,
  SlideIntentSchema,
  SlideDesignSchema,
  ThemeSchema,
  PowerPointModelSchema,
  themeRegistry,
  themeEngine,
  validateThemeContrast,
  componentRegistry,
  BaseComponent,
  isDesignEngineV2Enabled,
  setDesignEngineV2Override,
  legacySlideDeckToSlideIntents,
  powerPointModelToLegacySlideDeck,
  colorUtils,
  geometryUtils,
  logger
} = require("../../src/design-engine");

test("Phase 1: Canonical Slide Metrics & 10x5.625 Coordinate System", (t) => {
  assert.equal(SLIDE_METRICS.width, 10.0, "Slide width must be exactly 10 inches");
  assert.equal(SLIDE_METRICS.height, 5.625, "Slide height must be exactly 5.625 inches");
  assert.equal(SLIDE_METRICS.aspectRatio, "16:9");

  // Content area within safe margins
  assert.equal(SLIDE_METRICS.contentArea.x, 0.4);
  assert.equal(SLIDE_METRICS.contentArea.y, 0.3);
  assert.equal(SLIDE_METRICS.contentArea.width, 9.2);
  assert.equal(SLIDE_METRICS.contentArea.height, 5.025);

  // Conversions
  assert.equal(inchToPx(10.0), 960);
  assert.equal(inchToPx(5.625), 540);
  assert.equal(pxToInch(960), 10.0);
  assert.equal(ptToInch(72), 1.0);
  assert.equal(inchToPt(1.0), 72);

  // Clamping
  const inside = clampToSlide(1.0, 1.0, 4.0, 2.0);
  assert.equal(inside.x, 1.0);
  assert.equal(inside.y, 1.0);
  assert.equal(inside.width, 4.0);
  assert.equal(inside.height, 2.0);
  assert.ok(isInsideSlide(inside));

  // Extreme overflow clamp
  const overflow = clampToSlide(8.0, 4.0, 6.0, 5.0);
  assert.ok(overflow.x + overflow.width <= 10.0, `Width exceeded: ${overflow.x + overflow.width}`);
  assert.ok(overflow.y + overflow.height <= 5.625, `Height exceeded: ${overflow.y + overflow.height}`);
  assert.ok(isInsideSlide(overflow));

  // Safe area checks
  assert.ok(isInsideSafeArea({ x: 0.5, y: 0.5, width: 8.0, height: 4.0 }));
  assert.equal(isInsideSafeArea({ x: 0.1, y: 0.5, width: 8.0, height: 4.0 }), false);
});

test("Phase 1: Color Utilities & WCAG 2.1 Contrast Calculations", (t) => {
  // Pure Black on Pure White = 21:1
  const blackOnWhite = colorUtils.getContrastRatio("#000000", "#FFFFFF");
  assert.equal(blackOnWhite, 21);
  assert.ok(colorUtils.isWcagCompliant("#000000", "#FFFFFF", "normal"));

  // Pure White on Pure White = 1:1
  const whiteOnWhite = colorUtils.getContrastRatio("#FFFFFF", "#FFFFFF");
  assert.equal(whiteOnWhite, 1);
  assert.equal(colorUtils.isWcagCompliant("#FFFFFF", "#FFFFFF", "normal"), false);

  // Slate 900 on White
  const slateOnWhite = colorUtils.getContrastRatio("#0F172A", "#FFFFFF");
  assert.ok(slateOnWhite >= 15.0, `Slate contrast expected >= 15, got ${slateOnWhite}`);
});

test("Phase 1: Geometry Utilities", (t) => {
  const b1 = geometryUtils.createBox(1.0, 1.0, 3.0, 2.0);
  const b2 = geometryUtils.createBox(2.0, 2.0, 3.0, 2.0);
  const b3 = geometryUtils.createBox(5.0, 5.0, 1.0, 1.0);

  assert.ok(geometryUtils.boxesIntersect(b1, b2));
  assert.equal(geometryUtils.boxesIntersect(b1, b3), false);

  const intersection = geometryUtils.computeIntersection(b1, b2);
  assert.ok(intersection);
  assert.equal(intersection.x, 2.0);
  assert.equal(intersection.y, 2.0);
  assert.equal(intersection.width, 2.0);
  assert.equal(intersection.height, 1.0);

  assert.ok(geometryUtils.containsBox(b1, { x: 1.5, y: 1.5, width: 1.0, height: 1.0 }));
});

test("Phase 1: Slide Intent Zod Schema Validation", (t) => {
  const validIntent = {
    slideId: "lesson-19-slide-05",
    purpose: "introduce_letter",
    audience: {
      grade: 1,
      subject: "Tiếng Việt"
    },
    title: "Làm quen với âm n",
    content: {
      keyword: "n",
      example: "nơ",
      supportingText: "n + ơ = nơ"
    },
    visualIntent: {
      type: "illustration",
      subject: "chiếc nơ đỏ đơn giản dành cho học sinh lớp 1",
      sourcePriority: ["textbook", "asset_library", "generated"]
    },
    designIntent: {
      component: "LETTER_DISCOVERY",
      variant: "visual_left"
    },
    emphasis: ["n", "nơ"],
    animationIntent: "BUILD_WORD",
    speakerNotes: "Giáo viên cho học sinh quan sát tranh cái nơ và phát âm."
  };

  const parsed = SlideIntentSchema.parse(validIntent);
  assert.equal(parsed.slideId, "lesson-19-slide-05");
  assert.equal(parsed.purpose, "introduce_letter");
  assert.equal(parsed.designIntent.component, "LETTER_DISCOVERY");
  assert.equal(parsed.animationIntent, "BUILD_WORD");
  assert.deepEqual(parsed.emphasis, ["n", "nơ"]);
});

test("Phase 1: Slide Design Schema & Theme Schema", (t) => {
  const validDesign = {
    id: "slide-05",
    component: {
      type: "LETTER_DISCOVERY",
      variant: "visual_left"
    },
    theme: "PRIMARY_PLAYFUL",
    content: {
      letter: "n",
      exampleWord: "nơ"
    },
    visuals: [
      {
        assetId: "vis-bow",
        type: "illustration",
        width: 600,
        height: 600,
        source: "textbook"
      }
    ],
    animationIntent: "BUILD_WORD",
    metadata: {
      sourcePage: 44,
      subject: "Tiếng Việt",
      grade: 1
    }
  };

  const parsed = SlideDesignSchema.parse(validDesign);
  assert.equal(parsed.id, "slide-05");
  assert.equal(parsed.component.type, "LETTER_DISCOVERY");
  assert.equal(parsed.visuals.length, 1);
});

test("Phase 1: Neutral PowerPoint Model Schema Validation & Bounds Rejection", (t) => {
  const validModel = {
    version: "2.0",
    deckId: "deck-19",
    aspectRatio: "16:9",
    dimensions: { width: 10.0, height: 5.625 },
    slides: [
      {
        id: "slide-1",
        slideNumber: 1,
        background: { color: "FFFFFF" },
        elements: [
          {
            id: "title",
            stableId: "!!lesson-title",
            type: "text",
            box: { x: 0.5, y: 0.4, width: 9.0, height: 0.7 },
            style: { fontSize: 36, bold: true, fontColor: "1E3A8A", align: "center" },
            content: "BÀI 19: n - nh"
          }
        ],
        notes: "Chào cả lớp"
      }
    ]
  };

  const parsed = PowerPointModelSchema.parse(validModel);
  assert.equal(parsed.slides.length, 1);
  assert.equal(parsed.slides[0].elements[0].box.width, 9.0);

  // Out of bounds element must fail validation
  const invalidModel = {
    ...validModel,
    slides: [
      {
        ...validModel.slides[0],
        elements: [
          {
            id: "overflow-el",
            type: "text",
            box: { x: 8.0, y: 2.0, width: 4.0, height: 1.0 }, // 8.0 + 4.0 = 12.0 > 10.0
            content: "Tràn lề"
          }
        ]
      }
    ]
  };

  assert.throws(() => {
    PowerPointModelSchema.parse(invalidModel);
  }, /Element extends beyond slide width/);
});

test("Phase 1: Theme Registry, Built-in Themes & WCAG Contrast Verification", (t) => {
  const themeIds = [
    "PRIMARY_PLAYFUL",
    "PRIMARY_PASTEL",
    "SECONDARY_MODERN",
    "ACADEMIC_LIGHT",
    "SCIENCE",
    "HISTORY",
    "MINIMAL"
  ];

  for (const id of themeIds) {
    assert.ok(themeRegistry.has(id), `Theme ${id} must be registered`);
    const theme = themeRegistry.get(id);
    assert.equal(theme.id, id);

    // Verify WCAG contrast
    const contrast = validateThemeContrast(theme);
    assert.ok(
      contrast.valid,
      `Theme ${id} must pass WCAG contrast checks: ${JSON.stringify(contrast.issues)}`
    );
  }

  // Theme recommendation
  assert.equal(themeRegistry.recommendTheme({ grade: 1 }).id, "PRIMARY_PLAYFUL");
  assert.equal(themeRegistry.recommendTheme({ grade: 7 }).id, "SECONDARY_MODERN");
  assert.equal(themeRegistry.recommendTheme({ subject: "Vật lý 10" }).id, "SCIENCE");
  assert.equal(themeRegistry.recommendTheme({ subject: "Lịch sử 8" }).id, "HISTORY");
});

test("Phase 1: Component Registry & Hybrid Selection", (t) => {
  class DummyComponent extends BaseComponent {
    constructor() {
      super({
        id: "LETTER_DISCOVERY",
        name: "Làm quen âm chữ",
        supportedPurposes: ["introduce_letter"],
        supportedGrades: ["1", "2"]
      });
    }
    renderLayout(props, context) {
      return {
        elements: [
          { id: "kw", box: { x: 1, y: 1, width: 2, height: 2 }, type: "text", content: props.keyword }
        ]
      };
    }
  }

  componentRegistry.register(new DummyComponent());
  assert.ok(componentRegistry.has("LETTER_DISCOVERY"));

  // Deterministic selection
  const selected = componentRegistry.selectComponent({ purpose: "introduce_letter", grade: 1 });
  assert.equal(selected.id, "LETTER_DISCOVERY");
});

test("Phase 1: Feature Flag & Backward Compatibility Adapter", (t) => {
  // Feature flag toggle
  assert.equal(isDesignEngineV2Enabled(), false);
  setDesignEngineV2Override(true);
  assert.equal(isDesignEngineV2Enabled(), true);
  setDesignEngineV2Override(null); // reset

  // Legacy SlideDeck to SlideIntent
  const legacyDeck = {
    projectId: "p_test",
    aspectRatio: "16:9",
    slides: [
      {
        id: "s1",
        slideNumber: 1,
        layout: "title",
        title: "Bài 19: n - nh",
        elements: [
          { type: "text", text: "Bài 19: n - nh", fontSize: 44, fontWeight: "bold" }
        ]
      },
      {
        id: "s2",
        slideNumber: 2,
        layout: "text_image",
        title: "Làm quen với âm n",
        elements: [
          { type: "text", text: "n", fontSize: 60, fontWeight: "bold" },
          { type: "image", imageUrl: "http://example.com/no.png" }
        ]
      }
    ]
  };

  const intents = legacySlideDeckToSlideIntents(legacyDeck, { grade: 1, subject: "Tiếng Việt" });
  assert.equal(intents.length, 2);
  assert.equal(intents[0].purpose, "title");
  assert.equal(intents[1].purpose, "introduce_letter");
  assert.equal(intents[1].designIntent.component, "LETTER_DISCOVERY");

  // PowerPointModel to Legacy SlideDeck
  const sampleModel = {
    version: "2.0",
    deckId: "p_test",
    aspectRatio: "16:9",
    dimensions: { width: 10.0, height: 5.625 },
    slides: [
      {
        id: "s1",
        slideNumber: 1,
        background: { color: "FFFFFF" },
        elements: [
          {
            id: "el-1",
            type: "text",
            box: { x: 1.0, y: 1.0, width: 8.0, height: 2.0 },
            content: "Nội dung",
            style: { fontSize: 32 }
          }
        ]
      }
    ]
  };

  const backConverted = powerPointModelToLegacySlideDeck(sampleModel, "p_test");
  assert.equal(backConverted.slides.length, 1);
  assert.equal(backConverted.slides[0].elements.length, 1);
  // Check that 1.0 in (10% of 10 in) translates to 128 px (10% of 1280 px)
  assert.equal(backConverted.slides[0].elements[0].x, 128);
});
