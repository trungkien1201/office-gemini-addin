"use strict";

const test = require("node:test");
const assert = require("node:assert/strict");

const {
  resolveAndValidateSlideIntent,
  paginateComponentContent,
  sanitizeAndValidateDeckIntent,
  buildPowerPointModel,
  componentRegistry
} = require("../../src/design-engine");

test("Phase 1: resolveAndValidateSlideIntent validates content against component Zod schema", () => {
  // 1. Valid Vocabulary intent
  const validIntent = {
    slideId: "slide-1",
    purpose: "introduce_concept",
    audience: { grade: 1, subject: "Tiếng Việt" },
    title: "Từ ngữ chứa âm n",
    content: {
      items: [
        { word: "nơ", meaning: "Cái nơ đỏ" },
        { word: "ca nô", meaning: "Ca nô lướt sóng" }
      ]
    },
    designIntent: { component: "VOCABULARY" }
  };

  const res = resolveAndValidateSlideIntent(validIntent, { grade: 1 });
  assert.equal(res.resolvedComponentId, "VOCABULARY");
  assert.equal(res.validationStatus, "VALID");
  assert.equal(res.validationErrors.length, 0);
  assert.equal(res.normalizedContent.items.length, 2);
  assert.ok(res.resolvedVariant, "Must have a resolved variant");

  // 2. Invalid Vocabulary intent (0 items, missing word)
  const invalidIntent = {
    slideId: "slide-2",
    purpose: "introduce_concept",
    audience: { grade: 1, subject: "Tiếng Việt" },
    title: "Không có từ vựng",
    content: {},
    designIntent: { component: "VOCABULARY" }
  };

  const invalidRes = resolveAndValidateSlideIntent(invalidIntent, { grade: 1 });
  assert.equal(invalidRes.resolvedComponentId, "VOCABULARY");
  assert.equal(invalidRes.validationStatus, "INVALID");
  assert.ok(invalidRes.validationErrors.length > 0, "Must record validation errors");
  // Ensure we DO NOT fabricate fake words like 'Từ vựng 1'
  assert.equal(invalidRes.normalizedContent.items.length, 0);
});

test("Phase 1: paginateComponentContent splits overflowing content into multiple slides", () => {
  const bigVocab = {
    items: [
      { word: "na" },
      { word: "nơ" },
      { word: "nụ" },
      { word: "nho" },
      { word: "nhà" },
      { word: "nhím" }
    ]
  };

  const pages = paginateComponentContent("VOCABULARY", bigVocab, { grade: 1 });
  assert.equal(pages.length, 2, "Grade 1 allows max 3 visual cards per slide, so 6 items must split into 2 pages");
  assert.equal(pages[0].items.length, 3);
  assert.equal(pages[1].items.length, 3);
  assert.equal(pages[0].items[0].word, "na");
  assert.equal(pages[1].items[0].word, "nho");
});

test("Phase 1: sanitizeAndValidateDeckIntent resolves and validates all slides in deck", () => {
  const rawDeck = {
    topic: "Bài 19: n - nh",
    grade: 1,
    slides: [
      {
        title: "Khám phá âm n",
        purpose: "introduce_letter",
        designIntent: { component: "LETTER_DISCOVERY", variant: "visual_left" },
        content: { keyword: "n", example: "nơ", supportingText: "n + ơ = nơ" }
      },
      {
        title: "Từ ngữ ứng dụng",
        purpose: "vocabulary",
        designIntent: { component: "VOCABULARY" },
        content: {
          items: [
            { word: "nơ", meaning: "cái nơ đỏ" },
            { word: "ca nô", meaning: "thuyền máy" }
          ]
        }
      }
    ]
  };

  const deckIntent = sanitizeAndValidateDeckIntent(rawDeck);
  assert.equal(deckIntent.slides.length, 2);
  assert.equal(deckIntent.slides[0].designIntent.component, "LETTER_DISCOVERY");
  assert.equal(deckIntent.slides[0].designIntent.variant, "visual_left");
  assert.equal(deckIntent.slides[0].validation.status, "VALID");

  assert.equal(deckIntent.slides[1].designIntent.component, "VOCABULARY");
  assert.ok(deckIntent.slides[1].designIntent.variant);
  assert.equal(deckIntent.slides[1].validation.status, "VALID");
});

test("Phase 1: buildPowerPointModel propagates variant and wires storage, db, aiService", async () => {
  let aiServicePassed = false;

  const mockAiService = {
    generateImage: async () => ({ buffer: Buffer.from("dummy") })
  };

  const mockDb = {
    searchPagesFts: () => []
  };

  const mockStorage = {
    getPageImagePath: () => null
  };

  const customVisualEngine = {
    resolveVisual: async (intent, ctx) => {
      if (ctx.projectId === "proj-test") {
        aiServicePassed = true;
      }
      return { type: "icon", path: "dummy.svg", altText: "test" };
    }
  };

  const deckIntent = {
    deckId: "proj-test",
    grade: 1,
    subject: "Tiếng Việt",
    slides: [
      {
        slideId: "slide-1",
        slideNumber: 1,
        title: "Hình ảnh trọng tâm",
        purpose: "introduce_concept",
        designIntent: { component: "HERO_IMAGE", variant: "image_left" },
        visualIntent: { type: "illustration", subject: "Bé cài nơ" },
        content: { caption: "Bé cài nơ rất đẹp trên sân khấu văn nghệ" }
      }
    ]
  };

  const model = await buildPowerPointModel({
    deckIntent,
    storage: mockStorage,
    db: mockDb,
    aiService: mockAiService,
    visualEngine: customVisualEngine
  });

  assert.equal(model.slides.length, 1);
  assert.equal(aiServicePassed, true);

  // In HERO_IMAGE with variant 'image_left', title is on the right side:
  // x > 0.5 (body.x is around 0.6 to 5.0)
  const titleEl = model.slides[0].elements.find(e => e.id === "hero-img-title");
  assert.ok(titleEl, "Hero title element must exist");
  assert.ok(titleEl.box.x > 4.0, `Variant image_left must place text on the right column (x > 4.0), got ${titleEl.box.x}`);
});
