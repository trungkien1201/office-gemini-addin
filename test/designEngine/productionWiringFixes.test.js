"use strict";

const test = require("node:test");
const assert = require("node:assert/strict");
const fs = require("fs");
const path = require("path");

const {
  buildPowerPointModel,
  componentRegistry,
  themeRegistry,
  paginateDeckIntent,
  paginateComponentContent,
  repairComponentContent,
  resolveAndValidateSlideIntent,
  GeminiImageProvider,
  DesignFixTranslator,
  VisionReviewService,
  asposeClient,
  AsposeClient,
  designQa
} = require("../../src/design-engine");

const { computeLayoutDiversityScore } = require("../../src/design-engine/layout/variantSelector");

test("Wiring Fix 1: INVALID component content blocks render with clear error, while repairable content succeeds", async (t) => {
  // 1. Irreparable content: QUIZ_4_OPTIONS with no question and invalid structure
  const invalidDeck = {
    deckId: "test-invalid-deck",
    grade: 1,
    subject: "Tiếng Việt",
    slides: [
      {
        slideId: "slide-bad-quiz",
        designIntent: { component: "QUIZ_4_OPTIONS" },
        content: {
          dummyField: 123
        }
      }
    ]
  };

  await assert.rejects(
    async () => {
      await buildPowerPointModel({ deckIntent: invalidDeck });
    },
    (err) => {
      assert.equal(err.code, "INVALID_COMPONENT_CONTENT");
      assert.equal(err.slideId, "slide-bad-quiz");
      assert.equal(err.componentId, "QUIZ_4_OPTIONS");
      assert.ok(err.message.includes("INVALID content and cannot be rendered"));
      return true;
    },
    "Must throw INVALID_COMPONENT_CONTENT when content cannot be repaired"
  );

  // 2. Incomplete content: QUIZ_4_OPTIONS with only 2 options MUST fail without fabricating options
  const incompleteQuizDeck = {
    deckId: "test-incomplete-quiz-deck",
    grade: 1,
    subject: "Tiếng Việt",
    slides: [
      {
        slideId: "slide-incomplete-quiz",
        title: "Câu hỏi trắc nghiệm",
        designIntent: { component: "QUIZ_4_OPTIONS" },
        content: {
          question: "Âm nào là âm đầu trong tiếng 'nơ'?",
          options: ["Âm n", "Âm nh"],
          correctIndex: 0
        }
      }
    ]
  };

  await assert.rejects(
    async () => {
      await buildPowerPointModel({ deckIntent: incompleteQuizDeck });
    },
    (err) => {
      assert.equal(err.code, "INVALID_COMPONENT_CONTENT");
      return true;
    }
  );

  // 3. Genuine non-fabricating repair: VOCABULARY with raw string items
  const validRepairedDeck = {
    deckId: "test-repaired-vocab-deck",
    grade: 1,
    subject: "Tiếng Việt",
    slides: [
      {
        slideId: "slide-repaired-vocab",
        title: "Từ vựng",
        designIntent: { component: "VOCABULARY" },
        content: {
          items: ["nơ", "ca nô"]
        }
      }
    ]
  };
  const model = await buildPowerPointModel({ deckIntent: validRepairedDeck });
  assert.ok(model);
  assert.equal(model.slides.length, 1);
});

test("Wiring Fix 2: paginateComponentContent integrates into buildPowerPointModel without losing items", async (t) => {
  // Vocabulary with 6 words for Grade 1 (limit is 3 per slide)
  const sixWords = [
    { word: "nơ", meaning: "Cái nơ đỏ" },
    { word: "na", meaning: "Quả na dai" },
    { word: "nấm", meaning: "Cây nấm nhỏ" },
    { word: "nhà", meaning: "Ngôi nhà xinh" },
    { word: "nho", meaning: "Chùm nho tím" },
    { word: "nhím", meaning: "Chú nhím gai" }
  ];

  const vocabDeck = {
    deckId: "test-vocab-pagination",
    grade: 1,
    subject: "Tiếng Việt",
    slides: [
      {
        slideId: "slide-vocab-multi",
        title: "Từ ngữ mở rộng",
        designIntent: { component: "VOCABULARY" },
        content: {
          items: sixWords
        }
      }
    ]
  };

  const model = await buildPowerPointModel({ deckIntent: vocabDeck });
  assert.equal(model.slides.length, 2, "Must paginate 6 words into 2 slides for Grade 1");

  const slide1Texts = model.slides[0].elements.filter(e => e.type === "text").map(e => e.content);
  assert.ok(slide1Texts.some(t => String(t).includes("nơ")));
  assert.ok(slide1Texts.some(t => String(t).includes("na")));
  assert.ok(slide1Texts.some(t => String(t).includes("nấm")));

  const slide2Texts = model.slides[1].elements.filter(e => e.type === "text").map(e => e.content);
  assert.ok(slide2Texts.some(t => String(t).includes("nhà")));
  assert.ok(slide2Texts.some(t => String(t).includes("nho")));
  assert.ok(slide2Texts.some(t => String(t).includes("nhím")));
});

test("Wiring Fix 3: VisualEngine.prepareVisualAsset runs in production path after final image box is calculated", async (t) => {
  let prepareVisualAssetCalled = false;
  let receivedBoxDimensions = null;

  const mockVisualEngine = {
    resolveVisual: async () => ({
      assetId: "vis-test-1",
      path: "dummy-path.png",
      imageUrl: "http://example.com/test.png",
      type: "image"
    }),
    prepareVisualAsset: async (asset, options) => {
      prepareVisualAssetCalled = true;
      receivedBoxDimensions = {
        targetWidth: options.targetWidth,
        targetHeight: options.targetHeight,
        fit: options.fit
      };
      return {
        ...asset,
        path: "prepared-dummy-path.png",
        prepared: true
      };
    }
  };

  const deck = {
    deckId: "test-prepare-visual",
    grade: 1,
    subject: "Tiếng Việt",
    slides: [
      {
        slideId: "slide-img",
        title: "Hình ảnh bài học",
        designIntent: { component: "IMAGE_LEFT" },
        visualIntent: { type: "image", query: "Cái nơ" },
        content: { text: "Mô tả hình ảnh cái nơ" }
      }
    ]
  };

  const model = await buildPowerPointModel({
    deckIntent: deck,
    visualEngine: mockVisualEngine
  });

  assert.equal(prepareVisualAssetCalled, true, "prepareVisualAsset must be called in production path");
  assert.ok(receivedBoxDimensions.targetWidth > 100, "Target width must be derived from final layout box in inches * 150");
  assert.ok(receivedBoxDimensions.targetHeight > 100, "Target height must be derived from final layout box in inches * 150");

  const imgEl = model.slides[0].elements.find(e => e.type === "image");
  assert.ok(imgEl);
  assert.equal(imgEl.imagePath, "prepared-dummy-path.png", "Element must receive prepared image path");
});

test("Wiring Fix 4: GeminiImageProvider preserves realAi: false and fallback: true from TeacherAiService", async (t) => {
  const mockAiService = {
    generateImage: async () => ({
      realAi: false,
      fallback: true,
      localPath: "d:\\test\\fallback_img_123.svg",
      filename: "fallback_img_123.svg",
      mimeType: "image/svg+xml",
      width: 1280,
      height: 720,
      provider: "fallback_svg"
    })
  };

  const provider = new GeminiImageProvider(mockAiService);
  const result = await provider.generate({ subject: "Hoa sen", grade: 1 });

  assert.equal(result.realAi, false, "Must preserve realAi: false for SVG fallback");
  assert.equal(result.fallback, true, "Must preserve fallback: true for SVG fallback");
  assert.equal(result.path, "d:\\test\\fallback_img_123.svg");
});

test("Wiring Fix 5: DesignFixTranslator applies recommendations, and Vision Review skips when no real PNG render exists", async (t) => {
  const sampleSlide = {
    id: "slide-1",
    elements: [
      {
        id: "title-text",
        type: "text",
        box: { x: 1, y: 1, width: 8, height: 1 },
        style: { fontSize: 24, fontColor: "888888", lineSpacing: 1.3, margin: 0.1 }
      },
      {
        id: "hero-img",
        type: "image",
        box: { x: 1, y: 2.2, width: 4.0, height: 2.5 },
        style: { strokeWidth: 1 }
      }
    ]
  };

  // Enlarge font recommendation
  const fontRec = { action: "ENLARGE_FONT", target: "title-text" };
  const fontResult = DesignFixTranslator.applyRecommendation(sampleSlide, fontRec, 1);
  assert.equal(fontResult.applied, true);
  const enlargedTitle = fontResult.fixedSlide.elements.find(e => e.id === "title-text");
  assert.equal(enlargedTitle.style.fontSize, 26, "Font size must be increased by 2pt");

  // Adjust contrast recommendation
  const contrastRec = { action: "ADJUST_CONTRAST", target: "title-text" };
  const contrastResult = DesignFixTranslator.applyRecommendation(sampleSlide, contrastRec, 1);
  assert.equal(contrastResult.applied, true);
  const highContrastTitle = contrastResult.fixedSlide.elements.find(e => e.id === "title-text");
  assert.equal(highContrastTitle.style.fontColor, "0F172A", "Contrast fix must darken text to high contrast");

  // Reduce text density recommendation
  const densityRec = { action: "REDUCE_TEXT_DENSITY", target: "title-text" };
  const densityResult = DesignFixTranslator.applyRecommendation(sampleSlide, densityRec, 1);
  assert.equal(densityResult.applied, true);
  const relaxedTitle = densityResult.fixedSlide.elements.find(e => e.id === "title-text");
  assert.equal(relaxedTitle.style.margin, 0, "Margin must be zeroed to relieve density");
  assert.equal(relaxedTitle.style.lineSpacing, 1.2, "Line spacing must be tightened");

  // Vision review skipped when no real PNG renders exist
  const origEnv = process.env.ENABLE_VISION_QA;
  process.env.ENABLE_VISION_QA = "true";

  try {
    const mockAsposeUnavailable = {
      renderSlides: async () => ({
        available: false,
        reason: "ASPOSE_NOT_AVAILABLE",
        images: [{ slideIndex: 0, path: null, available: false }]
      })
    };

    const vision = new VisionReviewService();
    const runResult = await vision.runPipeline({
      pptxPath: "sample.pptx",
      slides: [sampleSlide],
      asposeClient: mockAsposeUnavailable
    });

    assert.equal(runResult.pipelineExecuted, false, "Must not execute vision review without real PNGs");
    assert.equal(runResult.skipped, true);
    assert.equal(runResult.reason, "NO_REAL_RENDERED_IMAGES");
  } finally {
    process.env.ENABLE_VISION_QA = origEnv;
  }
});

test("Wiring Fix 6: layoutProvider reflects actual provider used by component", async (t) => {
  const manualDeck = {
    deckId: "test-manual-provider",
    slides: [
      {
        slideId: "slide-manual",
        title: "Khám phá",
        designIntent: { component: "HERO_KEYWORD" },
        content: { keyword: "N - NH", meaning: "Học âm mới" }
      }
    ]
  };

  const model = await buildPowerPointModel({ deckIntent: manualDeck });
  assert.equal(model.slides[0].layoutProvider, "legacy", "Manual layout components must report legacy, not yoga");

  const yogaDeck = {
    deckId: "test-yoga-provider",
    slides: [
      {
        slideId: "slide-flex",
        title: "Mục tiêu bài học",
        designIntent: { component: "THREE_CARDS" },
        content: {
          cards: [
            { title: "Đọc đúng", text: "Đọc đúng âm n và nh" },
            { title: "Viết chuẩn", text: "Viết chuẩn chữ n và nh" },
            { title: "Tìm tiếng", text: "Tìm được tiếng có âm n và nh" }
          ]
        }
      }
    ]
  };

  const yogaModel = await buildPowerPointModel({ deckIntent: yogaDeck });
  assert.equal(yogaModel.slides[0].layoutProvider, "yoga", "FlexNode components using Yoga must report yoga");
});

test("Wiring Fix 7: SlideModel includes component and variant, enabling accurate layoutDiversityScore", async (t) => {
  const diverseDeck = {
    deckId: "test-diversity-deck",
    slides: [
      { slideId: "s1", designIntent: { component: "HERO_IMAGE", variant: "full_bleed" }, content: { caption: "Khởi động" } },
      { slideId: "s2", designIntent: { component: "THREE_CARDS", variant: "elevated_center" }, content: { cards: [{ title: "A" }, { title: "B" }, { title: "C" }] } },
      { slideId: "s3", designIntent: { component: "VOCABULARY", variant: "grid_2col" }, content: { items: [{ word: "nơ" }, { word: "nhà" }] } },
      { slideId: "s4", designIntent: { component: "QUIZ_4_OPTIONS", variant: "vertical_list" }, content: { question: "Chọn âm?", options: ["n", "nh", "m", "p"], correctIndex: 0 } }
    ]
  };

  const model = await buildPowerPointModel({ deckIntent: diverseDeck });

  assert.equal(model.slides[0].component, "HERO_IMAGE");
  assert.equal(model.slides[0].variant, "full_bleed");
  assert.equal(model.slides[1].component, "THREE_CARDS");
  assert.equal(model.slides[1].variant, "elevated_center");
  assert.equal(model.slides[2].component, "VOCABULARY");
  assert.equal(model.slides[3].component, "QUIZ_4_OPTIONS");

  const diversityScore = computeLayoutDiversityScore(model.slides);
  assert.equal(diversityScore, 100, "Diverse sequence must score 100");

  const repetitiveDeck = {
    deckId: "test-repetitive-deck",
    slides: [
      { slideId: "r1", designIntent: { component: "HERO_IMAGE", variant: "contained" }, content: {} },
      { slideId: "r2", designIntent: { component: "HERO_IMAGE", variant: "contained" }, content: {} },
      { slideId: "r3", designIntent: { component: "HERO_IMAGE", variant: "contained" }, content: {} },
      { slideId: "r4", designIntent: { component: "HERO_IMAGE", variant: "contained" }, content: {} }
    ]
  };

  const repModel = await buildPowerPointModel({ deckIntent: repetitiveDeck });
  const repScore = computeLayoutDiversityScore(repModel.slides);
  assert.ok(repScore < 100, "Repetitive sequence must be penalized below 100");
});

test("Wiring Fix 8: AsposeClient /enhance returns enhanced: false when PPTX is not actually modified", async (t) => {
  const mockFetch = async () => ({
    ok: true,
    json: async () => ({
      success: true,
      enhanced: false,
      outputPath: "test.pptx",
      warnings: ["Native OOXML verified without binary modification"]
    })
  });

  const client = new AsposeClient("http://127.0.0.1:5218");
  client.checkHealth = async () => ({ status: "ok" });
  client.fetchImpl = mockFetch;

  const res = await client.enhancePresentation({ pptxPath: "test.pptx" });
  assert.equal(res.success, true);
  assert.equal(res.enhanced, false, "Must return enhanced: false when service does not modify PPTX");
});
