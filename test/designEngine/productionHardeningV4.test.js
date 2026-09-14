"use strict";

const test = require("node:test");
const assert = require("node:assert/strict");
const fs = require("fs");
const path = require("path");
const os = require("os");

const {
  DESIGN_ENGINE_MODEL_VERSION,
  DESIGN_ENGINE_REVISION,
  getComponentPageCapacity,
  paginateComponentContent,
  paginateDeckIntent,
  resolveAndValidateSlideIntent,
  repairComponentContent,
  buildPowerPointModel,
  isReusableV2Model,
  AssetCache,
  GeminiImageProvider,
  HeroImageComponent,
  VisionReviewService,
  setDesignEngineV2Override
} = require("../../src/design-engine");

const { exportSlideDeckToPowerPoint } = require("../../src/teacher/pptxExporter");

function makeTempDir() {
  return fs.mkdtempSync(path.join(os.tmpdir(), "de-v4-test-"));
}

function cleanTempDir(dir) {
  if (dir && fs.existsSync(dir)) {
    fs.rmSync(dir, { recursive: true, force: true });
  }
}

// Test 1: getComponentPageCapacity returns grade-aware capacity
test("Test 1: getComponentPageCapacity returns grade-aware capacity for Vocabulary", () => {
  const capG1 = getComponentPageCapacity("vocabulary", { grade: 1 });
  const capG2 = getComponentPageCapacity("vocabulary", { grade: 2 });
  const capG3 = getComponentPageCapacity("vocabulary", { grade: 3 });
  const capG5 = getComponentPageCapacity("vocabulary", { grade: 5 });

  assert.equal(capG1, 3);
  assert.equal(capG2, 3);
  assert.equal(capG3, 4);
  assert.equal(capG5, 4);

  assert.equal(getComponentPageCapacity("summary"), 4);
  assert.equal(getComponentPageCapacity("image_grid"), 4);
});

// Test 2: Vocabulary with 4 items for Grade 1 paginates into 2 balanced slides
test("Test 2: Vocabulary with 4 items for Grade 1 paginates into 2 balanced slides (2 on p1, 2 on p2)", () => {
  const items = [
    { term: "Bàn", definition: "Đồ dùng để viết" },
    { term: "Ghế", definition: "Đồ dùng để ngồi" },
    { term: "Bút", definition: "Đồ dùng để viết mực" },
    { term: "Thước", definition: "Đồ dùng để kẻ" }
  ];

  const pages = paginateComponentContent("vocabulary", { items }, { grade: 1 });
  assert.equal(pages.length, 2);
  assert.equal(pages[0].items.length, 2);
  assert.equal(pages[1].items.length, 2);
  assert.equal(pages[0].items[0].term, "Bàn");
  assert.equal(pages[0].items[1].term, "Ghế");
  assert.equal(pages[1].items[0].term, "Bút");
  assert.equal(pages[1].items[1].term, "Thước");
});

// Test 3: Paginated deck renumbers ALL slides sequentially (1..N) without duplicate slideNumber
test("Test 3: Paginated deck renumbers ALL slides sequentially (1..N)", () => {
  const deckIntent = {
    deckId: "deck-test",
    grade: 1,
    slides: [
      {
        slideId: "slide-intro",
        slideNumber: 1,
        componentId: "hero_keyword",
        content: { keyword: "Chào hỏi", meaning: "Lời chào đầu ngày" }
      },
      {
        slideId: "slide-vocab",
        slideNumber: 2,
        componentId: "vocabulary",
        content: {
          items: [
            { term: "Hoa", definition: "Bông hoa đẹp" },
            { term: "Lá", definition: "Chiếc lá xanh" },
            { term: "Cành", definition: "Cành cây cao" },
            { term: "Rễ", definition: "Rễ cây sâu" }
          ]
        }
      },
      {
        slideId: "slide-end",
        slideNumber: 3,
        componentId: "summary",
        content: { keyPoints: ["Ghi nhớ 1", "Ghi nhớ 2"] }
      }
    ]
  };

  const paginated = paginateDeckIntent(deckIntent);
  assert.equal(paginated.slides.length, 4);
  paginated.slides.forEach((s, idx) => {
    assert.equal(s.slideNumber, idx + 1);
  });
});

// Test 4: Paginated deck generates unique slideId for every page
test("Test 4: Paginated deck generates unique slideId for every page", () => {
  const deckIntent = {
    deckId: "deck-unique-id",
    grade: 1,
    slides: [
      {
        slideId: "vocab-slide",
        slideNumber: 1,
        componentId: "vocabulary",
        content: {
          items: [
            { term: "A", definition: "Chữ A" },
            { term: "B", definition: "Chữ B" },
            { term: "C", definition: "Chữ C" },
            { term: "D", definition: "Chữ D" }
          ]
        }
      }
    ]
  };

  const paginated = paginateDeckIntent(deckIntent);
  assert.equal(paginated.slides.length, 2);
  assert.equal(paginated.slides[0].slideId, "vocab-slide-p1");
  assert.equal(paginated.slides[1].slideId, "vocab-slide-p2");
  const ids = paginated.slides.map(s => s.slideId);
  assert.equal(new Set(ids).size, ids.length);
});

// Test 5: Incomplete Quiz (3 options) fails validation with INVALID_COMPONENT_CONTENT
test("Test 5: Incomplete Quiz (3 options) fails validation with INVALID_COMPONENT_CONTENT", () => {
  const intent = {
    slideId: "quiz-incomplete",
    componentId: "quiz_4options",
    content: {
      question: "1 + 1 = ?",
      options: [
        { text: "A. 1", isCorrect: false },
        { text: "B. 2", isCorrect: true },
        { text: "C. 3", isCorrect: false }
      ]
    }
  };

  const result = resolveAndValidateSlideIntent(intent, { grade: 1 });
  assert.equal(result.validationStatus, "INVALID");
  assert.ok(result.validationErrors.length > 0);
});

// Test 6: Quiz with no correct answer or multiple correct answers fails validation
test("Test 6: Quiz with no correct answer or multiple correct answers fails validation", () => {
  const noCorrect = {
    slideId: "quiz-no-correct",
    componentId: "quiz_4options",
    content: {
      question: "Chọn đáp án đúng",
      options: [
        { text: "A", isCorrect: false },
        { text: "B", isCorrect: false },
        { text: "C", isCorrect: false },
        { text: "D", isCorrect: false }
      ]
    }
  };

  const multipleCorrect = {
    slideId: "quiz-multi-correct",
    componentId: "quiz_4options",
    content: {
      question: "Chọn đáp án đúng",
      options: [
        { text: "A", isCorrect: true },
        { text: "B", isCorrect: true },
        { text: "C", isCorrect: false },
        { text: "D", isCorrect: false }
      ]
    }
  };

  assert.equal(resolveAndValidateSlideIntent(noCorrect, { grade: 1 }).validationStatus, "INVALID");
  assert.equal(resolveAndValidateSlideIntent(multipleCorrect, { grade: 1 }).validationStatus, "INVALID");
});

// Test 7: Incomplete Process (2 steps) fails validation without fabricating 'Bước 3'
test("Test 7: Incomplete Process (2 steps) fails validation without fabricating 'Bước 3'", () => {
  const intent = {
    slideId: "proc-incomplete",
    componentId: "process_3step",
    content: {
      steps: [
        { stepNumber: 1, title: "Quan sát", description: "Nhìn tranh" },
        { stepNumber: 2, title: "Thực hành", description: "Làm bài" }
      ]
    }
  };

  const result = resolveAndValidateSlideIntent(intent, { grade: 1 });
  assert.equal(result.validationStatus, "INVALID");
});

// Test 8: Incomplete ThreeCards (0 cards) fails validation without fabricating default cards
test("Test 8: Incomplete ThreeCards (0 cards) fails validation without fabricating default cards", () => {
  const intent = {
    slideId: "cards-empty",
    componentId: "three_cards",
    content: {
      cards: []
    }
  };

  const result = resolveAndValidateSlideIntent(intent, { grade: 1 });
  assert.equal(result.validationStatus, "INVALID");
});

// Test 9: LetterDiscovery without letter fails validation without defaulting to 'n'
test("Test 9: LetterDiscovery without letter fails validation without defaulting to 'n'", () => {
  const intent = {
    slideId: "letter-missing",
    componentId: "letter_discovery",
    content: {
      examples: ["nơ", "nắng"]
    }
  };

  const result = resolveAndValidateSlideIntent(intent, { grade: 1 });
  assert.equal(result.validationStatus, "INVALID");
});

// Test 10: WordBuild without word fails validation without defaulting to 'cơ'
test("Test 10: WordBuild without word fails validation without defaulting to 'cơ'", () => {
  const intent = {
    slideId: "word-missing",
    componentId: "word_build",
    content: {
      components: ["c", "ơ"]
    }
  };

  const result = resolveAndValidateSlideIntent(intent, { grade: 1 });
  assert.equal(result.validationStatus, "INVALID");
});

// Test 11: repairComponentContent returns null for irreparable content
test("Test 11: repairComponentContent returns null for irreparable content", () => {
  // Quiz with only 2 options
  const brokenQuiz = {
    question: "Câu hỏi?",
    options: [{ text: "A", isCorrect: true }, { text: "B", isCorrect: false }]
  };
  assert.equal(repairComponentContent("quiz_4options", brokenQuiz), null);

  // Process with only 2 steps
  const brokenProcess = {
    steps: [{ stepNumber: 1, title: "B1" }, { stepNumber: 2, title: "B2" }]
  };
  assert.equal(repairComponentContent("process_3step", brokenProcess), null);

  // Empty three_cards
  assert.equal(repairComponentContent("three_cards", { cards: [] }), null);
});

// Test 12: buildPowerPointModel throws INVALID_COMPONENT_CONTENT on invalid slide intent
test("Test 12: buildPowerPointModel throws INVALID_COMPONENT_CONTENT on invalid slide intent", async () => {
  const deckIntent = {
    deckId: "invalid-deck",
    grade: 1,
    slides: [
      {
        slideId: "slide-bad-quiz",
        componentId: "quiz_4options",
        content: {
          question: "Chỉ có 2 đáp án",
          options: [{ text: "A", isCorrect: true }, { text: "B", isCorrect: false }]
        }
      }
    ]
  };

  let thrown = null;
  try {
    await buildPowerPointModel({ deckIntent });
  } catch (err) {
    thrown = err;
  }

  assert.ok(thrown !== null);
  assert.equal(thrown.code, "INVALID_COMPONENT_CONTENT");
  assert.equal(thrown.slideId, "slide-bad-quiz");
  assert.ok(["QUIZ_4_OPTIONS", "quiz_4options"].includes(thrown.componentId));
});

// Test 13: AssetCache persists metadata (.meta.json) and reads it back accurately
test("Test 13: AssetCache persists metadata (.meta.json) and reads it back accurately", () => {
  const tempDir = makeTempDir();
  try {
    const cache = new AssetCache({ cacheDir: tempDir });
    const buffer = Buffer.from("fake-png-data");
    const metadata = {
      realAi: true,
      fallback: false,
      provider: "gemini",
      mimeType: "image/png",
      promptHash: "abc123hash"
    };

    cache.set("test-key", buffer, metadata);

    const metaPath = path.join(tempDir, "test-key.meta.json");
    assert.ok(fs.existsSync(metaPath));

    const cached = cache.get("test-key");
    assert.ok(cached !== null);
    assert.equal(cached.metadata.realAi, true);
    assert.equal(cached.metadata.fallback, false);
    assert.equal(cached.metadata.provider, "gemini");
    assert.equal(cached.metadata.mimeType, "image/png");
    assert.equal(cached.metadata.promptHash, "abc123hash");
    assert.equal(cached.metadata.provenanceKnown, true);
  } finally {
    cleanTempDir(tempDir);
  }
});

// Test 14: AssetCache backward compatibility: legacy file without .meta.json returns provenanceKnown: false, realAi: false, fallback: true
test("Test 14: AssetCache legacy file without .meta.json returns provenanceKnown: false, realAi: false, fallback: true", () => {
  const tempDir = makeTempDir();
  try {
    const legacyPath = path.join(tempDir, "legacy-file.png");
    fs.writeFileSync(legacyPath, Buffer.from("legacy-data"));

    const cache = new AssetCache({ cacheDir: tempDir });
    const cached = cache.get("legacy-file");

    assert.ok(cached !== null);
    assert.equal(cached.metadata.provenanceKnown, false);
    assert.equal(cached.metadata.realAi, false);
    assert.equal(cached.metadata.fallback, true);
    assert.equal(cached.metadata.provider, "legacy_cache");
    assert.equal(cached.metadata.mimeType, "image/png");
  } finally {
    cleanTempDir(tempDir);
  }
});

// Test 15: GeminiImageProvider preserves metadata (realAi, provider, mimeType)
test("Test 15: GeminiImageProvider preserves metadata (realAi, provider, mimeType)", async () => {
  const tempDir = makeTempDir();
  try {
    const mockAiService = {
      generateImage: async () => ({
        buffer: Buffer.from("ai-image-bytes"),
        realAi: true,
        fallback: false,
        provider: "gemini",
        mimeType: "image/png",
        model: "imagen-3.0"
      })
    };

    const cache = new AssetCache({ cacheDir: tempDir });
    const provider = new GeminiImageProvider(mockAiService, cache);
    const result = await provider.generate({
      subject: "Bông hoa sen",
      prompt: "Bông hoa sen hồng nở trên mặt hồ"
    });

    assert.equal(result.realAi, true);
    assert.equal(result.fallback, false);
    assert.equal(result.provider, "gemini");
    assert.equal(result.mimeType, "image/png");
    assert.equal(result.provenanceKnown, true);
  } finally {
    cleanTempDir(tempDir);
  }
});

// Test 16: Yoga reporting: HeroImage image_left reports layoutProvider based on container; full_bleed reports 'legacy'
test("Test 16: Yoga reporting: HeroImage image_left reports layoutProvider based on container; full_bleed reports 'legacy'", () => {
  const hero = new HeroImageComponent();
  const context = {
    theme: {
      colors: {
        surface: "FFFFFF",
        surfaceElevated: "F8FAFC",
        primary: "2563EB",
        secondary: "3B82F6",
        textPrimary: "1E293B",
        textSecondary: "64748B"
      },
      typography: { headingFont: "Calibri", bodyFont: "Calibri" },
      radius: { medium: 0.16 }
    },
    grade: 1
  };

  const leftResult = hero.render({
    title: "Hero Left",
    content: { caption: "Chú thích" },
    visuals: [{ path: "test.png" }],
    variant: "image_left"
  }, context);

  // image_left derives box from Yoga child nodes, reports container's layoutProvider ("yoga" or "legacy")
  assert.ok(["yoga", "legacy"].includes(leftResult.layoutProvider));

  const fullBleedResult = hero.render({
    title: "Hero Full Bleed",
    content: { caption: "Full bleed" },
    visuals: [{ path: "test.png" }],
    variant: "full_bleed"
  }, context);

  // full_bleed uses fixed coordinates, must report "legacy"
  assert.equal(fullBleedResult.layoutProvider, "legacy");

  const floatingCardResult = hero.render({
    title: "Hero Floating Card",
    content: { caption: "Floating card" },
    visuals: [{ path: "test.png" }],
    variant: "floating_card"
  }, context);

  // floating_card uses manual coordinates, must report "legacy"
  assert.equal(floatingCardResult.layoutProvider, "legacy");
});

// Test 17: Vision review returns score: null, executed: false when AI service is unavailable
test("Test 17: Vision review returns score: null, executed: false when AI service is unavailable", async () => {
  const service = new VisionReviewService(null);
  const result = await service.reviewSlideImage("dummy.png", { slideNumber: 1 });

  assert.equal(result.executed, false);
  assert.equal(result.reason, "VISION_AI_UNAVAILABLE");
  assert.equal(result.score, null);
  assert.deepEqual(result.issues, []);
  assert.deepEqual(result.recommendations, []);
});

// Test 18: Vision review returns score: null, executed: false when AI service throws error
test("Test 18: Vision review returns score: null, executed: false when AI service throws error", async () => {
  const mockAiService = {
    callAi: async () => {
      throw new Error("Quota exceeded / Network timeout");
    }
  };
  const service = new VisionReviewService(mockAiService);
  const result = await service.reviewSlideImage("dummy.png", { slideNumber: 1 });

  assert.equal(result.executed, false);
  assert.equal(result.reason, "VISION_AI_ERROR");
  assert.equal(result.score, null);
  assert.ok(result.error.includes("Quota exceeded / Network timeout"));
});

// Test 19: isReusableV2Model returns true ONLY for version 2.0 and engineRevision 4
test("Test 19: isReusableV2Model returns true ONLY for version 2.0 and engineRevision 4", () => {
  const validModel = {
    version: DESIGN_ENGINE_MODEL_VERSION,
    engineRevision: DESIGN_ENGINE_REVISION
  };
  assert.equal(isReusableV2Model(validModel), true);

  // Missing revision
  assert.equal(isReusableV2Model({ version: "2.0" }), false);

  // Stale revision (e.g. revision 3)
  assert.equal(isReusableV2Model({ version: "2.0", engineRevision: 3 }), false);

  // Different version
  assert.equal(isReusableV2Model({ version: "1.0", engineRevision: 4 }), false);

  // Null/undefined
  assert.equal(isReusableV2Model(null), false);
  assert.equal(isReusableV2Model(undefined), false);
});

// Test 20: pptxExporter rebuilds model when engineRevision is stale (< 4) and respects DESIGN_ENGINE_V2_FALLBACK
test("Test 20: pptxExporter rebuilds model when engineRevision is stale (< 4) and respects DESIGN_ENGINE_V2_FALLBACK", async () => {
  const tempDir = makeTempDir();
  try {
    setDesignEngineV2Override(true);

    const mockDb = {
      getProject: () => ({ id: "proj-1", title: "Bài học thử nghiệm", grade: 1, subject: "Tiếng Việt" }),
      addArtifact: (pid, jid, type, fn, pth, rev) => "art-1"
    };

    const mockStorage = {
      getArtifactPath: (pid, fn) => path.join(tempDir, fn)
    };

    // Stale model with revision: 2
    const staleModel = {
      version: "2.0",
      engineRevision: 2,
      deckId: "proj-1",
      aspectRatio: "16:9",
      dimensions: { width: 10, height: 5.625 },
      slides: []
    };

    const deckRecord = {
      revision: 1,
      content: {
        v2Model: staleModel,
        slides: [
          {
            title: "Slide 1",
            elements: [{ type: "text", text: "Xin chào", x: 1, y: 1, w: 4, h: 2 }]
          }
        ]
      }
    };

    const result = await exportSlideDeckToPowerPoint("proj-1", deckRecord, mockStorage, mockDb);

    assert.equal(result.engineV2, true);
    assert.equal(result.modelRebuilt, true);
    assert.equal(result.modelRebuildReason, "STALE_ENGINE_REVISION");
    assert.equal(result.engineRevision, DESIGN_ENGINE_REVISION);

    // Verify DESIGN_ENGINE_V2_FALLBACK=false throws on failure
    process.env.DESIGN_ENGINE_V2_FALLBACK = "false";
    const invalidDeckRecord = {
      revision: 1,
      content: {
        slides: [
          {
            title: "Bad slide",
            slideId: "bad-slide-1",
            componentId: "quiz_4options",
            content: { question: "Câu hỏi thiếu?", options: [] }
          }
        ]
      }
    };

    let fallbackThrown = null;
    try {
      await exportSlideDeckToPowerPoint("proj-1", invalidDeckRecord, mockStorage, mockDb);
    } catch (err) {
      fallbackThrown = err;
    }

    assert.ok(fallbackThrown !== null);
    assert.ok(fallbackThrown.message.includes("[DesignEngineV2] Pipeline failed and fallback is disabled"));
  } finally {
    cleanTempDir(tempDir);
    delete process.env.DESIGN_ENGINE_V2_FALLBACK;
    setDesignEngineV2Override(null);
  }
});
