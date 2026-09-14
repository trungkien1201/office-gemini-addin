"use strict";

const { test } = require("node:test");
const assert = require("node:assert/strict");
const {
  VisionReviewSchema,
  DesignFixTranslator,
  VisionReviewService
} = require("../../src/design-engine/qa/visionReview");

test("Phase M: Vision Review Pipeline, Structured Schema & DesignFixTranslator", async () => {
  // 1. Validate VisionReviewSchema
  const validReviewJson = {
    score: 8.8,
    readability: 9.0,
    hierarchy: 8.5,
    balance: 8.5,
    visualQuality: 9.0,
    ageAppropriateness: 9.0,
    issues: [
      { type: "LOW_VISUAL_RATIO", severity: "medium", description: "Visual image could be slightly larger" }
    ],
    recommendations: [
      { action: "INCREASE_VISUAL_EMPHASIS", target: "hero-visual" }
    ]
  };

  const parsed = VisionReviewSchema.parse(validReviewJson);
  assert.equal(parsed.score, 8.8);
  assert.equal(parsed.recommendations[0].action, "INCREASE_VISUAL_EMPHASIS");

  // 2. Test DesignFixTranslator (never lets AI output raw coordinates)
  const trans1 = DesignFixTranslator.translateAction({ action: "INCREASE_VISUAL_EMPHASIS" });
  assert.equal(trans1.type, "LOW_VISUAL_RATIO");
  assert.equal(trans1.action, "INCREASE_VISUAL_EMPHASIS");

  const trans2 = DesignFixTranslator.translateAction({ action: "REDUCE_TEXT_DENSITY" });
  assert.equal(trans2.type, "TOO_DENSE");

  // Test deterministic AutoFix application on slide
  const mockSlide = {
    id: "slide-test",
    elements: [
      {
        id: "hero-visual",
        type: "image",
        box: { x: 1.0, y: 1.0, width: 4.0, height: 2.5 }
      }
    ]
  };

  const fixRes = DesignFixTranslator.applyRecommendation(mockSlide, { action: "INCREASE_VISUAL_EMPHASIS", target: "hero-visual" }, 1);
  assert.ok(fixRes.fixedSlide.elements[0].box.width >= 4.0, "Visual box width should be enlarged or clamped");
  assert.ok(fixRes.fixedSlide.elements[0].box.x + fixRes.fixedSlide.elements[0].box.width <= 10.0);

  // 3. Test Integrated Vision Pipeline
  const mockAiService = {
    callAi: async () => JSON.stringify({
      score: 8.5,
      readability: 9,
      hierarchy: 8.5,
      balance: 8.5,
      visualQuality: 8.5,
      ageAppropriateness: 9,
      issues: [],
      recommendations: []
    })
  };
  const visionService = new VisionReviewService(mockAiService);

  // Flag disabled: pipeline skipped gracefully
  process.env.ENABLE_VISION_QA = "false";
  const disabledRes = await visionService.runPipeline({ pptxPath: "dummy.pptx", slides: [mockSlide] });
  assert.equal(disabledRes.pipelineExecuted, false);

  // Flag enabled: pipeline executes with deterministic reviews
  process.env.ENABLE_VISION_QA = "true";
  const enabledRes = await visionService.runPipeline({
    pptxPath: "dummy.pptx",
    slides: [mockSlide],
    grade: 1
  });
  assert.equal(enabledRes.pipelineExecuted, true);
  assert.equal(enabledRes.slides.length, 1);
  assert.ok(enabledRes.reviews[0].score >= 8.0);

  delete process.env.ENABLE_VISION_QA;
});
