"use strict";

const test = require("node:test");
const assert = require("node:assert/strict");

const { autoFixSlide, autoFixDeck } = require("../../src/design-engine/qa/autoFix");
const { designQa } = require("../../src/design-engine/qa/designQa");

test("Phase 4: AutoFix NEVER destructively slices text with ellipsis", async (t) => {
  const originalLongText = [
    "Dòng 1: Giới thiệu bài học ngữ âm Tiếng Việt",
    "Dòng 2: Phân tích âm đầu n và vần a",
    "Dòng 3: Nhận diện chữ cái qua tranh minh họa",
    "Dòng 4: Luyện tập ghép vần với dấu thanh",
    "Dòng 5: Đọc câu ứng dụng thực tế",
    "Dòng 6: Hướng dẫn viết đúng quy trình",
    "Dòng 7: Củng cố và mở rộng từ vựng",
    "Dòng 8: Dặn dò bài tập về nhà",
    "Dòng 9: Nhắc nhở chuẩn bị bài sau",
    "Dòng 10: Tự đánh giá cuối tiết học"
  ].join("\n");

  const slideWithOverflow = {
    id: "slide-test-overflow",
    slideNumber: 1,
    elements: [
      {
        id: "text-content",
        type: "text",
        contentPriority: "required",
        box: { x: 1.0, y: 1.0, width: 6.0, height: 2.0 },
        style: {
          fontSize: 26,
          lineSpacing: 1.3,
          margin: 0.2,
          fontColor: "0F172A"
        },
        content: originalLongText
      }
    ]
  };

  const fixRes = autoFixSlide(slideWithOverflow, 1, 2);
  const fixedEl = fixRes.fixedSlide.elements.find(e => e.id === "text-content");

  assert.ok(fixedEl, "Fixed element must exist");
  assert.equal(fixedEl.content, originalLongText, "Text content must NEVER be truncated or sliced with ellipsis");
  assert.ok(!fixedEl.content.endsWith("..."), "Text content must not end with '...'");
  assert.ok(fixedEl.style.fontSize <= 24, "Font size should be stepped down safely");
  assert.equal(fixedEl.style.margin, 0, "Extra margin should be zeroed out");
  assert.equal(fixedEl.style.lineSpacing, 1.0, "Line spacing should be tightened");
  assert.equal(fixRes.fixedSlide.splitRecommended, true, "Slide should recommend splitting instead of deleting text");
});

test("Phase 4: Component-specific visual ratio targets in DesignQA", async (t) => {
  // 1. HERO_IMAGE with small visual area
  const slideHeroSmall = {
    id: "hero-slide-1",
    slideNumber: 1,
    elements: [
      {
        id: "hero-img-element",
        type: "image",
        box: { x: 2.0, y: 2.0, width: 2.0, height: 1.5 } // area = 3.0 / 56.25 = 0.053 (below 0.35)
      }
    ]
  };

  const qaHeroSmall = designQa.runQaOnSlide(slideHeroSmall, 1);
  const heroIssue = qaHeroSmall.issues.find(i => i.type === "LOW_VISUAL_RATIO");
  assert.ok(heroIssue, "HERO_IMAGE below 0.35 visual ratio should trigger LOW_VISUAL_RATIO");
  assert.ok(heroIssue.message.includes("HERO_IMAGE"), "Message should mention HERO_IMAGE");

  // 2. HERO_IMAGE with adequate visual area
  const slideHeroAdequate = {
    id: "hero-slide-2",
    slideNumber: 1,
    elements: [
      {
        id: "hero-img-element",
        type: "image",
        box: { x: 1.0, y: 1.0, width: 7.0, height: 3.5 } // area = 24.5 / 56.25 = 0.435 (> 0.35)
      }
    ]
  };

  const qaHeroAdequate = designQa.runQaOnSlide(slideHeroAdequate, 1);
  const noHeroIssue = qaHeroAdequate.issues.find(i => i.type === "LOW_VISUAL_RATIO");
  assert.equal(noHeroIssue, undefined, "Adequate HERO_IMAGE should not trigger LOW_VISUAL_RATIO");
});

test("Phase 4: Deck QA computes layoutDiversityScore", async (t) => {
  const mockDeck = {
    version: "2.0",
    deckId: "deck-div-test",
    slides: [
      { id: "s1", slideNumber: 1, component: "HERO_IMAGE", variant: "contained", elements: [{ id: "hero-1", type: "image", box: { x: 1, y: 1, width: 7, height: 3.5 } }] },
      { id: "s2", slideNumber: 2, component: "THREE_CARDS", variant: "equal_cards", elements: [{ id: "three-card-1", type: "shape", box: { x: 1, y: 1, width: 2, height: 3 } }] },
      { id: "s3", slideNumber: 3, component: "VOCABULARY", variant: "word_cards", elements: [{ id: "vocab-1", type: "shape", box: { x: 1, y: 1, width: 3, height: 3 } }] }
    ]
  };

  const deckQa = designQa.runQaOnDeck(mockDeck, 1);
  assert.ok(typeof deckQa.layoutDiversityScore === "number", "Deck QA must report layoutDiversityScore");
  assert.ok(deckQa.layoutDiversityScore >= 80, "Diverse deck should have high diversity score");
});
