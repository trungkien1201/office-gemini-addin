"use strict";

const { test } = require("node:test");
const assert = require("node:assert/strict");
const {
  COMPONENT_VARIANTS,
  selectComponentVariant,
  computeLayoutDiversityScore
} = require("../../src/design-engine/layout/variantSelector");
const { HeroImageComponent } = require("../../src/design-engine/components/heroImage");
const { LetterDiscoveryComponent } = require("../../src/design-engine/components/letterDiscovery");
const { themeRegistry } = require("../../src/design-engine/theme/themeRegistry");

test("Phase I: Component Variants, Variant Selection & Layout Diversity Scoring", () => {
  // 1. Check declared variants for components
  assert.ok(COMPONENT_VARIANTS.HERO_IMAGE.includes("image_left"));
  assert.ok(COMPONENT_VARIANTS.HERO_IMAGE.includes("image_right"));
  assert.ok(COMPONENT_VARIANTS.LETTER_DISCOVERY.includes("visual_left"));
  assert.ok(COMPONENT_VARIANTS.LETTER_DISCOVERY.includes("visual_right"));
  assert.ok(COMPONENT_VARIANTS.VOCABULARY.includes("two_column"));
  assert.ok(COMPONENT_VARIANTS.COMPARE.includes("versus"));
  assert.ok(COMPONENT_VARIANTS.QUIZ.includes("large_choices"));

  // 2. Intelligent variant selection
  const heroNoVisual = selectComponentVariant({
    componentId: "HERO_IMAGE",
    content: { caption: "Short caption" },
    visuals: []
  });
  assert.equal(heroNoVisual, "centered_object");

  const heroWithVisualAndLongCaption = selectComponentVariant({
    componentId: "HERO_IMAGE",
    content: { caption: "Đây là một đoạn mô tả rất chi tiết về bức tranh sinh động trong sách giáo khoa dành cho học sinh." },
    visuals: [{ path: "mock.png" }]
  });
  assert.ok(["image_left", "image_right"].includes(heroWithVisualAndLongCaption));

  const ldAlt1 = selectComponentVariant({
    componentId: "LETTER_DISCOVERY",
    visuals: [{ path: "n.png" }],
    previousVariants: ["visual_left"]
  });
  assert.equal(ldAlt1, "visual_right");

  const quizLong = selectComponentVariant({
    componentId: "QUIZ",
    content: {
      question: "Câu hỏi?",
      options: ["Đáp án cực kỳ dài hơn 40 ký tự cần nhiều không gian hiển thị trên màn hình"]
    }
  });
  assert.equal(quizLong, "large_choices");

  // 3. Layout Diversity Score
  const diverseDeck = [
    { component: "HERO_IMAGE", variant: "contained" },
    { component: "LETTER_DISCOVERY", variant: "visual_left" },
    { component: "WORD_BUILD", variant: "horizontal" },
    { component: "VOCABULARY", variant: "two_column" },
    { component: "QUIZ", variant: "game_show" }
  ];
  const diverseScore = computeLayoutDiversityScore(diverseDeck);
  assert.equal(diverseScore, 100);

  const repetitiveDeck = [
    { component: "TWO_COLUMN", variant: "default" },
    { component: "TWO_COLUMN", variant: "default" },
    { component: "TWO_COLUMN", variant: "default" },
    { component: "TWO_COLUMN", variant: "default" }
  ];
  const repetitiveScore = computeLayoutDiversityScore(repetitiveDeck);
  assert.ok(repetitiveScore < 80, `Repetitive deck score should be penalized, got ${repetitiveScore}`);

  // 4. Render variant execution without errors and within bounding boxes
  const theme = themeRegistry.get("primary_playful");
  const heroComp = new HeroImageComponent();
  const resLeft = heroComp.renderLayout(
    {
      title: "Tranh minh họa",
      variant: "image_left",
      content: { caption: "Quan sát tranh và trả lời" },
      visuals: [{ path: "test.png" }]
    },
    { theme }
  );

  assert.ok(resLeft.elements.length >= 2);
  for (const el of resLeft.elements) {
    assert.ok(el.box.x >= 0 && el.box.x + el.box.width <= 10.0);
    assert.ok(el.box.y >= 0 && el.box.y + el.box.height <= 5.625);
  }

  const ldComp = new LetterDiscoveryComponent();
  const resRight = ldComp.renderLayout(
    {
      title: "Chữ n",
      variant: "visual_right",
      content: { letter: "n", keyword: "nơ" },
      visuals: [{ path: "no.png" }]
    },
    { theme }
  );

  assert.ok(resRight.elements.length >= 2);
  for (const el of resRight.elements) {
    assert.ok(el.box.x >= 0 && el.box.x + el.box.width <= 10.0);
    assert.ok(el.box.y >= 0 && el.box.y + el.box.height <= 5.625);
  }
});
