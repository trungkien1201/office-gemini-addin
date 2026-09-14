"use strict";

const { test } = require("node:test");
const assert = require("node:assert/strict");
const { AnimationPlanner, animationPlanner, SUPPORTED_INTENTS } = require("../../src/design-engine/animation/animationPlanner");
const { buildPowerPointModel } = require("../../src/design-engine/powerpoint/powerpointModel");
const { getStableId } = require("../../src/design-engine/animation/stableId");

test("Phase J: Central Animation Planner integration with semantic target IDs & Morph continuity", async () => {
  // 1. Check supported intents
  assert.equal(SUPPORTED_INTENTS.length, 11);
  assert.ok(SUPPORTED_INTENTS.includes("BUILD_WORD"));
  assert.ok(SUPPORTED_INTENTS.includes("QUIZ_REVEAL"));
  assert.ok(SUPPORTED_INTENTS.includes("STEP_BY_STEP"));
  assert.ok(SUPPORTED_INTENTS.includes("COMPARE"));
  assert.ok(SUPPORTED_INTENTS.includes("HIGHLIGHT"));
  assert.ok(SUPPORTED_INTENTS.includes("TRANSFORM"));

  // 2. Test planSlideAnimations for BUILD_WORD
  const mockWordBuildSlide = {
    elements: [
      { id: "wb-initial", stableId: "!!letter-n", type: "shape" },
      { id: "wb-operator", type: "shape" },
      { id: "wb-rhyme", stableId: "!!letter-o", type: "shape" },
      { id: "wb-result", stableId: "!!word-no", type: "shape" }
    ]
  };

  const plan = animationPlanner.planSlideAnimations(mockWordBuildSlide, "BUILD_WORD");
  assert.equal(plan.length, 4);
  assert.equal(plan[0].targetId, "wb-initial");
  assert.equal(plan[1].targetId, "wb-operator");
  assert.equal(plan[2].targetId, "wb-rhyme");
  assert.equal(plan[3].targetId, "wb-result");
  assert.equal(plan[3].effect, "zoom"); // emphasis

  // Verify elements in slideModel were assigned animation
  assert.equal(mockWordBuildSlide.elements[0].animation.effect, "appear");
  assert.equal(mockWordBuildSlide.elements[3].animation.effect, "zoom");

  // 3. Test Morph Stable ID Generation
  const id1 = getStableId({ semanticRole: "letter", conceptId: "n" });
  assert.equal(id1, "!!letter-n");
  const id2 = getStableId({ semanticRole: "word", conceptId: "no" });
  assert.equal(id2, "!!word-no");

  // 4. Test Integration inside buildPowerPointModel
  const deckIntent = {
    deckId: "deck-anim-test",
    theme: "PRIMARY_PLAYFUL",
    slides: [
      {
        slideId: "slide-01",
        slideNumber: 1,
        purpose: "introduce_letter",
        title: "Làm quen âm n",
        animationIntent: "REVEAL",
        content: { letter: "n", keyword: "nơ" }
      },
      {
        slideId: "slide-02",
        slideNumber: 2,
        purpose: "build_word",
        title: "Ghép tiếng nơ",
        animationIntent: "BUILD_WORD",
        content: { parts: ["n", "ơ"], result: "nơ" }
      }
    ]
  };

  const model = await buildPowerPointModel({ deckIntent });
  assert.equal(model.slides.length, 2);

  // Slide 2 has BUILD_WORD animation intent -> Morph transition and planned animations
  const slide2 = model.slides[1];
  assert.equal(slide2.transition.type, "morph");
  assert.ok(slide2.animationPlan.length >= 2, "Slide 2 should have planned animations");
  assert.ok(slide2.animationPlan.some(p => p.effect === "zoom" || p.effect === "appear"));
});
