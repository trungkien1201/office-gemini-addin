"use strict";

const { test } = require("node:test");
const assert = require("node:assert/strict");
const { designQa } = require("../../src/design-engine/qa/designQa");
const { autoFixSlide } = require("../../src/design-engine/qa/autoFix");

test("Phase L: Score-based QA Gate (>=85 for Grade 1) and Strategic AutoFix", () => {
  // 1. Pristine Slide -> Should score >= 90 and be EXCELLENT
  const pristineSlide = {
    id: "slide-pristine",
    elements: [
      {
        id: "title",
        type: "text",
        box: { x: 0.8, y: 0.5, width: 8.4, height: 0.8 },
        style: { fontSize: 36, fontColor: "111827" },
        content: "Bài 19: n - nh"
      },
      {
        id: "hero-visual",
        type: "image",
        box: { x: 0.8, y: 1.5, width: 8.4, height: 3.4 },
        imagePath: "test.png"
      }
    ]
  };

  const pristineQa = designQa.runQaOnSlide(pristineSlide, 1);
  assert.equal(pristineQa.passed, true);
  assert.ok(pristineQa.score >= 90);
  assert.equal(pristineQa.status, "EXCELLENT");
  assert.equal(pristineQa.criticalCount, 0);

  // 2. Slide with severe issues: out of bounds & small font (14pt) for Grade 1
  const badSlide = {
    id: "slide-bad",
    elements: [
      {
        id: "overflow-text",
        type: "text",
        box: { x: 9.5, y: 5.0, width: 2.0, height: 1.5 }, // Out of bounds
        style: { fontSize: 14, fontColor: "E5E7EB" }, // Too small & low contrast on white
        content: "Nội dung chữ nhỏ và tràn slide"
      }
    ]
  };

  const badQa = designQa.runQaOnSlide(badSlide, 1);
  assert.equal(badQa.passed, false);
  assert.ok(badQa.score < 85);
  assert.ok(badQa.criticalCount > 0);
  assert.ok(["NEEDS_FIX", "FAIL"].includes(badQa.status));

  // 3. AutoFix execution
  const fixRes = autoFixSlide(badSlide, 1, 2);
  assert.ok(fixRes.rounds >= 1);
  assert.equal(fixRes.passed, true);
  assert.ok(fixRes.score >= 85);

  // Check repaired element properties
  const fixedEl = fixRes.fixedSlide.elements[0];
  assert.ok(fixedEl.box.x + fixedEl.box.width <= 10.0, "Clamped inside slide width");
  assert.ok(fixedEl.box.y + fixedEl.box.height <= 5.625, "Clamped inside slide height");
  assert.ok(fixedEl.style.fontSize >= 22, "Font size restored to Grade 1 hardMin >= 22 pt");
});
