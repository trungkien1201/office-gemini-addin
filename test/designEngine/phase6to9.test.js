"use strict";

const test = require("node:test");
const assert = require("node:assert/strict");
const jszip = require("jszip");
const fs = require("fs");
const path = require("path");
const os = require("os");

const {
  getStableId,
  animationPlanner,
  buildPowerPointModel,
  renderPowerPointModelToPptx,
  designQa,
  autoFixSlide,
  asposeClient,
  themeRegistry
} = require("../../src/design-engine");

test("Phase 8: Morph Stable IDs - Semantic Consistency across Slides", (t) => {
  const id1 = getStableId({ semanticRole: "letter", conceptId: "n" });
  const id2 = getStableId({ semanticRole: "letter", conceptId: "n" });
  const idWord = getStableId({ semanticRole: "word", conceptId: "no" });

  assert.equal(id1, "!!letter-n");
  assert.equal(id2, "!!letter-n");
  assert.equal(id1, id2, "Same semantic object across slides must have identical stableId");
  assert.equal(idWord, "!!word-no");
});

test("Phase 8: Animation Planner - Pedagogical Intent Mapping", (t) => {
  const dummySlide = {
    elements: [
      { id: "wb-initial-text", stableId: "!!letter-n", type: "text" },
      { id: "wb-rhyme-text", stableId: "!!rhyme-o", type: "text" },
      { id: "wb-result-word", stableId: "!!word-no", type: "text" }
    ]
  };

  const plan = animationPlanner.planSlideAnimations(dummySlide, "BUILD_WORD");
  assert.equal(plan.length, 3);
  assert.equal(dummySlide.elements[0].animation.effect, "appear");
  assert.equal(dummySlide.elements[1].animation.effect, "appear");
  assert.equal(dummySlide.elements[2].animation.effect, "zoom");
});

test("Phase 6: PowerPoint Model & PptxGenRenderer with Morph & Timing Injection", async (t) => {
  const dummyModel = {
    version: "2.0",
    deckId: "deck-morph-test",
    aspectRatio: "16:9",
    dimensions: { width: 10.0, height: 5.625 },
    slides: [
      {
        id: "slide-1",
        slideNumber: 1,
        background: { color: "FFFFFF" },
        transition: { type: "fade", durationMs: 500 },
        elements: [
          {
            id: "char-n-1",
            stableId: "!!letter-n",
            type: "text",
            box: { x: 2.0, y: 2.0, width: 2.0, height: 1.5 },
            style: { fontSize: 60, bold: true },
            content: "n"
          }
        ]
      },
      {
        id: "slide-2",
        slideNumber: 2,
        background: { color: "FFFFFF" },
        transition: { type: "morph", durationMs: 700, morphOption: "byObject" },
        elements: [
          {
            id: "char-n-2",
            stableId: "!!letter-n",
            type: "text",
            box: { x: 5.0, y: 2.0, width: 2.0, height: 1.5 },
            style: { fontSize: 60, bold: true },
            content: "n",
            animation: { effect: "fade", trigger: "onClick" }
          }
        ]
      }
    ]
  };

  const renderRes = await renderPowerPointModelToPptx(dummyModel);
  assert.ok(renderRes.buffer && Buffer.isBuffer(renderRes.buffer));
  assert.equal(renderRes.slideCount, 2);

  // Inspect generated OpenXML inside ZIP
  const zip = await jszip.loadAsync(renderRes.buffer);

  // Slide 1 has !!letter-n in cNvPr
  const slide1Xml = await zip.file("ppt/slides/slide1.xml").async("text");
  assert.ok(slide1Xml.includes('name="!!letter-n"'), "Slide 1 must have shape name !!letter-n");

  // Slide 2 has Morph transition + p160 namespace + animation timing
  const slide2Xml = await zip.file("ppt/slides/slide2.xml").async("text");
  assert.ok(slide2Xml.includes('name="!!letter-n"'), "Slide 2 must have shape name !!letter-n");
  assert.ok(slide2Xml.includes('p160:morph option="byObject"'), "Slide 2 must contain p160:morph");
  assert.ok(slide2Xml.includes('<p:timing>'), "Slide 2 must contain <p:timing> animation block");
});

test("Phase 9: Design QA Engine - Detection of Geometry, Typography and Contrast Issues", (t) => {
  const flawedSlide = {
    id: "flawed-1",
    slideNumber: 1,
    background: { color: "FFFFFF" },
    elements: [
      {
        id: "overflow-el",
        type: "text",
        box: { x: 8.5, y: 1.0, width: 3.0, height: 1.0 }, // 8.5 + 3.0 = 11.5 > 10.0
        content: "Tràn lề"
      },
      {
        id: "tiny-font-el",
        type: "text",
        box: { x: 1.0, y: 2.0, width: 4.0, height: 1.0 },
        style: { fontSize: 12 }, // < 20pt for Grade 1
        content: "Chữ quá nhỏ không thể đọc từ xa"
      },
      {
        id: "low-contrast-el",
        type: "text",
        box: { x: 1.0, y: 3.5, width: 4.0, height: 1.0 },
        style: { fontSize: 24, fontColor: "FAFAFA" }, // White on White
        content: "Chữ quá mờ"
      }
    ]
  };

  const qa = designQa.runQaOnSlide(flawedSlide, 1);
  assert.equal(qa.passed, false, "QA must fail for flawed slide");
  assert.ok(qa.criticalCount >= 2, "Must catch out-of-bounds and font-too-small as critical issues");
  assert.ok(qa.score < 60, `Score must be penalized, got ${qa.score}`);

  const hasOverflow = qa.issues.some(i => i.type === "OUT_OF_BOUNDS_X");
  const hasTinyFont = qa.issues.some(i => i.type === "FONT_TOO_SMALL");
  const hasLowContrast = qa.issues.some(i => i.type === "LOW_CONTRAST");

  assert.ok(hasOverflow, "Must detect OUT_OF_BOUNDS_X");
  assert.ok(hasTinyFont, "Must detect FONT_TOO_SMALL");
  assert.ok(hasLowContrast, "Must detect LOW_CONTRAST");
});

test("Phase 9: AutoFix Engine - Automatically Repairs Out-of-bounds, Fonts and Contrast", (t) => {
  const flawedSlide = {
    id: "flawed-2",
    slideNumber: 1,
    background: { color: "FFFFFF" },
    elements: [
      {
        id: "overflow-el",
        type: "text",
        box: { x: 8.5, y: 1.0, width: 3.0, height: 1.0 },
        content: "Tràn lề"
      },
      {
        id: "tiny-font-el",
        type: "text",
        box: { x: 1.0, y: 2.0, width: 4.0, height: 1.0 },
        style: { fontSize: 12 },
        content: "Chữ nhỏ"
      },
      {
        id: "low-contrast-el",
        type: "text",
        box: { x: 1.0, y: 3.5, width: 4.0, height: 1.0 },
        style: { fontSize: 24, fontColor: "FAFAFA" },
        content: "Chữ mờ"
      }
    ]
  };

  const fixedResult = autoFixSlide(flawedSlide, 1, 2);
  assert.ok(fixedResult.rounds <= 2, "AutoFix must finish within 2 rounds");
  assert.equal(fixedResult.passed, true, "Slide should pass QA after autoFix");

  const fixedEl = fixedResult.fixedSlide.elements.find(e => e.id === "overflow-el");
  assert.ok(fixedEl.box.x + fixedEl.box.width <= 10.001, "Bounding box must be clamped within 10 inches");

  const fontEl = fixedResult.fixedSlide.elements.find(e => e.id === "tiny-font-el");
  assert.ok(fontEl.style.fontSize >= 20, "Font size must be raised to Grade 1 minimum (>=20pt)");
});

test("Phase 7: Aspose Client Guard - Offline Safety", async (t) => {
  const tmpFile = path.join(os.tmpdir(), "dummy_guard.pptx");
  fs.writeFileSync(tmpFile, Buffer.from("DUMMY_PPTX_DATA"));

  const res = await asposeClient.enhancePresentation({ pptxPath: tmpFile });
  assert.ok(res);
  assert.equal(res.success, true);
  assert.equal(res.enhanced, false, "Must gracefully indicate unenhanced fallback when service is offline");

  try { fs.unlinkSync(tmpFile); } catch (_) {}
});
