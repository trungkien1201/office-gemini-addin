"use strict";

const test = require("node:test");
const assert = require("node:assert/strict");

const {
  isInsideSlide,
  layoutEngine,
  themeRegistry,
  componentRegistry,
  LetterDiscoveryComponent,
  WordBuildComponent,
  Quiz4OptionsComponent,
  VocabularyComponent,
  CompareComponent,
  Process3StepComponent,
  ThreeCardsComponent,
  ImageGridComponent,
  SummaryComponent,
  HomeworkComponent
} = require("../../src/design-engine");

test("Phase 4: Component Registry has all 15 Educational Components", (t) => {
  const expectedComponents = [
    "HERO_KEYWORD",
    "HERO_IMAGE",
    "IMAGE_LEFT",
    "IMAGE_RIGHT",
    "TWO_COLUMN",
    "LETTER_DISCOVERY",
    "WORD_BUILD",
    "QUIZ_4_OPTIONS",
    "VOCABULARY",
    "COMPARE",
    "PROCESS_3_STEP",
    "THREE_CARDS",
    "IMAGE_GRID",
    "SUMMARY",
    "HOMEWORK"
  ];

  for (const compId of expectedComponents) {
    assert.ok(componentRegistry.has(compId), `Component ${compId} must be registered in ComponentRegistry`);
  }
  assert.equal(componentRegistry.list().length, 15);
});

test("Phase 4: LETTER_DISCOVERY - Semantic Phonics & Stable IDs", (t) => {
  const comp = componentRegistry.get("LETTER_DISCOVERY");
  const theme = themeRegistry.get("PRIMARY_PLAYFUL");

  const layout = layoutEngine.layoutComponent(comp, {
    title: "Làm quen với âm n",
    content: {
      keyword: "n",
      example: "nơ",
      supportingText: "n + ơ = nơ"
    }
  }, { theme, grade: 1 });

  assert.ok(layout.elements.length >= 5);

  // Check lowercase letter element
  const lowerEl = layout.elements.find(e => e.id === "ld-letter-lower");
  assert.ok(lowerEl);
  assert.equal(lowerEl.content, "n");
  assert.equal(lowerEl.stableId, "!!letter-n");
  assert.equal(lowerEl.style.fontSize, 64);

  // Check formula banner
  const formulaEl = layout.elements.find(e => e.id === "ld-formula-text");
  assert.ok(formulaEl);
  assert.equal(formulaEl.content, "n + ơ = nơ");

  // Check bounds
  for (const el of layout.elements) {
    assert.ok(isInsideSlide(el.box), `Element ${el.id} must be inside slide`);
  }
});

test("Phase 4: WORD_BUILD - Semantic Assembly & Morph Continuity", (t) => {
  const comp = componentRegistry.get("WORD_BUILD");
  const theme = themeRegistry.get("PRIMARY_PLAYFUL");

  const layout = layoutEngine.layoutComponent(comp, {
    title: "Luyện đọc ghép tiếng",
    content: {
      initial: "n",
      rhyme: "ơ",
      result: "nơ",
      meaning: "Cài nơ lên áo"
    }
  }, { theme, grade: 1 });

  assert.ok(layout.elements.length >= 7);

  // Check initial sound stableId matches letter-n from LETTER_DISCOVERY!
  const initEl = layout.elements.find(e => e.id === "wb-initial-text");
  assert.ok(initEl);
  assert.equal(initEl.content, "n");
  assert.equal(initEl.stableId, "!!letter-n", "Stable ID must match !!letter-n for Morph transition");

  // Check result word
  const resEl = layout.elements.find(e => e.id === "wb-result-word");
  assert.ok(resEl);
  assert.equal(resEl.content, "nơ");
  assert.equal(resEl.stableId, "!!word-nơ");

  // Check bounds
  for (const el of layout.elements) {
    assert.ok(isInsideSlide(el.box), `Element ${el.id} must be inside slide`);
  }
});

test("Phase 4: QUIZ_4_OPTIONS - 2x2 Grid & Option Badges", (t) => {
  const comp = componentRegistry.get("QUIZ_4_OPTIONS");
  const theme = themeRegistry.get("PRIMARY_PLAYFUL");

  const layout = layoutEngine.layoutComponent(comp, {
    title: "Câu hỏi nhanh",
    content: {
      question: "Tiếng nào sau đây có chứa âm n?",
      options: ["Quả na", "Bông hoa", "Con mèo", "Cái bàn"],
      correctAnswerIndex: 0
    }
  }, { theme, grade: 1 });

  // Question + 4 options (each option has bg, badge, text)
  assert.ok(layout.elements.length >= 13);

  for (const el of layout.elements) {
    assert.ok(isInsideSlide(el.box), `Element ${el.id} must be inside slide`);
  }
});

test("Phase 4: 100% Geometry In-Bounds Test for All 10 New Education Components", (t) => {
  const theme = themeRegistry.get("PRIMARY_PLAYFUL");
  const context = { theme, grade: 1, subject: "Tiếng Việt" };

  const components = [
    new LetterDiscoveryComponent(),
    new WordBuildComponent(),
    new Quiz4OptionsComponent(),
    new VocabularyComponent(),
    new CompareComponent(),
    new Process3StepComponent(),
    new ThreeCardsComponent(),
    new ImageGridComponent(),
    new SummaryComponent(),
    new HomeworkComponent()
  ];

  for (const comp of components) {
    const layout = layoutEngine.layoutComponent(comp, {
      title: `Tiêu đề kiểm thử: ${comp.name}`,
      content: {
        keyword: "n",
        initial: "n",
        rhyme: "ơ",
        result: "nơ",
        question: "Câu hỏi kiểm tra",
        options: ["A", "B", "C", "D"],
        items: [{ title: "Mục 1", text: "Nội dung 1" }, { title: "Mục 2", text: "Nội dung 2" }, { title: "Mục 3", text: "Nội dung 3" }]
      }
    }, context);

    assert.ok(layout.elements.length > 0, `Component ${comp.id} produced no elements`);

    for (const el of layout.elements) {
      assert.ok(el.box, `Element ${el.id} in ${comp.id} missing box`);
      const { x, y, width, height } = el.box;

      assert.ok(x >= 0, `${comp.id} element ${el.id} negative x`);
      assert.ok(y >= 0, `${comp.id} element ${el.id} negative y`);
      assert.ok(width > 0, `${comp.id} element ${el.id} zero width`);
      assert.ok(height > 0, `${comp.id} element ${el.id} zero height`);

      const right = Number((x + width).toFixed(3));
      const bottom = Number((y + height).toFixed(3));

      assert.ok(right <= 10.001, `${comp.id} element ${el.id} exceeds width: ${right} > 10.0`);
      assert.ok(bottom <= 5.626, `${comp.id} element ${el.id} exceeds height: ${bottom} > 5.625`);
      assert.ok(isInsideSlide(el.box), `${comp.id} element ${el.id} outside slide`);
    }
  }
});
