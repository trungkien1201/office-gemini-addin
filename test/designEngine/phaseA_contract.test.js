"use strict";

const test = require("node:test");
const assert = require("node:assert/strict");

const { componentRegistry } = require("../../src/design-engine/components/registry");
const schemas = require("../../src/design-engine/schema/componentContentSchemas");

test("Phase A: Every registered component declares contentSchema and normalizer", (t) => {
  const components = componentRegistry.list();
  assert.ok(components.length >= 15, `Expected at least 15 components, found ${components.length}`);

  for (const comp of components) {
    assert.ok(comp.id, "Component must have an id");
    assert.ok(comp.description, `Component ${comp.id} must have a description`);
    assert.ok(Array.isArray(comp.supportedPurposes) && comp.supportedPurposes.length > 0, `Component ${comp.id} must have supportedPurposes`);
    assert.ok(Array.isArray(comp.variants) && comp.variants.length > 0, `Component ${comp.id} must have variants`);
    assert.ok(comp.contentSchema, `Component ${comp.id} must have contentSchema`);
    assert.equal(typeof comp.normalizeContent, "function", `Component ${comp.id} must have normalizeContent function`);
    assert.equal(typeof comp.render, "function", `Component ${comp.id} must have render method`);
  }
});

test("Phase A: VOCABULARY - Contract, Validation & Legacy Alias Normalization", (t) => {
  // 1. Valid fixture passes
  const valid = {
    items: [
      { word: "nơ", meaning: "Dải ruy băng cài tóc", example: "Bé cài nơ đỏ rất xinh." },
      { word: "ca nô", meaning: "Thuyền máy lướt sóng", example: "Đi ca nô ngắm biển." }
    ]
  };
  const valRes = componentRegistry.validateComponentContent("VOCABULARY", valid);
  assert.equal(valRes.valid, true);

  // 2. Legacy alias: content.words instead of content.items
  const legacyWords = {
    words: [
      { word: "hoa sen", meaning: "Quốc hoa Việt Nam", pinyin: "h-oa s-en" },
      { word: "hoa đào", meaning: "Hoa ngày Tết miền Bắc", pinyin: "h-oa đ-ao" }
    ]
  };
  const normRes = componentRegistry.validateComponentContent("VOCABULARY", legacyWords);
  assert.equal(normRes.valid, true);
  assert.equal(normRes.data.items.length, 2);
  assert.equal(normRes.data.items[0].word, "hoa sen");
  assert.equal(normRes.data.items[0].example, "h-oa s-en", "Must preserve pinyin in example without loss");
  assert.equal(normRes.data.items[1].word, "hoa đào");

  // 3. Raw text lines fallback without loss
  const rawText = { rawText: "từ một\ntừ hai" };
  const rawRes = componentRegistry.normalizeComponentContent("VOCABULARY", rawText);
  assert.equal(rawRes.items.length, 2);
  assert.equal(rawRes.items[0].word, "từ một");
});

test("Phase A: PROCESS_3_STEP - Contract, Validation & Legacy Alias Normalization", (t) => {
  // 1. Valid fixture
  const valid = {
    steps: [
      { title: "Bước 1", description: "Chuẩn bị dụng cụ" },
      { title: "Bước 2", description: "Tiến hành thí nghiệm" },
      { title: "Bước 3", description: "Ghi chép kết quả" }
    ]
  };
  const valRes = componentRegistry.validateComponentContent("PROCESS_3_STEP", valid);
  assert.equal(valRes.valid, true);

  // 2. Legacy alias: step1Title, step1Desc, step2Title, etc.
  const legacy = {
    step1Title: "Viết nét móc xuôi",
    step1Desc: "Đặt bút từ đường kẻ 2",
    step2Title: "Viết nét móc hai đầu",
    step2Desc: "Rê bút lên đường kẻ 2",
    step3Title: "Dừng bút",
    step3Desc: "Dừng ở đường kẻ 2"
  };
  const normRes = componentRegistry.validateComponentContent("PROCESS_3_STEP", legacy);
  assert.equal(normRes.valid, true);
  assert.equal(normRes.data.steps.length, 3);
  assert.equal(normRes.data.steps[0].title, "Viết nét móc xuôi");
  assert.equal(normRes.data.steps[0].description, "Đặt bút từ đường kẻ 2");
  assert.equal(normRes.data.steps[2].title, "Dừng bút");
});

test("Phase A: QUIZ_4_OPTIONS - Contract, Validation & Legacy Options Normalization", (t) => {
  // Legacy options + correctAnswerIndex
  const legacyQuiz = {
    question: "Hình ảnh nào có tên chứa âm nh?",
    options: ["Quả na", "Chiếc nơ", "Ngôi nhà", "Ca nô"],
    correctAnswerIndex: 2
  };
  const valRes = componentRegistry.validateComponentContent("QUIZ_4_OPTIONS", legacyQuiz);
  assert.equal(valRes.valid, true);
  assert.equal(valRes.data.answers.length, 4);
  assert.equal(valRes.data.answers[2].text, "Ngôi nhà");
  assert.equal(valRes.data.answers[2].correct, true);
  assert.equal(valRes.data.answers[0].correct, false);
});

test("Phase A: LETTER_DISCOVERY and WORD_BUILD - Contract & Normalization", (t) => {
  // Letter discovery
  const ldInput = {
    keyword: "n",
    example: "nơ",
    supportingText: "n + ơ = nơ"
  };
  const ldNorm = componentRegistry.normalizeComponentContent("LETTER_DISCOVERY", ldInput);
  assert.equal(ldNorm.letter, "n");
  assert.equal(ldNorm.keyword, "nơ");
  assert.equal(ldNorm.composition, "n + ơ = nơ");

  // Word build
  const wbInput = {
    initial: "nh",
    rhyme: "à",
    result: "nhà",
    meaning: "Ngôi nhà thân thương"
  };
  const wbNorm = componentRegistry.normalizeComponentContent("WORD_BUILD", wbInput);
  assert.deepEqual(wbNorm.parts, ["nh", "à"]);
  assert.equal(wbNorm.result, "nhà");
  assert.equal(wbNorm.annotation, "Ngôi nhà thân thương");
});

test("Phase A: THREE_CARDS - Objectives Normalization Preserves Factual Content", (t) => {
  // Array of objectives
  const objectivesInput = {
    objectives: [
      "Nhận biết âm n và nh",
      "Đọc đúng từ ngữ nơ, nhà",
      "Viết đúng chữ n, nh"
    ]
  };
  const normRes = componentRegistry.normalizeComponentContent("THREE_CARDS", objectivesInput);
  assert.equal(normRes.cards.length, 3);
  assert.equal(normRes.cards[0].title, "Kiến thức");
  assert.equal(normRes.cards[0].desc, "Nhận biết âm n và nh");
  assert.equal(normRes.cards[1].desc, "Đọc đúng từ ngữ nơ, nhà");
  assert.equal(normRes.cards[2].desc, "Viết đúng chữ n, nh");
});

test("Phase A: Prompt Definition Generator includes Content Schemas for Storyboard AI", (t) => {
  const promptDef = componentRegistry.getComponentPromptDefinition();
  assert.ok(typeof promptDef === "string");
  assert.ok(promptDef.includes("COMPONENT: VOCABULARY"));
  assert.ok(promptDef.includes("COMPONENT: PROCESS_3_STEP"));
  assert.ok(promptDef.includes("COMPONENT: QUIZ_4_OPTIONS"));
  assert.ok(promptDef.includes("COMPONENT: LETTER_DISCOVERY"));
  assert.ok(promptDef.includes("COMPONENT: WORD_BUILD"));
  assert.ok(promptDef.includes("Content Input Schema:"));
});
