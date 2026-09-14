"use strict";

const test = require("node:test");
const assert = require("node:assert/strict");

const {
  StoryboardService,
  storyboardService,
  buildStoryboardSystemInstruction,
  buildStoryboardPrompt,
  buildRepairPrompt,
  extractJsonBlock,
  sanitizeAndValidateDeckIntent
} = require("../../src/design-engine");

test("Phase 5: Storyboard Prompt Engineering", (t) => {
  const sysInst = buildStoryboardSystemInstruction();
  assert.ok(sysInst.includes("TUYỆT ĐỐI KHÔNG"));
  assert.ok(sysInst.includes("tọa độ x, y, width, height hoặc pixel"));
  assert.ok(sysInst.includes("JSON"));

  const samplePlan = {
    topic: "Bài 19: n - nh",
    subject: "Tiếng Việt",
    grade: "1",
    activities: [{ name: "1. Khởi động" }]
  };

  const prompt = buildStoryboardPrompt(samplePlan, { id: "p1", title: "Bài 19: n - nh", grade: 1, subject: "Tiếng Việt" });
  assert.ok(prompt.includes("LETTER_DISCOVERY"));
  assert.ok(prompt.includes("WORD_BUILD"));
  assert.ok(prompt.includes("QUIZ_4_OPTIONS"));
  assert.ok(prompt.includes("deckId"));
});

test("Phase 5: JSON Response Parser & Intent Validation", (t) => {
  const rawMarkdown = `
Một vài lời dẫn trước...
\`\`\`json
{
  "deckId": "deck-test",
  "topic": "Bài 19: n - nh",
  "subject": "Tiếng Việt",
  "grade": 1,
  "theme": "PRIMARY_PLAYFUL",
  "slides": [
    {
      "slideId": "s1",
      "slideNumber": 1,
      "purpose": "introduce_letter",
      "title": "Làm quen với âm n",
      "content": { "keyword": "n" },
      "visualIntent": { "type": "illustration", "subject": "cái nơ" },
      "designIntent": { "component": "LETTER_DISCOVERY" }
    }
  ]
}
\`\`\`
Lời kết...`;

  const parsed = extractJsonBlock(rawMarkdown);
  assert.equal(parsed.deckId, "deck-test");

  const validated = sanitizeAndValidateDeckIntent(parsed);
  assert.equal(validated.slides.length, 1);
  assert.equal(validated.slides[0].designIntent.component, "LETTER_DISCOVERY");
});

test("Phase 5: StoryboardService - Success, Repair Retry & Deterministic Fallback", async (t) => {
  const samplePlan = {
    topic: "Bài 19: n - nh",
    subject: "Tiếng Việt",
    grade: "1",
    objectives: {
      knowledge: ["Nhận biết âm n và chữ n"],
      skills: ["Đọc và ghép tiếng nơ"],
      qualities: ["Chăm chỉ học tập"]
    },
    activities: [
      { name: "1. Khởi động", teacherActivity: "Hát bài hát vui nhộn", studentActivity: "Hát đồng thanh" },
      { name: "2. Khám phá & Hình thành kiến thức", teacherActivity: "Dạy âm n và chữ n", studentActivity: "Tập đọc âm n" },
      { name: "3. Luyện tập", teacherActivity: "Câu hỏi nhận diện âm n", studentActivity: "Chọn đáp án" },
      { name: "4. Vận dụng", teacherActivity: "Tìm đồ vật có âm n", studentActivity: "Kể tên đồ vật" }
    ]
  };

  const project = { id: "proj-19", title: "Bài 19: n - nh", grade: 1, subject: "Tiếng Việt" };

  // 1. Success Case
  const mockAiSuccess = {
    async callAi() {
      return JSON.stringify({
        deckId: "proj-19",
        topic: "Bài 19: n - nh",
        subject: "Tiếng Việt",
        grade: 1,
        slides: [
          {
            slideId: "s1",
            slideNumber: 1,
            purpose: "title",
            title: "Bài 19: n - nh",
            designIntent: { component: "HERO_KEYWORD" }
          }
        ]
      });
    }
  };

  const serviceSuccess = new StoryboardService(mockAiSuccess);
  const deckSuccess = await serviceSuccess.generateStoryboard(samplePlan, project);
  assert.equal(deckSuccess.slides.length, 1);
  assert.equal(deckSuccess.slides[0].title, "Bài 19: n - nh");

  // 2. Repair Retry Case (First call returns corrupted JSON, second call returns valid JSON)
  let callCount = 0;
  const mockAiRetry = {
    async callAi() {
      callCount++;
      if (callCount === 1) {
        return "CORRUPTED { broken json...";
      }
      return JSON.stringify({
        deckId: "proj-19",
        topic: "Bài 19: n - nh",
        subject: "Tiếng Việt",
        grade: 1,
        slides: [
          {
            slideId: "s1",
            slideNumber: 1,
            purpose: "title",
            title: "Bài 19: n - nh",
            designIntent: { component: "HERO_KEYWORD" }
          }
        ]
      });
    }
  };

  const serviceRetry = new StoryboardService(mockAiRetry);
  const deckRetry = await serviceRetry.generateStoryboard(samplePlan, project);
  assert.equal(callCount, 2, "Must retry exactly once with repair prompt");
  assert.equal(deckRetry.slides.length, 1);

  // 3. Fallback Case (AI totally fails -> deterministic generator ensures deck never crashes)
  const mockAiCrash = {
    async callAi() {
      throw new Error("API rate limit exceeded");
    }
  };

  const serviceCrash = new StoryboardService(mockAiCrash);
  const deckFallback = await serviceCrash.generateStoryboard(samplePlan, project);

  assert.ok(deckFallback);
  assert.ok(deckFallback.slides.length >= 6, "Deterministic fallback must generate complete educational deck");

  // Check that Tiếng Việt 1 Bài 19 produces LETTER_DISCOVERY and WORD_BUILD
  const letterSlide = deckFallback.slides.find(s => s.designIntent.component === "LETTER_DISCOVERY");
  assert.ok(letterSlide, "Must generate LETTER_DISCOVERY for phonics lesson");

  const wordBuildSlide = deckFallback.slides.find(s => s.designIntent.component === "WORD_BUILD");
  assert.ok(wordBuildSlide, "Must generate WORD_BUILD for phonics lesson");

  const quizSlide = deckFallback.slides.find(s => s.designIntent.component === "QUIZ_4_OPTIONS");
  assert.ok(quizSlide, "Must generate QUIZ_4_OPTIONS for practice activity");

  const hwSlide = deckFallback.slides.find(s => s.designIntent.component === "HOMEWORK");
  assert.ok(hwSlide, "Must generate HOMEWORK for final follow-up slide");
});
