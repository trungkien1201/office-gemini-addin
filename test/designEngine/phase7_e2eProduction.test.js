"use strict";

const test = require("node:test");
const assert = require("node:assert/strict");
const fs = require("fs");
const path = require("path");
const jszip = require("jszip");

const { StoryboardService } = require("../../src/design-engine/ai/storyboardService");
const { buildPowerPointModel } = require("../../src/design-engine/powerpoint/powerpointModel");
const { autoFixDeck } = require("../../src/design-engine/qa/autoFix");
const { designQa } = require("../../src/design-engine/qa/designQa");
const { renderPowerPointModelToPptx } = require("../../src/design-engine/powerpoint/pptxGenRenderer");
const { getTeacherDatabase } = require("../../src/teacher/db");
const { getTeacherStorage } = require("../../src/teacher/storage");

test("Phase 7: End-to-End Production Pipeline Verification", async (t) => {
  // 1. Realistic Lesson Plan for Vietnamese Grade 1
  const lessonPlan = {
    topic: "Bài 25: b - c",
    subject: "Tiếng Việt",
    grade: 1,
    objectives: {
      knowledge: "Nhận biết và đọc đúng âm b, c; tiếng ba, ca",
      skills: "Luyện đọc trơn tiếng, từ ngữ ứng dụng và tập viết đúng quy trình",
      qualities: "Chăm chỉ học tập, tự giác tham gia các hoạt động nhóm"
    },
    activities: [
      {
        id: "act-1",
        name: "1. Khởi động",
        teacherActivity: "Cho học sinh quan sát tranh con cá bơi dưới hồ",
        studentActivity: "Học sinh hào hứng quan sát và phát biểu",
        durationMinutes: 5
      },
      {
        id: "act-2",
        name: "2. Hình thành kiến thức: Làm quen âm b",
        teacherActivity: "Giới thiệu âm b và tiếng ba qua hình ảnh",
        studentActivity: "Đọc đồng thanh: b, b - a - ba",
        durationMinutes: 10
      },
      {
        id: "act-3",
        name: "3. Luyện tập: Câu hỏi tương tác",
        teacherActivity: "Em hãy quan sát tranh và chọn đáp án đúng",
        studentActivity: "Lựa chọn đáp án A, B, C hoặc D",
        durationMinutes: 10
      },
      {
        id: "act-4",
        name: "4. Vận dụng và củng cố",
        teacherActivity: "Giao nhiệm vụ tìm tiếng có âm b quanh lớp học",
        studentActivity: "Thực hiện tìm và chia sẻ với bạn",
        durationMinutes: 5
      }
    ]
  };

  const project = {
    id: "proj-e2e-test",
    title: "Bài 25: b - c",
    subject: "Tiếng Việt",
    grade: 1,
    revision: 1
  };

  const db = getTeacherDatabase();
  const storage = getTeacherStorage();

  // 2. Storyboard generation
  const storyboardSvc = new StoryboardService();
  const deckIntent = storyboardSvc.generateDeterministicStoryboard(lessonPlan, project);

  assert.ok(deckIntent && Array.isArray(deckIntent.slides));
  assert.ok(deckIntent.slides.length >= 4, "Storyboard must generate at least 4 pedagogical slides");

  // 3. Build PowerPointModel through production wiring
  const rawModel = await buildPowerPointModel({
    deckIntent,
    storage,
    db
  });

  assert.equal(rawModel.version, "2.0");
  assert.equal(rawModel.aspectRatio, "16:9");
  assert.equal(rawModel.dimensions.width, 10.0);
  assert.equal(rawModel.dimensions.height, 5.625);
  assert.equal(rawModel.slides.length, deckIntent.slides.length);

  // 4. Run QA & safe AutoFix
  const qaBefore = designQa.runQaOnDeck(rawModel, 1);
  assert.ok(typeof qaBefore.layoutDiversityScore === "number");

  const { fixedModel, allPassed } = autoFixDeck(rawModel, 1);
  assert.ok(fixedModel && Array.isArray(fixedModel.slides));

  const qaAfter = designQa.runQaOnDeck(fixedModel, 1);
  assert.ok(qaAfter.averageScore >= 85, "Deck QA score after autoFix must be >= 85 for Grade 1");

  // 5. Render to OpenXML PPTX
  const renderRes = await renderPowerPointModelToPptx(fixedModel);
  assert.ok(renderRes.buffer && Buffer.isBuffer(renderRes.buffer));
  assert.equal(renderRes.slideCount, fixedModel.slides.length);

  // 6. Verify generated PPTX OpenXML ZIP structure
  const zip = await jszip.loadAsync(renderRes.buffer);
  assert.ok(zip.file("[Content_Types].xml"), "PPTX must contain [Content_Types].xml");
  assert.ok(zip.file("ppt/presentation.xml"), "PPTX must contain ppt/presentation.xml");

  for (let i = 1; i <= renderRes.slideCount; i++) {
    const slideXmlFile = zip.file(`ppt/slides/slide${i}.xml`);
    assert.ok(slideXmlFile, `Slide ${i} XML must exist in package`);
    const slideXml = await slideXmlFile.async("text");
    assert.ok(slideXml.includes("<p:sld"), `Slide ${i} XML must have valid <p:sld> root`);
  }
});
