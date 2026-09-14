"use strict";

const test = require("node:test");
const assert = require("node:assert/strict");
const fs = require("fs");
const path = require("path");
const os = require("os");
const jszip = require("jszip");

const {
  buildPowerPointModel,
  renderPowerPointModelToPptx,
  autoFixDeck,
  isInsideSlide,
  setDesignEngineV2Override,
  isDesignEngineV2Enabled,
  powerPointModelToLegacySlideDeck
} = require("../../src/design-engine");

const { TeacherDatabase } = require("../../src/teacher/db");
const { TeacherStorage } = require("../../src/teacher/storage");
const { exportSlideDeckPptx } = require("../../src/teacher/pptxExporter");
const { SlideDeckSchema } = require("../../src/teacher/aiService");

test("Phase 10: Tiếng Việt 1 Bài 19 (n - nh) - Complete 11-Slide Deck Generation & XML Verification", async (t) => {
  const deckIntent = {
    deckId: "tv1-bai-19-test",
    topic: "Bài 19: n - nh",
    subject: "Tiếng Việt",
    grade: 1,
    theme: "PRIMARY_PLAYFUL",
    slides: [
      // Slide 1: Title
      {
        slideId: "slide-1",
        slideNumber: 1,
        purpose: "title",
        audience: { grade: 1, subject: "Tiếng Việt" },
        title: "Bài 19: n - nh",
        content: {
          keyword: "n - nh",
          supportingText: "Tiếng Việt 1 - Bộ sách Kết nối tri thức với cuộc sống"
        },
        visualIntent: { type: "illustration", subject: "Bìa sách Tiếng Việt 1" },
        designIntent: { component: "HERO_KEYWORD", variant: "default" },
        emphasis: ["n - nh"],
        animationIntent: "REVEAL",
        speakerNotes: "Chào mừng các em học sinh lớp 1 đến với tiết học Tiếng Việt hôm nay."
      },
      // Slide 2: Objectives
      {
        slideId: "slide-2",
        slideNumber: 2,
        purpose: "objectives",
        audience: { grade: 1, subject: "Tiếng Việt" },
        title: "Mục tiêu bài học",
        content: {
          objectives: [
            "Nhận biết và phát âm đúng âm n, nh",
            "Đọc đúng tiếng nơ, nhà và từ ngữ ứng dụng",
            "Viết đúng chữ n, nh và tiếng nơ, nhà"
          ]
        },
        visualIntent: { type: "icon", suggestedIcon: "target" },
        designIntent: { component: "THREE_CARDS", variant: "equal_cards" },
        emphasis: ["n, nh", "nơ, nhà", "chữ n, nh"],
        animationIntent: "REVEAL",
        speakerNotes: "Mục tiêu cần đạt sau khi hoàn thành bài học 19."
      },
      // Slide 3: Warmup
      {
        slideId: "slide-3",
        slideNumber: 3,
        purpose: "warmup",
        audience: { grade: 1, subject: "Tiếng Việt" },
        title: "Khởi động: Trò chơi tìm đồ vật",
        content: {
          text: "Các em hãy quan sát xung quanh lớp học và tìm các đồ vật quen thuộc có tên chứa âm n hoặc âm nh nhé!"
        },
        visualIntent: { type: "illustration", subject: "Lớp học vui vẻ" },
        designIntent: { component: "IMAGE_LEFT", variant: "equal_split" },
        emphasis: ["âm n", "âm nh"],
        animationIntent: "REVEAL",
        speakerNotes: "Học sinh tham gia trò chơi khởi động tạo không khí hào hứng."
      },
      // Slide 4: Letter Discovery n (Stable ID !!letter-n)
      {
        slideId: "slide-4",
        slideNumber: 4,
        purpose: "introduce_letter",
        audience: { grade: 1, subject: "Tiếng Việt" },
        title: "Làm quen với âm n",
        content: {
          keyword: "n",
          example: "nơ",
          supportingText: "n + ơ = nơ (cái nơ đỏ)"
        },
        visualIntent: { type: "illustration", subject: "Tranh SGK Trang 44: Cái nơ" },
        designIntent: { component: "LETTER_DISCOVERY", variant: "visual_left" },
        emphasis: ["n", "nơ"],
        animationIntent: "BUILD_WORD",
        speakerNotes: "Giới thiệu âm n in thường và chữ n viết thường."
      },
      // Slide 5: Word Build n + ơ -> nơ (Morph transition & Stable ID !!letter-n)
      {
        slideId: "slide-5",
        slideNumber: 5,
        purpose: "build_word",
        audience: { grade: 1, subject: "Tiếng Việt" },
        title: "Ghép tiếng và đánh vần: nơ",
        content: {
          initial: "n",
          rhyme: "ơ",
          result: "nơ",
          meaning: "Em bé cài nơ đỏ rất xinh xắn"
        },
        visualIntent: { type: "none" },
        designIntent: { component: "WORD_BUILD", variant: "horizontal_assembly" },
        emphasis: ["n", "nơ"],
        animationIntent: "BUILD_WORD",
        speakerNotes: "Âm n đứng trước, âm ơ đứng sau, ta được tiếng nơ."
      },
      // Slide 6: Letter Discovery nh (Stable ID !!letter-nh)
      {
        slideId: "slide-6",
        slideNumber: 6,
        purpose: "introduce_letter",
        audience: { grade: 1, subject: "Tiếng Việt" },
        title: "Làm quen với âm nh",
        content: {
          keyword: "nh",
          example: "nhà",
          supportingText: "nh + a + huyền = nhà"
        },
        visualIntent: { type: "illustration", subject: "Tranh SGK Trang 45: Ngôi nhà ngói đỏ" },
        designIntent: { component: "LETTER_DISCOVERY", variant: "visual_left" },
        emphasis: ["nh", "nhà"],
        animationIntent: "BUILD_WORD",
        speakerNotes: "Âm nh gồm chữ n ghép với chữ h."
      },
      // Slide 7: Compare n vs nh
      {
        slideId: "slide-7",
        slideNumber: 7,
        purpose: "compare",
        audience: { grade: 1, subject: "Tiếng Việt" },
        title: "So sánh âm n và âm nh",
        content: {
          col1Title: "Âm n (Âm đơn)",
          col1Points: [
            "Chỉ gồm một chữ cái n",
            "Phát âm: đầu lưỡi chạm lợi trên",
            "Ví dụ từ ngữ: nơ, na, nấm"
          ],
          col2Title: "Âm nh (Âm ghép)",
          col2Points: [
            "Gồm hai chữ cái ghép lại: n và h",
            "Phát âm: mặt lưỡi áp vào vòm miệng",
            "Ví dụ từ ngữ: nhà, nho, nhạn"
          ]
        },
        visualIntent: { type: "icon", suggestedIcon: "columns" },
        designIntent: { component: "COMPARE", variant: "side_by_side" },
        emphasis: ["n", "nh"],
        animationIntent: "REVEAL",
        speakerNotes: "So sánh điểm giống và khác nhau giữa hai âm để học sinh không nhầm lẫn."
      },
      // Slide 8: Vocabulary
      {
        slideId: "slide-8",
        slideNumber: 8,
        purpose: "vocabulary",
        audience: { grade: 1, subject: "Tiếng Việt" },
        title: "Từ ngữ ứng dụng mở rộng",
        content: {
          words: [
            { word: "ca nô", pinyin: "c-a n-ô", meaning: "Phương tiện di chuyển trên sông" },
            { word: "nhà lá", pinyin: "nh-a l-a", meaning: "Ngôi nhà mộc mạc lợp bằng lá" },
            { word: "nơ đỏ", pinyin: "n-ơ đ-o", meaning: "Chiếc nơ màu đỏ tươi tắn" },
            { word: "cá nhám", pinyin: "c-a nh-a-m", meaning: "Một loài cá biển nhanh nhẹn" }
          ]
        },
        visualIntent: { type: "icon", suggestedIcon: "book-open" },
        designIntent: { component: "VOCABULARY", variant: "cards_grid" },
        emphasis: ["ca nô", "nhà lá", "nơ đỏ", "cá nhám"],
        animationIntent: "REVEAL",
        speakerNotes: "Hướng dẫn học sinh đọc trơn và phân tích cấu tạo tiếng trong từng từ ngữ."
      },
      // Slide 9: Writing Process
      {
        slideId: "slide-9",
        slideNumber: 9,
        purpose: "process",
        audience: { grade: 1, subject: "Tiếng Việt" },
        title: "Các bước tập viết chữ n",
        content: {
          step1Title: "Bước 1: Nét móc xuôi",
          step1Desc: "Đặt bút giữa đường kẻ 2 và 3, viết nét móc xuôi dừng ở đường kẻ 1.",
          step2Title: "Bước 2: Nét móc hai đầu",
          step2Desc: "Rê bút lên gần đường kẻ 2, viết tiếp nét móc hai đầu.",
          step3Title: "Bước 3: Điểm dừng bút",
          step3Desc: "Dừng bút tại đường kẻ 2, độ cao chữ vừa đúng 2 li."
        },
        visualIntent: { type: "icon", suggestedIcon: "edit-3" },
        designIntent: { component: "PROCESS_3_STEP", variant: "horizontal_numbered" },
        emphasis: ["Nét móc xuôi", "Nét móc hai đầu", "Đường kẻ 2"],
        animationIntent: "REVEAL",
        speakerNotes: "Thị phạm quy trình viết chữ n trên bảng con cho cả lớp quan sát."
      },
      // Slide 10: Quiz
      {
        slideId: "slide-10",
        slideNumber: 10,
        purpose: "quiz",
        audience: { grade: 1, subject: "Tiếng Việt" },
        title: "Thử tài tinh mắt: Câu hỏi trắc nghiệm",
        content: {
          question: "Hình ảnh nào sau đây có tên gọi chứa âm 'nh'?",
          options: [
            "A. Quả na",
            "B. Chiếc nơ",
            "C. Ngôi nhà",
            "D. Ca nô"
          ],
          correctAnswerIndex: 2
        },
        visualIntent: { type: "icon", suggestedIcon: "help-circle" },
        designIntent: { component: "QUIZ_4_OPTIONS", variant: "grid_2x2" },
        emphasis: ["âm 'nh'"],
        animationIntent: "QUIZ_REVEAL",
        speakerNotes: "Mời học sinh giơ thẻ chọn đáp án đúng."
      },
      // Slide 11: Summary & Homework
      {
        slideId: "slide-11",
        slideNumber: 11,
        purpose: "homework",
        audience: { grade: 1, subject: "Tiếng Việt" },
        title: "Dặn dò và củng cố bài học",
        content: {
          tasks: [
            { title: "Luyện đọc SGK", desc: "Đọc lại bài 19 năm lần cho người thân nghe." },
            { title: "Luyện viết", desc: "Viết 1 trang chữ n, nh và từ nơ, nhà vào vở." },
            { title: "Chuẩn bị", desc: "Quan sát các đồ vật xung quanh để chuẩn bị bài 20." }
          ]
        },
        visualIntent: { type: "icon", suggestedIcon: "award" },
        designIntent: { component: "HOMEWORK", variant: "task_cards" },
        emphasis: ["Luyện đọc SGK", "Luyện viết", "Chuẩn bị"],
        animationIntent: "REVEAL",
        speakerNotes: "Khen ngợi tinh thần học tập tích cực của cả lớp và dặn dò bài về nhà."
      }
    ]
  };

  // 1. Build PowerPoint Model
  const model = await buildPowerPointModel({ deckIntent });
  assert.equal(model.slides.length, 12, "Must generate exactly 12 slides (including Grade 1 vocabulary pagination)");

  // 2. AutoFix Engine
  const { fixedModel, overallPassed } = autoFixDeck(model, 1);
  assert.equal(overallPassed, true, "All 12 slides must pass QA after AutoFix");

  // Verify element bounding box safety and typography grade minimums
  for (let sIdx = 0; sIdx < fixedModel.slides.length; sIdx++) {
    const slide = fixedModel.slides[sIdx];
    for (const el of slide.elements) {
      assert.ok(isInsideSlide(el.box), `Slide ${sIdx + 1} Element ${el.id} must be strictly inside slide boundaries`);
      assert.ok(el.box.x >= 0 && el.box.x + el.box.width <= 10.001, `Slide ${sIdx + 1} Element ${el.id} width bounds exceeded`);
      assert.ok(el.box.y >= 0 && el.box.y + el.box.height <= 5.626, `Slide ${sIdx + 1} Element ${el.id} height bounds exceeded`);

      // Verify Grade 1 text font size >= 16pt
      if (el.type === "text" && el.style && el.style.fontSize) {
        assert.ok(
          el.style.fontSize >= 16,
          `Slide ${sIdx + 1} Element ${el.id} fontSize (${el.style.fontSize}pt) too small for Grade 1`
        );
      }
    }
  }

  // 3. Render to PPTX Buffer & OpenXML inspection
  const renderRes = await renderPowerPointModelToPptx(fixedModel);
  assert.ok(renderRes.buffer && Buffer.isBuffer(renderRes.buffer), "Must return PPTX buffer");
  assert.equal(renderRes.slideCount, 12);

  const zip = await jszip.loadAsync(renderRes.buffer);

  // Verify all 12 slide XML files exist
  for (let i = 1; i <= 12; i++) {
    const slideFile = zip.file(`ppt/slides/slide${i}.xml`);
    assert.ok(slideFile, `ppt/slides/slide${i}.xml must exist in PPTX archive`);
  }

  // Verify Slide 4 (letter n) has shape name !!letter-n
  const slide4Xml = await zip.file("ppt/slides/slide4.xml").async("text");
  assert.ok(slide4Xml.includes('name="!!letter-n"'), "Slide 4 must include stable shape name !!letter-n");

  // Verify Slide 5 (word build nơ) has shape name !!letter-n and Morph transition
  const slide5Xml = await zip.file("ppt/slides/slide5.xml").async("text");
  assert.ok(slide5Xml.includes('name="!!letter-n"'), "Slide 5 must include stable shape name !!letter-n for Morph pairing");
  assert.ok(slide5Xml.includes('p160:morph option="byObject"'), "Slide 5 must include p160:morph XML transition tag");

  // Verify Slide 6 (letter nh) has shape name !!letter-nh
  const slide6Xml = await zip.file("ppt/slides/slide6.xml").async("text");
  assert.ok(slide6Xml.includes('name="!!letter-nh"'), "Slide 6 must include stable shape name !!letter-nh");

  // 4. Backward Compatibility & Feature Flag Integration Test
  const tmpRoot = path.join(os.tmpdir(), `test_p10_compat_${Date.now()}`);
  const storage = new TeacherStorage(tmpRoot);
  const db = new TeacherDatabase(":memory:");

  const project = db.createProject({
    title: "Tiếng Việt 1: Bài 19 (n - nh)",
    subject: "Tiếng Việt",
    grade: "Lớp 1",
    target_slides: 11
  });

  const legacyDeck = powerPointModelToLegacySlideDeck(fixedModel, project.id);
  legacyDeck.v2Model = fixedModel;

  const parsedLegacy = SlideDeckSchema.parse(legacyDeck);
  assert.equal(parsedLegacy.slides.length, 12);
  db.saveSlideDeck(project.id, 1, parsedLegacy);

  // Test Export with DESIGN_ENGINE_V2 = false (Legacy fallback export)
  setDesignEngineV2Override(false);
  assert.equal(isDesignEngineV2Enabled(), false);

  const legacyExportRes = await exportSlideDeckPptx(project.id, { db, storage });
  assert.ok(legacyExportRes.localPath && fs.existsSync(legacyExportRes.localPath));
  assert.notEqual(legacyExportRes.engineV2, true);

  // Test Export with DESIGN_ENGINE_V2 = true (Design Engine V2 export)
  setDesignEngineV2Override(true);
  assert.equal(isDesignEngineV2Enabled(), true);

  const v2ExportRes = await exportSlideDeckPptx(project.id, { db, storage });
  assert.ok(v2ExportRes.localPath && fs.existsSync(v2ExportRes.localPath));
  assert.equal(v2ExportRes.engineV2, true, "Must use Design Engine V2 renderer");

  // Reset feature flag
  setDesignEngineV2Override(null);

  // Cleanup
  fs.rmSync(tmpRoot, { recursive: true, force: true });
});
