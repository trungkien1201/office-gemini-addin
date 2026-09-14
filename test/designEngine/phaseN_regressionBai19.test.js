"use strict";

const { test } = require("node:test");
const assert = require("node:assert/strict");
const fs = require("fs");
const path = require("path");
const { createCanvas, loadImage } = require("@napi-rs/canvas");

const {
  buildPowerPointModel,
  renderPowerPointModelToPptx,
  autoFixDeck,
  designQa,
  asposeClient
} = require("../../src/design-engine");

test("Phase N: Full 13-Slide Regression Deck Bài 19 (n - nh), OOXML Validation & Golden Image Render", async () => {
  const artifactsDir = path.join(__dirname, "../artifacts");
  if (!fs.existsSync(artifactsDir)) fs.mkdirSync(artifactsDir, { recursive: true });

  const deckIntent = {
    deckId: "tv1-bai19-regression-deck",
    topic: "Tiếng Việt 1 Bài 19: n - nh",
    subject: "Tiếng Việt",
    grade: 1,
    theme: "PRIMARY_PLAYFUL",
    slides: [
      // 01 Title
      {
        slideId: "slide-01",
        slideNumber: 1,
        purpose: "title",
        audience: { grade: 1, subject: "Tiếng Việt" },
        title: "Bài 19: n - nh",
        content: {
          keyword: "n - nh",
          supportingText: "Tiếng Việt 1 - Bộ sách Kết nối tri thức với cuộc sống"
        },
        designIntent: { component: "HERO_KEYWORD", variant: "default" },
        animationIntent: "REVEAL",
        speakerNotes: "Chào mừng các em đến với tiết học Tiếng Việt Bài 19."
      },
      // 02 Objectives
      {
        slideId: "slide-02",
        slideNumber: 2,
        purpose: "objectives",
        audience: { grade: 1, subject: "Tiếng Việt" },
        title: "Mục tiêu bài học",
        content: {
          objectives: [
            "Nhận biết và phát âm đúng âm n, nh",
            "Đọc trơn tiếng nơ, nhà và từ ngữ ứng dụng",
            "Tập viết đúng chữ n, nh vào vở"
          ]
        },
        designIntent: { component: "THREE_CARDS", variant: "equal_cards" },
        animationIntent: "REVEAL",
        speakerNotes: "Ba mục tiêu trọng tâm cần đạt được trong bài học."
      },
      // 03 Warmup
      {
        slideId: "slide-03",
        slideNumber: 3,
        purpose: "warmup",
        audience: { grade: 1, subject: "Tiếng Việt" },
        title: "Khởi động: Cùng hát và tìm chữ",
        content: {
          text: "Các em hãy hát bài hát vui tươi và tìm xem xung quanh lớp có đồ vật nào chứa âm n và âm nh nhé!"
        },
        visualIntent: { type: "illustration", subject: "Lớp học vui vẻ" },
        designIntent: { component: "IMAGE_LEFT", variant: "equal_split" },
        animationIntent: "REVEAL",
        speakerNotes: "Tạo không khí hào hứng đầu giờ học."
      },
      // 04 Textbook observation
      {
        slideId: "slide-04",
        slideNumber: 4,
        purpose: "introduce_concept",
        audience: { grade: 1, subject: "Tiếng Việt" },
        title: "Quan sát tranh SGK Trang 44",
        content: {
          headline: "Tranh minh họa bài học",
          caption: "Bé cài chiếc nơ đỏ xinh xắn, bên cạnh là ngôi nhà ngói đỏ tươi."
        },
        visualIntent: { type: "illustration", subject: "Tranh cái nơ và ngôi nhà SGK" },
        designIntent: { component: "HERO_IMAGE", variant: "image_left" },
        animationIntent: "ZOOM_DETAIL",
        speakerNotes: "Hướng dẫn học sinh quan sát tranh cái nơ và ngôi nhà."
      },
      // 05 Letter n
      {
        slideId: "slide-05",
        slideNumber: 5,
        purpose: "introduce_letter",
        audience: { grade: 1, subject: "Tiếng Việt" },
        title: "Làm quen với âm n",
        content: {
          letter: "n",
          uppercaseLetter: "N",
          keyword: "nơ",
          composition: "n + ơ = nơ"
        },
        visualIntent: { type: "illustration", subject: "Chiếc nơ đỏ" },
        designIntent: { component: "LETTER_DISCOVERY", variant: "visual_left" },
        animationIntent: "BUILD_WORD",
        speakerNotes: "Phát âm âm n: đầu lưỡi chạm lợi trên."
      },
      // 06 Letter nh
      {
        slideId: "slide-06",
        slideNumber: 6,
        purpose: "introduce_letter",
        audience: { grade: 1, subject: "Tiếng Việt" },
        title: "Làm quen với âm nh",
        content: {
          letter: "nh",
          uppercaseLetter: "NH",
          keyword: "nhà",
          composition: "nh + a + huyền = nhà"
        },
        visualIntent: { type: "illustration", subject: "Ngôi nhà xinh xắn" },
        designIntent: { component: "LETTER_DISCOVERY", variant: "visual_right" },
        animationIntent: "BUILD_WORD",
        speakerNotes: "Phát âm âm nh: âm ghép gồm n và h."
      },
      // 07 Compare n / nh
      {
        slideId: "slide-07",
        slideNumber: 7,
        purpose: "compare",
        audience: { grade: 1, subject: "Tiếng Việt" },
        title: "So sánh âm n và âm nh",
        content: {
          col1Title: "Âm n (Âm đơn)",
          col1Points: ["Chỉ có 1 chữ n", "Đọc là: nờ", "Ví dụ: nơ, na, nấm"],
          col2Title: "Âm nh (Âm ghép)",
          col2Points: ["Ghép bởi n và h", "Đọc là: nhờ", "Ví dụ: nhà, nho, nhạn"]
        },
        designIntent: { component: "COMPARE", variant: "versus" },
        animationIntent: "COMPARE",
        speakerNotes: "Giúp học sinh phân biệt rõ âm đơn n và âm ghép nh."
      },
      // 08 Word practice
      {
        slideId: "slide-08",
        slideNumber: 8,
        purpose: "build_word",
        audience: { grade: 1, subject: "Tiếng Việt" },
        title: "Ghép tiếng và đánh vần: nơ",
        content: {
          parts: ["n", "ơ"],
          result: "nơ",
          annotation: "Âm n đứng trước, âm ơ đứng sau, đánh vần: n - ơ - nơ."
        },
        designIntent: { component: "WORD_BUILD", variant: "horizontal" },
        animationIntent: "BUILD_WORD",
        speakerNotes: "Cả lớp đọc đồng thanh ghép tiếng nơ."
      },
      // 09 Vocabulary with visuals
      {
        slideId: "slide-09",
        slideNumber: 9,
        purpose: "vocabulary",
        audience: { grade: 1, subject: "Tiếng Việt" },
        title: "Từ ngữ ứng dụng mở rộng",
        content: {
          items: [
            { word: "ca nô", meaning: "Thuyền nhỏ chạy nhanh trên mặt nước.", example: "Bé đi ca nô ngắm cảnh." },
            { word: "nhà lá", meaning: "Ngôi nhà mộc mạc lợp lá.", example: "Quê em có ngôi nhà lá mát mẻ." },
            { word: "nơ đỏ", meaning: "Chiếc nơ màu đỏ thắm xinh đẹp.", example: "Bạn Mai cài nơ đỏ." }
          ]
        },
        designIntent: { component: "VOCABULARY", variant: "image_cards" },
        animationIntent: "REVEAL",
        speakerNotes: "Luyện đọc trơn các từ ngữ ứng dụng mở rộng."
      },
      // 10 Writing process
      {
        slideId: "slide-10",
        slideNumber: 10,
        purpose: "process",
        audience: { grade: 1, subject: "Tiếng Việt" },
        title: "Quy trình viết chữ n",
        content: {
          steps: [
            { title: "Bước 1: Nét móc xuôi", desc: "Đặt bút giữa đường kẻ 2 và 3, viết nét móc xuôi dừng ở đường kẻ 1." },
            { title: "Bước 2: Nét móc hai đầu", desc: "Rê bút lên đường kẻ 2, viết nét móc hai đầu." },
            { title: "Bước 3: Dừng bút", desc: "Dừng bút tại đường kẻ 2, độ cao chữ 2 li." }
          ]
        },
        designIntent: { component: "PROCESS_3_STEP", variant: "horizontal_numbered" },
        animationIntent: "STEP_BY_STEP",
        speakerNotes: "Cô thị phạm viết chữ n mẫu trên bảng con."
      },
      // 11 Quiz
      {
        slideId: "slide-11",
        slideNumber: 11,
        purpose: "quiz",
        audience: { grade: 1, subject: "Tiếng Việt" },
        title: "Thử tài tinh mắt: Câu hỏi trắc nghiệm",
        content: {
          question: "Hình ảnh nào sau đây có tên gọi chứa âm 'nh'?",
          answers: [
            { id: "A", text: "A. Quả na", correct: false },
            { id: "B", text: "B. Chiếc nơ", correct: false },
            { id: "C", text: "C. Ngôi nhà", correct: true },
            { id: "D", text: "D. Ca nô", correct: false }
          ]
        },
        designIntent: { component: "QUIZ_4_OPTIONS", variant: "game_show" },
        animationIntent: "QUIZ_REVEAL",
        speakerNotes: "Học sinh suy nghĩ và chọn đáp án C (Ngôi nhà)."
      },
      // 12 Application game
      {
        slideId: "slide-12",
        slideNumber: 12,
        purpose: "practice",
        audience: { grade: 1, subject: "Tiếng Việt" },
        title: "Trò chơi: Ong non tìm chữ",
        content: {
          keyword: "Tìm hoa chứa n - nh",
          supportingText: "Em hãy giúp chú ong bay đến bông hoa chứa âm n hoặc âm nh để lấy mật ngọt nhé!"
        },
        designIntent: { component: "HERO_KEYWORD", variant: "badge_accent" },
        animationIntent: "REVEAL",
        speakerNotes: "Trò chơi củng cố kiến thức cuối bài học."
      },
      // 13 Summary
      {
        slideId: "slide-13",
        slideNumber: 13,
        purpose: "summary",
        audience: { grade: 1, subject: "Tiếng Việt" },
        title: "Tổng kết bài học & Dặn dò",
        content: {
          takeaways: [
            "Đọc đúng và phát âm chuẩn âm n và âm nh.",
            "Đọc trôi chảy các từ ngữ: nơ, nhà, ca nô, nơ đỏ.",
            "Luyện viết 1 trang chữ n, nh vào vở bài tập ở nhà."
          ]
        },
        designIntent: { component: "SUMMARY", variant: "big_3_takeaways" },
        animationIntent: "REVEAL",
        speakerNotes: "Tuyên dương tinh thần học tập và dặn dò bài về nhà."
      }
    ]
  };

  // 1. Build Model
  const rawModel = await buildPowerPointModel({ deckIntent });
  assert.equal(rawModel.slides.length, 13, "Model must contain all 13 canonical slides");

  // 2. AutoFix Engine Execution
  const { fixedModel, allPassed } = autoFixDeck(rawModel, 1);
  assert.equal(allPassed, true, "All slides must pass QA after AutoFix");

  // 3. QA Score Verification on Every Slide
  const deckQa = designQa.runQaOnDeck(fixedModel, 1);
  assert.equal(deckQa.passed, true);
  assert.ok(deckQa.averageScore >= 85, `Deck average score (${deckQa.averageScore}) must be >= 85 for Grade 1`);

  for (const sRes of deckQa.slideResults) {
    assert.ok(sRes.score >= 85, `Slide ${sRes.slideId} score (${sRes.score}) must meet Grade 1 gate >= 85`);
    assert.equal(sRes.criticalCount, 0, `Slide ${sRes.slideId} must have 0 critical issues`);
  }

  // 4. Acceptance Criteria Verification
  for (let idx = 0; idx < fixedModel.slides.length; idx++) {
    const s = fixedModel.slides[idx];
    for (const el of s.elements) {
      assert.ok(el.box.x >= 0, `Slide ${idx + 1} Element ${el.id} x >= 0`);
      assert.ok(el.box.y >= 0, `Slide ${idx + 1} Element ${el.id} y >= 0`);
      assert.ok(el.box.x + el.box.width <= 10.001, `Slide ${idx + 1} Element ${el.id} within width 10`);
      assert.ok(el.box.y + el.box.height <= 5.626, `Slide ${idx + 1} Element ${el.id} within height 5.625`);

      if (el.type === "text" && el.style && el.style.fontSize) {
        assert.ok(
          el.style.fontSize >= 18,
          `Slide ${idx + 1} Element ${el.id} fontSize ${el.style.fontSize}pt meets classroom readability threshold`
        );
      }
    }
  }

  // Verify Factual Content Retention
  const vocabSlide = fixedModel.slides[8];
  const vocabWords = vocabSlide.elements.filter(e => e.type === "text" && (e.content === "ca nô" || e.content === "nhà lá" || e.content === "nơ đỏ"));
  assert.ok(vocabWords.length >= 1, "Vocabulary factual content preserved");

  const procSlide = fixedModel.slides[9];
  const procTexts = procSlide.elements.filter(e => e.type === "text" && e.content && e.content.includes("Nét móc xuôi"));
  assert.ok(procTexts.length >= 1, "Writing process steps preserved");

  // 5. Render to PPTX and Write File
  const renderRes = await renderPowerPointModelToPptx(fixedModel);
  assert.ok(renderRes.buffer && Buffer.isBuffer(renderRes.buffer));
  const pptxOutPath = path.join(artifactsDir, "regression_bai19_deck.pptx");
  fs.writeFileSync(pptxOutPath, renderRes.buffer);
  assert.ok(fs.existsSync(pptxOutPath));

  // 6. Validate via AsposeClient
  const valRes = await asposeClient.validatePresentation({ pptxPath: pptxOutPath });
  assert.equal(valRes.valid, true, "Generated PPTX must be valid OOXML package");

  // 7. Phase 20: Golden Image Render (1920x1080) for all slides
  const scale = 192; // 10.0 x 192 = 1920, 5.625 x 192 = 1080
  const previewPaths = [];

  for (let i = 0; i < fixedModel.slides.length; i++) {
    const slide = fixedModel.slides[i];
    const canvas = createCanvas(1920, 1080);
    const ctx = canvas.getContext("2d");

    // Background
    ctx.fillStyle = `#${slide.background.color || "FFFFFF"}`;
    ctx.fillRect(0, 0, 1920, 1080);

    // Render elements
    for (const el of slide.elements) {
      const b = el.box || { x: 0, y: 0, width: 1, height: 1 };
      const ex = Math.round(b.x * scale);
      const ey = Math.round(b.y * scale);
      const ew = Math.round(b.width * scale);
      const eh = Math.round(b.height * scale);

      if (el.type === "shape") {
        ctx.fillStyle = `#${el.style?.fillColor || "F3F4F6"}`;
        ctx.fillRect(ex, ey, ew, eh);
        if (el.style?.strokeColor) {
          ctx.strokeStyle = `#${el.style.strokeColor}`;
          ctx.lineWidth = Math.round((el.style.strokeWidth || 1) * 2);
          ctx.strokeRect(ex, ey, ew, eh);
        }
      } else if (el.type === "text" && el.content) {
        ctx.fillStyle = `#${el.style?.fontColor || "111827"}`;
        const fontSizePx = Math.round((el.style?.fontSize || 24) * 2.2);
        ctx.font = `${el.style?.bold ? "bold " : ""}${fontSizePx}px Arial, sans-serif`;
        ctx.textBaseline = "top";

        const textLines = String(el.content).split("\n");
        let lineY = ey + 10;
        for (const line of textLines.slice(0, 4)) {
          ctx.fillText(line, ex + 10, lineY, ew - 20);
          lineY += fontSizePx * 1.3;
        }
      } else if (el.type === "image") {
        ctx.fillStyle = "#E0E7FF";
        ctx.fillRect(ex, ey, ew, eh);
        ctx.strokeStyle = "#4F46E5";
        ctx.strokeRect(ex, ey, ew, eh);
        ctx.fillStyle = "#3730A3";
        ctx.font = "bold 32px Arial";
        ctx.fillText("🖼️ VISUAL IMAGE", ex + 20, ey + 40);
      }
    }

    const pngBuf = canvas.toBuffer("image/png");
    assert.ok(pngBuf.length > 5000, `Slide ${i + 1} PNG must not be blank`);

    const imgPath = path.join(artifactsDir, `golden_bai19_slide_${i + 1}.png`);
    fs.writeFileSync(imgPath, pngBuf);
    previewPaths.push(imgPath);
    assert.ok(fs.existsSync(imgPath));
  }

  assert.equal(previewPaths.length, 13, "Must render 13 golden image preview PNGs");
});
