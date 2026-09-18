"use strict";

const test = require("node:test");
const assert = require("node:assert/strict");
const fs = require("fs");
const path = require("path");
const os = require("os");

const { TeacherStorage } = require("../../src/teacher/storage");
const { TeacherDatabase } = require("../../src/teacher/db");
const { JobQueue } = require("../../src/teacher/jobQueue");
const { processSourceFile, MAX_PDF_BYTES, MAX_SELECTED_PAGES } = require("../../src/teacher/pdfProcessor");
const { LessonPlanSchema, SlideDeckSchema, sanitizeSlideDeck, sanitizeLessonPlan } = require("../../src/teacher/aiService");
const { createBuiltinLessonPlanDocx, fillCustomDocxTemplate, parseDocxTemplate, createSampleTemplateDocx } = require("../../src/teacher/docxExporter");
const { exportSlideDeckPptx, toInchesX, toInchesY, boundInches, resolvePptFontSize, detectImagePlaceholder } = require("../../src/teacher/pptxExporter");
const jszip = require("jszip");
const { PDFDocument, StandardFonts } = require("pdf-lib");

test("TeacherStorage - tạo đầy đủ thư mục an toàn", (t) => {
  const tmpRoot = path.join(os.tmpdir(), `test_teacher_storage_${Date.now()}`);
  const storage = new TeacherStorage(tmpRoot);

  assert.equal(fs.existsSync(storage.paths.db), true);
  assert.equal(fs.existsSync(storage.paths.sources), true);
  assert.equal(fs.existsSync(storage.paths.artifacts), true);
  assert.equal(fs.existsSync(storage.paths.pages), true);
  assert.equal(fs.existsSync(storage.paths.templates), true);

  // Cleanup
  fs.rmSync(tmpRoot, { recursive: true, force: true });
});

test("TeacherDatabase - CRUD bài giảng, kiểm tra revision và FTS5", (t) => {
  const db = new TeacherDatabase(":memory:");
  const project = db.createProject({
    title: "Toán 4: Phân số",
    subject: "Toán học",
    grade: "Tiểu học",
    duration_minutes: 35,
    target_slides: 12
  });

  assert.equal(project.title, "Toán 4: Phân số");
  assert.equal(project.revision, 1);
  assert.equal(project.duration_minutes, 35);
  assert.equal(project.target_slides, 12);

  // Revision conflict test
  assert.throws(() => {
    db.updateProject(project.id, 999, { title: "Sai revision" });
  }, /Xung đột phiên bản/);

  // Successful update
  const updated = db.updateProject(project.id, 1, { title: "Toán 4: Khái niệm Phân số" });
  assert.equal(updated.title, "Toán 4: Khái niệm Phân số");
  assert.equal(updated.revision, 2);

  // FTS5 test
  const sourceId = db.addSource(project.id, "sgk_toan4.pdf", "pdf", 1024, 10, "local/path");
  db.addSourcePage(sourceId, project.id, 10, "Trang 10", "Khái niệm phân số bao gồm tử số và mẫu số tự nhiên khác không.", "");
  db.addSourcePage(sourceId, project.id, 11, "Trang 11", "Hình vẽ minh họa phân số một phần tư chiếc bánh cam.", "");

  const ftsResults = db.searchPagesFts(project.id, "bánh cam");
  assert.equal(ftsResults.length, 1);
  assert.equal(ftsResults[0].page_number, 11);
});

test("PDF Processor - giới hạn dung lượng và xử lý lỗi hỏng tệp", async (t) => {
  const db = new TeacherDatabase(":memory:");
  
  // Exceed size
  const hugeBuffer = Buffer.alloc(MAX_PDF_BYTES + 1024);
  await assert.rejects(async () => {
    await processSourceFile("p1", "huge.pdf", hugeBuffer, "application/pdf");
  }, /vượt quá dung lượng tối đa/);

  // Corrupted file
  const corruptBuffer = Buffer.from("NOT_A_VALID_PDF_HEADER_12345");
  await assert.rejects(async () => {
    await processSourceFile("p1", "corrupt.pdf", corruptBuffer, "application/pdf");
  }, /bị hỏng hoặc có mật khẩu/);

  // Valid image processing
  const pngHeader = Buffer.from([0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A, 0x00, 0x00, 0x00, 0x0D]);
  const imgRes = await processSourceFile("p_img", "test_sgk.png", pngHeader, "image/png");
  assert.equal(imgRes.totalPages, 1);
  assert.equal(imgRes.filename, "test_sgk.png");
});

test("LessonPlanSchema - xác thực cấu trúc sư phạm và bảo toàn khóa", (t) => {
  const validPlan = {
    topic: "Phân số",
    subject: "Toán học",
    grade: "Tiểu học",
    totalDuration: 35,
    objectives: {
      knowledge: ["Nhận biết tử số và mẫu số"],
      skills: ["Đọc và viết phân số"],
      qualities: ["Chăm chỉ"]
    },
    materials: {
      teacher: ["Mô hình hình tròn"],
      students: ["Thước kẻ"]
    },
    activities: [
      {
        id: "act-1",
        name: "1. Khởi động",
        durationMinutes: 5,
        teacherActivity: "Tổ chức trò chơi chia bánh",
        studentActivity: "Tham gia nhóm đôi",
        questions: ["Mỗi bạn được bao nhiêu phần bánh?"],
        answers: ["Một phần hai"],
        assessment: "Quan sát",
        isAiSupplemented: false,
        isLocked: true,
        sourceReferences: [{ pageNumber: 10, quote: "Hình vẽ chia bánh" }]
      },
      {
        id: "act-2",
        name: "2. Hình thành kiến thức",
        durationMinutes: 15,
        teacherActivity: "Giảng giải tử số và mẫu số",
        studentActivity: "Ghi bài vào vở",
        questions: ["Mẫu số chỉ điều gì?"],
        answers: ["Tổng số phần bằng nhau"],
        assessment: "Vấn đáp",
        isAiSupplemented: false,
        isLocked: false,
        sourceReferences: [{ pageNumber: 10, quote: "Tử số là số phần lấy đi" }]
      },
      {
        id: "act-3",
        name: "3. Luyện tập",
        durationMinutes: 10,
        teacherActivity: "Giao bài tập 1, 2",
        studentActivity: "Làm bài cá nhân",
        questions: [],
        answers: [],
        assessment: "Chấm vở",
        isAiSupplemented: false,
        isLocked: false,
        sourceReferences: []
      },
      {
        id: "act-4",
        name: "4. Vận dụng",
        durationMinutes: 5,
        teacherActivity: "Liên hệ đời sống",
        studentActivity: "Nêu ví dụ phân số",
        questions: [],
        answers: [],
        assessment: "Nhận xét",
        isAiSupplemented: true, // Tagged supplemental
        isLocked: false,
        sourceReferences: []
      }
    ],
    followUpTasks: ["Làm bài tập vận dụng về nhà"]
  };

  const parsed = LessonPlanSchema.parse(validPlan);
  assert.equal(parsed.activities.length, 4);
  assert.equal(parsed.activities[0].isLocked, true);
  assert.equal(parsed.activities[3].isAiSupplemented, true);
});

test("Word Export - sinh tệp DOCX hợp lệ", async (t) => {
  const planData = {
    topic: "Tốc độ chuyển động",
    subject: "Khoa học tự nhiên",
    grade: "THCS",
    totalDuration: 45,
    objectives: {
      knowledge: ["Hiểu khái niệm tốc độ"],
      skills: ["Tính tốc độ theo công thức v = s / t"],
      qualities: ["Cẩn thận"]
    },
    activities: [
      {
        id: "a1",
        name: "1. Khởi động",
        durationMinutes: 5,
        teacherActivity: "Chiếu video so sánh tốc độ xe buýt và người đi bộ",
        studentActivity: "Quan sát và nhận xét",
        questions: ["Xe nào chạy nhanh hơn?"],
        answers: ["Xe buýt"],
        assessment: "Vấn đáp"
      }
    ]
  };

  const buffer = await createBuiltinLessonPlanDocx(planData);
  assert.equal(Buffer.isBuffer(buffer), true);
  assert.equal(buffer.length > 2000, true);
});

test("JobQueue - điều phối tiến trình và kiểm soát hủy tác vụ", async (t) => {
  const db = new TeacherDatabase(":memory:");
  const queue = new JobQueue({ maxCpuJobs: 1, maxAiJobs: 2, db });

  const job1 = db.createJob("p1", "test_task");
  let started = false;

  const promise = queue.runJob(job1.id, "test_task", async (progress) => {
    started = true;
    progress(50, "Đang xử lý bước 1");
    await new Promise(r => setTimeout(r, 50));
    return { ok: true };
  });

  await promise;
  assert.equal(started, true);

  const finalJob = db.getJob(job1.id);
  assert.equal(finalJob.status, "completed");
  assert.equal(finalJob.progress, 100);

  // Cancellation test
  const job2 = db.createJob("p1", "cancel_task");
  queue.cancelJob(job2.id);
  assert.equal(queue.isCancelled(job2.id), true);
});

test("PPTX Coordinate Conversion & Boundary Clamping - chuẩn 16:9 Canvas 1280x720 sang Inches không tràn lề", (t) => {
  assert.equal(toInchesX(0), 0);
  assert.equal(toInchesX(1280), 13.333);
  assert.equal(toInchesY(0), 0);
  assert.equal(toInchesY(720), 7.5);

  // Normal element
  const normal = boundInches(100, 100, 400, 200);
  assert.ok(normal.x >= 0 && normal.x <= 13.333);
  assert.ok(normal.y >= 0 && normal.y <= 7.5);
  assert.ok(normal.x + normal.w <= 13.333);
  assert.ok(normal.y + normal.h <= 7.5);

  // Extreme overflow element (AI outputs huge coordinates)
  const overflow = boundInches(1500, 900, 2000, 1000);
  assert.ok(overflow.x <= 13.333 - 0.5);
  assert.ok(overflow.y <= 7.5 - 0.4);
  assert.ok(overflow.x + overflow.w <= 13.333);
  assert.ok(overflow.y + overflow.h <= 7.5);

  // Negative coordinates
  const negative = boundInches(-50, -100, 300, 200);
  assert.equal(negative.x, 0);
  assert.equal(negative.y, 0);
  assert.ok(negative.x + negative.w <= 13.333);
});

test("PPTX Typography Resolution - phân cấp font chuẩn sư phạm và không teo tóp", (t) => {
  // Title
  const titleFs = resolvePptFontSize({ text: "Bài 19: n - nh", fontWeight: "bold", fontSize: 24, y: 50, h: 80 }, "title");
  assert.ok(titleFs >= 34 && titleFs <= 48, `Title font size expected 34-48, got ${titleFs}`);

  // Phonics sound / single keyword in text_image slide
  const soundFs = resolvePptFontSize({ text: "n", fontWeight: "bold", fontSize: 20 }, "text_image");
  assert.ok(soundFs >= 44 && soundFs <= 68, `Phonics sound font size expected 44-68, got ${soundFs}`);

  const soundNhFs = resolvePptFontSize({ text: "nhà", fontWeight: "bold", fontSize: 22 }, "comparison");
  assert.ok(soundNhFs >= 44 && soundNhFs <= 68, `Keyword font size expected 44-68, got ${soundNhFs}`);

  // Subheading / card title
  const subFs = resolvePptFontSize({ text: "1. Khởi động bài học", fontWeight: "bold", fontSize: 22 }, "process");
  assert.ok(subFs >= 22 && subFs <= 32, `Subheading font size expected 22-32, got ${subFs}`);

  // Regular body text (never drops below 18pt)
  const bodyFs = resolvePptFontSize({ text: "Học sinh chú ý lắng nghe và đọc đồng thanh", fontSize: 12 }, "process");
  assert.ok(bodyFs >= 18, `Body font size should never drop below 18pt, got ${bodyFs}`);
});

test("PPTX Placeholder Detection - bóc tách chính xác tranh SGK và tạo thẻ minh họa", (t) => {
  const p1 = detectImagePlaceholder("[Tranh SGK Trang 44: Quả na]", "p1", null);
  assert.ok(p1);
  assert.equal(p1.pageNumber, 44);
  assert.equal(p1.description, "Quả na");

  const p2 = detectImagePlaceholder("[Hình ca nô]", "p1", null);
  assert.ok(p2);
  assert.equal(p2.description, "ca nô");

  const p3 = detectImagePlaceholder("Đây là câu văn thông thường.", "p1", null);
  assert.equal(p3, null);
});

test("PPTX Morph Transition & Stable IDs - OpenXML tương thích PowerPoint 2019/365", async (t) => {
  const tmpRoot = path.join(os.tmpdir(), `test_pptx_morph_${Date.now()}`);
  const storage = new TeacherStorage(tmpRoot);
  const db = new TeacherDatabase(":memory:");

  const project = db.createProject({ title: "Bài 19: n - nh", target_slides: 2 });
  db.saveSlideDeck(project.id, 1, {
    projectId: project.id,
    aspectRatio: "16:9",
    slides: [
      {
        id: "s1",
        slideNumber: 1,
        layout: "text_image",
        title: "Giới thiệu âm n",
        elements: [
          {
            id: "el-char-n",
            stableId: "kw-n",
            type: "text",
            x: 200, y: 200, w: 200, h: 200,
            text: "n",
            fontSize: 60, fontWeight: "bold"
          }
        ]
      },
      {
        id: "s2",
        slideNumber: 2,
        layout: "text_image",
        title: "Ghép tiếng nơ",
        transition: { type: "morph", durationMs: 700, morphOption: "byObject" },
        elements: [
          {
            id: "el-char-n-moved",
            stableId: "kw-n",
            type: "text",
            x: 500, y: 200, w: 200, h: 200,
            text: "nơ",
            fontSize: 60, fontWeight: "bold"
          }
        ]
      }
    ]
  });

  const exportRes = await exportSlideDeckPptx(project.id, { db, storage });
  assert.ok(exportRes.localPath && fs.existsSync(exportRes.localPath));

  // Inspect generated PPTX zip OpenXML
  const buf = fs.readFileSync(exportRes.localPath);
  const zip = await jszip.loadAsync(buf);

  // Slide 1 should contain stableId !!kw-n in cNvPr
  const slide1Xml = await zip.file("ppt/slides/slide1.xml").async("text");
  assert.ok(slide1Xml.includes('name="!!kw-n"'), "Slide 1 must have shape name !!kw-n");

  // Slide 2 should contain Morph transition and p160 namespace declarations
  const slide2Xml = await zip.file("ppt/slides/slide2.xml").async("text");
  assert.ok(slide2Xml.includes('name="!!kw-n"'), "Slide 2 must have shape name !!kw-n");
  assert.ok(slide2Xml.includes('xmlns:p160="http://schemas.microsoft.com/office/powerpoint/2015/09/main"'), "Slide 2 must declare p160 namespace");
  assert.ok(slide2Xml.includes('mc:Ignorable="p160"'), "Slide 2 must declare mc:Ignorable=p160");
  assert.ok(slide2Xml.includes('<p160:morph option="byObject"/>'), "Slide 2 must contain p160:morph");

  // Cleanup
  fs.rmSync(tmpRoot, { recursive: true, force: true });
});

test("sanitizeSlideDeck - chuẩn hóa animation trigger, layout, effect và bảo vệ Zod schema", (t) => {
  const rawAiOutput = {
    projectId: "p_test",
    aspectRatio: "16:9",
    slides: [
      {
        id: "s1",
        layout: "intro_title", // variant of title
        title: "Slide Tiêu đề",
        transition: { type: "FADE", durationMs: "600" },
        elements: [
          {
            type: "textbox", // variant of text
            x: "100",
            y: "150",
            w: "800",
            h: "100",
            text: "Xin chào",
            animation: {
              effect: "fly_in", // variant of flyIn
              trigger: "on_click" // variant of onClick
            }
          },
          {
            type: "shape",
            shapeType: "rectangle", // variant of rect
            x: 50,
            y: 50,
            w: 200,
            h: 80,
            animation: {
              effect: "zoom",
              trigger: "with_prev" // variant of withPrev
            }
          },
          {
            type: "image",
            imageUrl: "http://example.com/img.png",
            x: 200,
            y: 200,
            w: 400,
            h: 300,
            animation: {
              effect: "fade",
              trigger: "after_previous" // variant of afterPrev
            }
          }
        ]
      }
    ]
  };

  const sanitized = sanitizeSlideDeck(rawAiOutput, "p_test");
  const parsed = SlideDeckSchema.parse(sanitized);

  assert.equal(parsed.slides.length, 1);
  assert.equal(parsed.slides[0].layout, "title");
  assert.equal(parsed.slides[0].elements[0].type, "text");
  assert.equal(parsed.slides[0].elements[0].animation.effect, "flyIn");
  assert.equal(parsed.slides[0].elements[0].animation.trigger, "onClick");
  assert.equal(parsed.slides[0].elements[1].shapeType, "rect");
  assert.equal(parsed.slides[0].elements[1].animation.trigger, "withPrev");
  assert.equal(parsed.slides[0].elements[2].animation.trigger, "afterPrev");
});

test("sanitizeLessonPlan - chuẩn hóa hoạt động và bảo vệ Zod schema", (t) => {
  const rawAiPlan = {
    topic: "Bài 19: Phép trừ có nhớ",
    totalDuration: "40",
    activities: [
      {
        name: "Khởi động",
        durationMinutes: 99, // exceeds 60 -> capped to 60
        teacherActivity: "Cho HS hát",
        studentActivity: "Hát tập thể"
      }
    ]
  };

  const sanitized = sanitizeLessonPlan(rawAiPlan, { title: "Bài 19", subject: "Toán", grade: "Tiểu học" });
  const parsed = LessonPlanSchema.parse(sanitized);

  assert.equal(parsed.topic, "Bài 19: Phép trừ có nhớ");
  assert.equal(parsed.activities.length, 3); // auto padded to min 3
  assert.equal(parsed.activities[0].durationMinutes, 60);
});

test("TeacherDatabase - CRUD templates quản lý mẫu giáo án Word", (t) => {
  const db = new TeacherDatabase(":memory:");
  const saved = db.saveTemplate({
    name: "Mẫu giáo án trường THCS Nguyễn Du",
    type: "docx",
    grade_level: "THCS",
    file_path: "path/to/template.docx",
    mappings: {
      paragraphCount: 45,
      tableRowCount: 4,
      isDocxtemplaterReady: true
    }
  });

  assert.ok(saved.id);
  assert.equal(saved.name, "Mẫu giáo án trường THCS Nguyễn Du");
  assert.equal(saved.mappings.paragraphCount, 45);

  const found = db.getTemplate(saved.id);
  assert.equal(found.id, saved.id);
  assert.equal(found.grade_level, "THCS");

  const list = db.listTemplates("docx");
  assert.equal(list.length, 1);
  assert.equal(list[0].id, saved.id);

  db.deleteTemplate(saved.id);
  assert.equal(db.getTemplate(saved.id), null);
});

test("Docx Template - tạo mẫu tham khảo và bóc tách cấu trúc Word", async (t) => {
  const sampleBuf = await createSampleTemplateDocx();
  assert.ok(Buffer.isBuffer(sampleBuf));
  assert.ok(sampleBuf.length > 2000);

  const parsed = parseDocxTemplate(sampleBuf);
  assert.ok(parsed.paragraphCount > 5);
  assert.ok(parsed.isDocxtemplaterReady);
  assert.ok(parsed.detectedTags.includes("ten_bai"));
  assert.ok(parsed.detectedTags.includes("muc_tieu_kien_thuc"));
  assert.ok(parsed.fullTextSample.includes("KẾ HOẠCH BÀI DẠY"));
});

test("Teacher UI - loadSchedule contract and state management", async (t) => {
  const teacher = require("../../teacher/teacher.js");

  assert.equal(typeof teacher.loadSchedule, "function");
  assert.equal(typeof teacher.loadSchedules, "function");

  // Empty/falsy scheduleId returns null
  assert.equal(await teacher.loadSchedule(null), null);
  assert.equal(await teacher.loadSchedule(""), null);
  assert.equal(await teacher.loadSchedule(undefined), null);

  // Setup DOM stubs and mock fetch
  const origDocument = global.document;
  const origFetch = global.fetch;
  try {
    global.document = {
      getElementById: (id) => ({
        style: {},
        classList: { toggle: () => {} },
        textContent: "",
        querySelectorAll: () => []
      }),
      querySelectorAll: () => []
    };

    let requestedUrls = [];
    global.fetch = async (url) => {
      requestedUrls.push(url);
      return {
        ok: true,
        json: async () => {
          if (url.includes("/availability")) return { items: [] };
          if (url.includes("/schedules/sch_mock_123")) {
            return {
              schedule: {
                id: "sch_mock_123",
                week_number: 19,
                items: [
                  { id: "item_1", subject: "Toán", lesson_name: "Bài 19" }
                ]
              }
            };
          }
          return {};
        }
      };
    };

    const loaded = await teacher.loadSchedule("sch_mock_123");
    assert.ok(loaded);
    assert.equal(loaded.id, "sch_mock_123");
    assert.equal(teacher.TeacherState.activeScheduleId, "sch_mock_123");
    assert.equal(teacher.TeacherState.activeSchedule.id, "sch_mock_123");
    assert.ok(requestedUrls.some(u => u.includes("/api/teacher/schedules/sch_mock_123")));
  } finally {
    global.document = origDocument;
    global.fetch = origFetch;
  }
});



