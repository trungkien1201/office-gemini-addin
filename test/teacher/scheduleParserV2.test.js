"use strict";

const test = require("node:test");
const assert = require("node:assert/strict");
const fs = require("fs");
const path = require("path");

const {
  parseDocxScheduleV2,
  createScheduleItemV2,
  normalizeSubjectV2,
  extractLessonNumberAndPart,
  parseAdjustmentsV2,
  resolveLessonType
} = require("../../src/teacher/schedule-parser");

const {
  createTeachingProfileV2,
  validateTeachingProfileV2,
  migrateTeachingProfileV1ToV2
} = require("../../src/teacher/profile/teachingProfileV2");

const FIXTURE_PATH = path.join(__dirname, "../fixtures/lesson-plan/KE_HOACH_DAY_HOC_TUAN_1.docx");

test("Phase A - 1: DOCX parser V2 parses exactly 32 schedule rows from golden fixture", async () => {
  assert.ok(fs.existsSync(FIXTURE_PATH), "Fixture file must exist on disk");
  const buffer = fs.readFileSync(FIXTURE_PATH);

  const profile = createTeachingProfileV2({
    grade: 3,
    className: "3A",
    subjectBooks: {
      "Tiếng Việt": { series: "Kết nối tri thức với cuộc sống", volume: 1 },
      "Toán": { series: "Kết nối tri thức với cuộc sống", volume: 1 }
    }
  });

  const result = await parseDocxScheduleV2(buffer, { profile });

  // 1. Total rows
  assert.equal(result.diagnostics.totalRows, 32, "Total rows must be exactly 32");
  assert.equal(result.items.length, 32, "Items array length must be exactly 32");

  // 2. Specialist skip count
  assert.equal(result.diagnostics.specialistSkipped, 9, "Specialist skipped count must be 9");

  // 3. Processable count
  assert.equal(result.diagnostics.processableCount, 23, "Processable items count must be 23");

  // 4. Daily distribution: 7 / 7 / 4 / 7 / 7
  assert.deepEqual(result.diagnostics.dailyDistribution, {
    "Thứ Hai": 7,
    "Thứ Ba": 7,
    "Thứ Tư": 4,
    "Thứ Năm": 7,
    "Thứ Sáu": 7
  }, "Daily distribution must strictly match 7/7/4/7/7");

  // 5. Week metadata
  assert.equal(result.schedule.weekNumber, 1, "Week number must be 1");
  assert.equal(result.schedule.startDate, "2026-09-07", "Start date must be 2026-09-07");
  assert.equal(result.schedule.endDate, "2026-09-11", "End date must be 2026-09-11");
  assert.equal(result.schedule.headingYear, 2026, "Heading year must be 2026");
});

test("Phase A - 2: Merged cells vertical propagation across days and dates", async () => {
  const buffer = fs.readFileSync(FIXTURE_PATH);
  const result = await parseDocxScheduleV2(buffer);

  // Monday (items 0..6)
  for (let i = 0; i < 7; i++) {
    assert.equal(result.items[i].dayOfWeek, "Thứ Hai");
    assert.equal(result.items[i].teachingDate, "2026-09-07");
    assert.equal(result.items[i].schedulePeriod, i + 1);
  }

  // Tuesday (items 7..13)
  for (let i = 7; i < 14; i++) {
    assert.equal(result.items[i].dayOfWeek, "Thứ Ba");
    assert.equal(result.items[i].teachingDate, "2026-09-08");
    assert.equal(result.items[i].schedulePeriod, i - 7 + 1);
  }

  // Wednesday (items 14..17)
  for (let i = 14; i < 18; i++) {
    assert.equal(result.items[i].dayOfWeek, "Thứ Tư");
    assert.equal(result.items[i].teachingDate, "2026-09-09");
    assert.equal(result.items[i].schedulePeriod, i - 14 + 1);
  }

  // Thursday (items 18..24)
  for (let i = 18; i < 25; i++) {
    assert.equal(result.items[i].dayOfWeek, "Thứ Năm");
    assert.equal(result.items[i].teachingDate, "2026-09-10");
    assert.equal(result.items[i].schedulePeriod, i - 18 + 1);
  }

  // Friday (items 25..31)
  for (let i = 25; i < 32; i++) {
    assert.equal(result.items[i].dayOfWeek, "Thứ Sáu");
    assert.equal(result.items[i].teachingDate, "2026-09-11");
    assert.equal(result.items[i].schedulePeriod, i - 25 + 1);
  }
});

test("Phase A - 3: Subject normalization preserves original and extracts tags", () => {
  const tvTc = normalizeSubjectV2("Tiếng Việt(TC)");
  assert.equal(tvTc.canonicalSubject, "Tiếng Việt");
  assert.equal(tvTc.originalSubject, "Tiếng Việt(TC)");
  assert.ok(tvTc.tags.includes("TC"));

  const tvDashTc = normalizeSubjectV2("T.Việt-TC");
  assert.equal(tvDashTc.canonicalSubject, "Tiếng Việt");
  assert.equal(tvDashTc.originalSubject, "T.Việt-TC");
  assert.ok(tvDashTc.tags.includes("TC"));

  const mathTcAi = normalizeSubjectV2("Toán (TC-AI)");
  assert.equal(mathTcAi.canonicalSubject, "Toán");
  assert.equal(mathTcAi.originalSubject, "Toán (TC-AI)");
  assert.ok(mathTcAi.tags.includes("TC"));
  assert.ok(mathTcAi.tags.includes("AI"));

  const gdtcStar = normalizeSubjectV2("GDTC*");
  assert.equal(gdtcStar.canonicalSubject, "GDTC");
  assert.equal(gdtcStar.originalSubject, "GDTC*");
  assert.ok(gdtcStar.tags.includes("*"));
});

test("Phase A - 4: Specialist skipping requires GVBM marker or profile ownership", () => {
  // GDTC* is skipped only because lesson title is "GVBM dạy", not because of "*"
  const itemWithMarker = createScheduleItemV2({
    rawSubject: "GDTC*",
    rawTitle: "GVBM dạy"
  });
  assert.equal(itemWithMarker.generationPolicy, "SKIP_SPECIALIST");
  assert.equal(itemWithMarker.isSpecialist, true);
  assert.equal(itemWithMarker.specialistReason.code, "SPECIALIST_MARKER");

  // GDTC with a real title is NOT skipped if profile didn't mark it
  const itemWithoutMarker = createScheduleItemV2({
    rawSubject: "GDTC*",
    rawTitle: "Bài 1: Đội hình đội ngũ",
    profile: { subjectOwnership: { "GDTC": "homeroom" } }
  });
  assert.equal(itemWithoutMarker.generationPolicy, "GENERATE");
  assert.equal(itemWithoutMarker.isSpecialist, false);
});

test("Phase A - 5: Distinct period, lessonPart, and integrationPart separation", () => {
  // Row 10: schedulePeriod=3, lessonPart=T3
  const row10 = extractLessonNumberAndPart("Bài 1: (T3):Nghe-viết: Em yêu mùa hè");
  assert.equal(row10.lessonNumber, 1);
  assert.equal(row10.lessonPart, "T3");
  assert.equal(row10.normalizedTitle, "Nghe-viết: Em yêu mùa hè");

  // Row 19: schedulePeriod=1, lessonPart=T3
  const row19 = extractLessonNumberAndPart("Bài 2:  (T3):Từ ngữ chỉ sự vật, hoạt động. Câu giới thiệu, câu nêu hoạt động");
  assert.equal(row19.lessonNumber, 2);
  assert.equal(row19.lessonPart, "T3");

  // Row 28: schedulePeriod=3, lessonPart=T4
  const row28 = extractLessonNumberAndPart("Bài 2: (T4): LT: Viết tin nhắn");
  assert.equal(row28.lessonNumber, 2);
  assert.equal(row28.lessonPart, "T4");
  assert.equal(row28.normalizedTitle, "LT: Viết tin nhắn");

  // Row 30: TNXH lessonPart=T2 and STEM integrationPart=T1 must NOT overwrite each other
  const row30Item = createScheduleItemV2({
    rawSubject: "TNXH",
    rawTitle: "Bài1: Họ hàng và những ngày kỉ niệm của gia đình (T2)",
    rawAdjustment: "Bài học STEM (T1)"
  });
  assert.equal(row30Item.lessonPart, "T2", "lessonPart must be T2");
  assert.equal(row30Item.parsedAdjustments.integrationPart, "T1", "STEM integrationPart must be T1");
  assert.equal(row30Item.lessonType, "integrated_stem");
});

test("Phase A - 6: Local education (GDĐP) adjustment parsed with province and topic", () => {
  const adj = parseAdjustmentsV2("Tích hợp GDĐP: Giới thiệu về cây ăn quả là đặc sản của tỉnh Bắc Ninh");
  assert.equal(adj.type, "local_education");
  assert.equal(adj.province, "Bắc Ninh");
  assert.equal(adj.sourceRequired, true);
  assert.ok(adj.topic.includes("cây ăn quả"));
});

test("Phase A - 7: Detailed lesson type resolver pedagogical accuracy", () => {
  // Tiếng Việt Reading
  const resReading = resolveLessonType({
    canonicalSubject: "Tiếng Việt",
    lessonTitle: "Ngày gặp lại",
    lessonPart: "T1"
  });
  assert.equal(resReading.lessonType, "reading");

  // Tiếng Việt Reading Practice (TC)
  const resTcReading = resolveLessonType({
    canonicalSubject: "Tiếng Việt",
    lessonTitle: "Luyện đọc: Ngày gặp lại",
    tags: ["TC"]
  });
  assert.equal(resTcReading.lessonType, "reading_practice");

  // Tiếng Việt Spelling Listen-Write
  const resSpelling = resolveLessonType({
    canonicalSubject: "Tiếng Việt",
    lessonTitle: "Nghe-viết: Em yêu mùa hè",
    lessonPart: "T3"
  });
  assert.equal(resSpelling.lessonType, "spelling_listen_write");

  // Tiếng Việt Vocabulary & Grammar
  const resVocab = resolveLessonType({
    canonicalSubject: "Tiếng Việt",
    lessonTitle: "Từ ngữ chỉ sự vật, hoạt động",
    lessonPart: "T3"
  });
  assert.equal(resVocab.lessonType, "vocabulary_grammar");

  // Tiếng Việt Writing
  const resWriting = resolveLessonType({
    canonicalSubject: "Tiếng Việt",
    lessonTitle: "LT: Viết tin nhắn",
    lessonPart: "T4"
  });
  assert.equal(resWriting.lessonType, "writing");

  // Toán Practice vs Concept vs Reinforcement
  const resMathPractice = resolveLessonType({
    canonicalSubject: "Toán",
    lessonTitle: "Ôn tập các số đến 1000",
    lessonPart: "T1"
  });
  assert.equal(resMathPractice.lessonType, "practice");

  const resMathReinforcement = resolveLessonType({
    canonicalSubject: "Toán",
    lessonTitle: "Luyện tập chung",
    tags: ["TC", "AI"]
  });
  assert.equal(resMathReinforcement.lessonType, "reinforcement");

  const resMathConcept = resolveLessonType({
    canonicalSubject: "Toán",
    lessonTitle: "Tìm số hạng trong một tổng"
  });
  assert.equal(resMathConcept.lessonType, "concept");

  // HĐTN types
  const resFlag = resolveLessonType({ canonicalSubject: "HĐTN", lessonTitle: "Sinh hoạt dưới cờ" });
  assert.equal(resFlag.lessonType, "flag_ceremony");

  const resThematic = resolveLessonType({ canonicalSubject: "HĐTN", lessonTitle: "HĐTCĐ: Chân dung em" });
  assert.equal(resThematic.lessonType, "thematic_activity");

  const resMeeting = resolveLessonType({ canonicalSubject: "HĐTN", lessonTitle: "Sinh hoạt lớp: Nét riêng của mỗi người" });
  assert.equal(resMeeting.lessonType, "class_meeting");

  // Thư viện
  const resLibPrep = resolveLessonType({ canonicalSubject: "Thư viện", lessonTitle: "Chuẩn bị thư viện" });
  assert.equal(resLibPrep.lessonType, "library_preparation");
});

test("Phase A - 8: TeachingProfileV2 blocks missing grade and does not infer grade", () => {
  // Empty profile
  const emptyProfile = createTeachingProfileV2({});
  const valEmpty = validateTeachingProfileV2(emptyProfile);
  assert.equal(valEmpty.ready, false);
  assert.ok(valEmpty.blockingIssues.some(i => i.code === "GRADE_NOT_CONFIGURED"));

  // Profile with grade 3 but missing textbook for core subjects
  const profiledWithoutBooks = createTeachingProfileV2({ grade: 3 });
  const valNoBooks = validateTeachingProfileV2(profiledWithoutBooks);
  assert.equal(valNoBooks.ready, false);
  assert.ok(valNoBooks.blockingIssues.some(i => i.code === "BOOK_SERIES_MISSING"));

  // Valid profile
  const validProfile = createTeachingProfileV2({
    grade: 3,
    className: "3A",
    subjectBooks: {
      "Tiếng Việt": { series: "Kết nối tri thức với cuộc sống", volume: 1 },
      "Toán": { series: "Kết nối tri thức với cuộc sống", volume: 1 }
    }
  });
  const valValid = validateTeachingProfileV2(validProfile);
  assert.equal(valValid.ready, true);
  assert.equal(valValid.blockingIssues.length, 0);
});
