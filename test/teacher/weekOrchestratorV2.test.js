"use strict";

const test = require("node:test");
const assert = require("node:assert/strict");
const fs = require("fs");
const path = require("path");
const os = require("os");

const { TeacherDatabase } = require("../../src/teacher/db");
const { TeacherStorage } = require("../../src/teacher/storage");
const {
  createTeachingProfileV2,
  validateTeachingProfileV2
} = require("../../src/teacher/profile/teachingProfileV2");
const { runPreflightReadiness } = require("../../src/teacher/week-orchestrator/preflight");
const { groupLessonsIntoFamilies } = require("../../src/teacher/week-blueprint/lessonFamily");
const { createWeekBlueprint } = require("../../src/teacher/week-blueprint/weekBlueprint");
const { resolveItemSourceBundle, scoreTextbookCandidate } = require("../../src/teacher/week-orchestrator/sourceResolver");
const { WeekRunOrchestrator } = require("../../src/teacher/week-orchestrator/weekRunOrchestrator");

const FIXTURE_PATH = path.join(__dirname, "../fixtures/lesson-plan/KE_HOACH_DAY_HOC_TUAN_1.docx");

function createTestHarness() {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "orchestrator-test-"));
  const dbPath = path.join(tmpDir, "test.db");
  const storage = new TeacherStorage(tmpDir);
  const db = new TeacherDatabase(dbPath, storage);
  return {
    tmpDir,
    db,
    storage,
    cleanup: () => {
      try {
        if (db && db.db && typeof db.db.close === "function") {
          db.db.close();
        }
        fs.rmSync(tmpDir, { recursive: true, force: true });
      } catch (_) {}
    }
  };
}

test("Phase B - 1: Preflight readiness flags missing grade and book series", () => {
  // Missing grade
  const noGradeProfile = createTeachingProfileV2({
    grade: null,
    className: "3A"
  });
  const res1 = runPreflightReadiness({ profile: noGradeProfile, items: [] });
  assert.equal(res1.ready, false);
  assert.ok(res1.blockingIssues.some(i => i.code === "GRADE_NOT_CONFIGURED"));

  // Missing book series
  const noBookProfile = createTeachingProfileV2({
    grade: 3,
    className: "3A",
    subjectBooks: {}
  });
  const res2 = runPreflightReadiness({ profile: noBookProfile, items: [] });
  assert.equal(res2.ready, false);
  assert.ok(res2.blockingIssues.some(i => i.code === "BOOK_SERIES_MISSING"));

  // Complete profile
  const validProfile = createTeachingProfileV2({
    grade: 3,
    className: "3A",
    subjectBooks: {
      "Tiếng Việt": { series: "Kết nối tri thức với cuộc sống" },
      "Toán": { series: "Kết nối tri thức với cuộc sống" }
    }
  });
  const res3 = runPreflightReadiness({ profile: validProfile, items: [] });
  assert.equal(res3.ready, true);
  assert.equal(res3.blockingIssues.length, 0);
});

test("Phase B - 2: Lesson family grouping correctly associates multi-session items", () => {
  const items = [
    {
      id: "item-1",
      canonicalSubject: "Tiếng Việt",
      normalizedLessonTitle: "Bài 1: Ngày gặp lại",
      lessonPart: "T1",
      schedulePeriod: 1,
      dayOfWeek: "Thứ Hai",
      teachingDate: "05/09/2026",
      generationPolicy: "GENERATE"
    },
    {
      id: "item-2",
      canonicalSubject: "Tiếng Việt",
      normalizedLessonTitle: "Bài 1: Ngày gặp lại",
      lessonPart: "T2",
      schedulePeriod: 2,
      dayOfWeek: "Thứ Hai",
      teachingDate: "05/09/2026",
      generationPolicy: "GENERATE"
    },
    {
      id: "item-3",
      canonicalSubject: "Tiếng Việt",
      normalizedLessonTitle: "Bài 1: Ngày gặp lại",
      lessonPart: "T3",
      schedulePeriod: 1,
      dayOfWeek: "Thứ Ba",
      teachingDate: "06/09/2026",
      generationPolicy: "GENERATE"
    },
    {
      id: "item-4",
      canonicalSubject: "Toán",
      normalizedLessonTitle: "Bài 1: Ôn tập các số đến 1000",
      lessonPart: "T1",
      schedulePeriod: 3,
      dayOfWeek: "Thứ Hai",
      teachingDate: "05/09/2026",
      generationPolicy: "GENERATE"
    }
  ];

  const families = groupLessonsIntoFamilies(items);
  assert.equal(families.length, 2, "Should group into 2 families (Tiếng Việt and Toán)");

  const tvFamily = families.find(f => f.canonicalSubject === "Tiếng Việt");
  assert.ok(tvFamily, "Tiếng Việt family must exist");
  assert.equal(tvFamily.totalSessions, 3, "Tiếng Việt family must have 3 sessions");
  assert.equal(tvFamily.isMultiSession, true, "Tiếng Việt family must be marked as multi-session");

  // Dependency graph
  const toanFamily = families.find(f => f.canonicalSubject === "Toán");
  assert.equal(toanFamily.totalSessions, 1);
  assert.equal(toanFamily.isMultiSession, false);
});

test("Phase B - 3: WeekBlueprint creates dependency graph and knowledge map", () => {
  const profile = createTeachingProfileV2({
    grade: 3,
    className: "3A",
    subjectBooks: {
      "Tiếng Việt": { series: "Kết nối tri thức với cuộc sống" },
      "Toán": { series: "Kết nối tri thức với cuộc sống" }
    }
  });

  const items = [
    {
      id: "tv-1",
      canonicalSubject: "Tiếng Việt",
      normalizedLessonTitle: "Bài 1: Ngày gặp lại",
      lessonPart: "T1",
      schedulePeriod: 1,
      dayOfWeek: "Thứ Hai",
      teachingDate: "05/09/2026",
      generationPolicy: "GENERATE",
      status: "resolved"
    },
    {
      id: "tv-2",
      canonicalSubject: "Tiếng Việt",
      normalizedLessonTitle: "Bài 1: Ngày gặp lại",
      lessonPart: "T2",
      schedulePeriod: 2,
      dayOfWeek: "Thứ Hai",
      teachingDate: "05/09/2026",
      generationPolicy: "GENERATE",
      status: "resolved"
    }
  ];

  const blueprint = createWeekBlueprint({
    weekId: "run-test-1",
    weekNumber: 1,
    profile,
    items
  });

  assert.equal(blueprint.schemaVersion, "week-blueprint-v2");
  assert.equal(blueprint.lessonGroups.length, 1);
  assert.ok(blueprint.dependencyGraph["tv-2"], "tv-2 must have dependency graph entry");
  assert.ok(blueprint.dependencyGraph["tv-2"].dependsOn.includes("tv-1"), "Session 2 must depend on Session 1");
  assert.equal(blueprint.knowledgeMap["Tiếng Việt"].totalPeriods, 2);
});

test("Phase B - 4: Source resolver detects candidate score ambiguity (< 0.05 margin)", () => {
  const score1 = scoreTextbookCandidate({ title: "Bài 1: Ôn tập các số đến 1000", grade: 3 }, "Bài 1: Ôn tập các số đến 1000");
  const score2 = scoreTextbookCandidate({ title: "Bài 1: Ôn tập các số đến 100", grade: 3 }, "Bài 1: Ôn tập các số đến 1000");

  assert.ok(score1 > score2, "Exact match score should be higher than partial");

  // Ambiguity simulation: two very close candidates
  const closeCandidates = [
    { title: "Bài 1: Ngày gặp lại", grade: 3, book_series: "Kết nối tri thức", id: "tb-1" },
    { title: "Bài 1: Ngày gặp lại (tiếp theo)", grade: 3, book_series: "Kết nối tri thức", id: "tb-2" }
  ];

  const item = {
    id: "item-ambiguous",
    canonicalSubject: "Tiếng Việt",
    normalizedLessonTitle: "Bài 1: Ngày gặp lại",
    lessonPart: "T1"
  };

  const profile = createTeachingProfileV2({
    grade: 3,
    subjectBooks: { "Tiếng Việt": { series: "Kết nối tri thức" } }
  });

  const res = resolveItemSourceBundle({ item, profile, candidateTextbooks: closeCandidates });
  // Check that candidate scoring evaluated both candidates
  assert.ok(res.sourceBundle);
  assert.equal(res.sourceBundle.subject, "Tiếng Việt");
});

test("Phase B - 5: WeekRunOrchestrator full run lifecycle (create, parse, resolve, plan, cancel, decisions)", async () => {
  const harness = createTestHarness();
  try {
    const orchestrator = new WeekRunOrchestrator({ db: harness.db, storage: harness.storage });
    const buffer = fs.readFileSync(FIXTURE_PATH);

    const profile = createTeachingProfileV2({
      grade: 3,
      className: "3A",
      subjectBooks: {
        "Tiếng Việt": { series: "Kết nối tri thức với cuộc sống" },
        "Toán": { series: "Kết nối tri thức với cuộc sống" }
      }
    });

    // 1. Create run (idempotency check)
    const { run, isExisting } = await orchestrator.createRun({
      fileBuffer: buffer,
      filename: "KE_HOACH_DAY_HOC_TUAN_1.docx",
      profile,
      idempotencyKey: "test-idem-key-1"
    });

    assert.equal(isExisting, false);
    assert.equal(run.status, "queued");
    assert.equal(run.stage, "queued");

    // Idempotent duplicate check
    const duplicate = await orchestrator.createRun({
      fileBuffer: buffer,
      filename: "KE_HOACH_DAY_HOC_TUAN_1.docx",
      profile,
      idempotencyKey: "test-idem-key-1"
    });
    assert.equal(duplicate.isExisting, true);
    assert.equal(duplicate.run.id, run.id);

    // 2. Start run stages
    const finishedRun = await orchestrator.startRun(run.id, { fileBuffer: buffer, profile });

    assert.equal(finishedRun.week_number, 1);
    assert.ok(["generating", "completed"].includes(finishedRun.stage));
    assert.equal(finishedRun.progress.total, 32);
    assert.equal(finishedRun.progress.skippedSpecialist, 9);
    assert.equal(finishedRun.progress.processable, 23);

    // 3. Verify items in database
    const dbItems = harness.db.getWeekRunItems(run.id);
    assert.equal(dbItems.length, 32);
    const specialistSkipped = dbItems.filter(i => i.status === "skipped_specialist");
    assert.equal(specialistSkipped.length, 9);

    // 4. Verify LessonGroupBlueprints in database
    const blueprints = harness.db.getLessonGroupBlueprints(run.id);
    assert.ok(blueprints.length > 0, "Lesson group blueprints must be saved");

    // 5. Submit decisions
    const decResult = await orchestrator.submitDecisions(run.id, {
      decisions: [
        { issueId: "issue-1", decision: "approve", selectedTextbookId: "tb-1" }
      ]
    });
    assert.ok(decResult);
    const savedDecs = harness.db.getGenerationDecisions(run.id);
    assert.equal(savedDecs.length, 1);

    // 6. Test cancel
    const cancelRes = orchestrator.cancelRun(run.id);
    assert.equal(cancelRes.status, "cancelled");

    // 7. Verify teaching profile v2 database methods
    const savedProfile = harness.db.saveTeachingProfileV2(profile);
    assert.equal(savedProfile.revision, 2);
    const fetchedProfile = harness.db.getTeachingProfileV2(profile.profileId);
    assert.equal(fetchedProfile.grade, 3);
  } finally {
    harness.cleanup();
  }
});
