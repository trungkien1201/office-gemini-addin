"use strict";

const test = require("node:test");
const assert = require("node:assert/strict");
const fs = require("fs");
const path = require("path");
const os = require("os");

const {
  createVisualEngine,
  buildPowerPointModel,
  TextbookAssetProvider
} = require("../../src/design-engine");

const { TeacherStorage } = require("../../src/teacher/storage");
const { TeacherDatabase } = require("../../src/teacher/db");

test("Phase B & C: createVisualEngine creates isolated instances per job", (t) => {
  const tmpRoot1 = path.join(os.tmpdir(), `test_ve_di_1_${Date.now()}`);
  const tmpRoot2 = path.join(os.tmpdir(), `test_ve_di_2_${Date.now()}`);
  const storage1 = new TeacherStorage(tmpRoot1);
  const storage2 = new TeacherStorage(tmpRoot2);

  const ve1 = createVisualEngine({ storage: storage1 });
  const ve2 = createVisualEngine({ storage: storage2 });

  assert.notEqual(ve1, ve2, "Factory must create distinct instances");
  assert.equal(ve1.textbookProvider.storage, storage1);
  assert.equal(ve2.textbookProvider.storage, storage2);

  fs.rmSync(tmpRoot1, { recursive: true, force: true });
  fs.rmSync(tmpRoot2, { recursive: true, force: true });
});

test("Phase B & C: TextbookAssetProvider resolves page image by number, query string and FTS", async (t) => {
  const tmpRoot = path.join(os.tmpdir(), `test_tb_asset_${Date.now()}`);
  const storage = new TeacherStorage(tmpRoot);
  const db = new TeacherDatabase(":memory:");
  const projectId = "proj-test-sgk";

  // Create mock page 44 image file
  const page44Path = storage.getPageImagePath(projectId, 44);
  fs.writeFileSync(page44Path, Buffer.from("DUMMY_PNG_PAGE_44"));

  // Add source page and FTS entry in DB
  const sourceId = db.addSource(projectId, "sgk_tv1.pdf", "pdf", 2048, 50, "mock/path");
  db.addSourcePage(sourceId, projectId, 44, "Trang 44", "Làm quen với cái nơ và ca nô.", page44Path);

  const provider = new TextbookAssetProvider(storage, db);

  // 1. Search by explicit pageNumber
  const byPage = await provider.findAssets({ projectId, pageNumber: 44 });
  assert.equal(byPage.length, 1);
  assert.equal(byPage[0].pageNumber, 44);
  assert.equal(byPage[0].type, "page");
  assert.equal(byPage[0].source, "textbook");
  assert.equal(byPage[0].path, page44Path);

  // 2. Search by semantic query containing "Trang 44"
  const byQuery = await provider.search("Tranh SGK Trang 44: Cái nơ", { projectId });
  assert.equal(byQuery.length, 1);
  assert.equal(byQuery[0].pageNumber, 44);

  // 3. Search by semantic keyword using FTS
  const byFts = await provider.findAssets({ projectId, semanticQuery: "cái nơ" });
  assert.equal(byFts.length, 1);
  assert.equal(byFts[0].pageNumber, 44);

  fs.rmSync(tmpRoot, { recursive: true, force: true });
});

test("Phase B & C: buildPowerPointModel uses injected visualEngine to resolve real textbook assets", async (t) => {
  const tmpRoot = path.join(os.tmpdir(), `test_bp_di_${Date.now()}`);
  const storage = new TeacherStorage(tmpRoot);
  const db = new TeacherDatabase(":memory:");
  const projectId = "proj-bp-test";

  // Create page 45 mock image
  const page45Path = storage.getPageImagePath(projectId, 45);
  fs.writeFileSync(page45Path, Buffer.from("MOCK_PNG_PAGE_45"));

  const customVe = createVisualEngine({ storage, db });

  const deckIntent = {
    deckId: projectId,
    topic: "Bài 19: n - nh",
    subject: "Tiếng Việt",
    grade: 1,
    slides: [
      {
        slideId: "slide-sgk",
        slideNumber: 1,
        purpose: "introduce_letter",
        title: "Làm quen với âm n",
        content: { keyword: "n", example: "nơ" },
        metadata: { sourcePage: 45 },
        visualIntent: {
          type: "illustration",
          subject: "Tranh SGK Trang 45: Cái nơ",
          sourcePriority: ["textbook", "asset_library", "generated"]
        }
      }
    ]
  };

  const model = await buildPowerPointModel({
    deckIntent,
    storage,
    visualEngine: customVe
  });

  assert.equal(model.slides.length, 1);
  const slide = model.slides[0];
  const imageElement = slide.elements.find(e => e.type === "image");
  assert.ok(imageElement, "Slide must contain an image element");
  assert.ok(imageElement.imagePath === page45Path || imageElement.sourcePath === page45Path, "Must resolve exact textbook page image from storage, not SVG fallback");

  fs.rmSync(tmpRoot, { recursive: true, force: true });
});
