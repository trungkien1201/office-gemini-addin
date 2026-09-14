"use strict";

const test = require("node:test");
const assert = require("node:assert/strict");
const fs = require("fs");
const path = require("path");
const os = require("os");

const {
  VisualEngine,
  TextbookAssetProvider,
  createVisualEngine
} = require("../../src/design-engine");
const { TeacherAiService } = require("../../src/teacher/aiService");
const { AssetCache } = require("../../src/design-engine/visuals/assetCache");
const sharp = require("sharp");

test("Phase 2: TeacherAiService.generateImage returns realAi: true for real API and realAi: false for SVG fallback", async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "phase2-ai-"));
  const mockStorage = {
    getImagePath: (pId, fname) => path.join(tmpDir, fname)
  };

  // 1. Mock real provider response with base64 PNG
  const validPngBuffer = await sharp({
    create: { width: 100, height: 100, channels: 4, background: { r: 255, g: 0, b: 0, alpha: 1 } }
  }).png().toBuffer();

  const mockAiService = new TeacherAiService({
    routerBaseUrl: "http://127.0.0.1:9999/v1",
    routerApiKey: "sk-test-valid",
    fetchImpl: async () => ({
      ok: true,
      json: async () => ({
        data: [{ b64_json: validPngBuffer.toString("base64") }]
      })
    })
  });

  // Temporarily override storage getter in test
  const originalStorage = require("../../src/teacher/storage").getTeacherStorage;
  require("../../src/teacher/storage").getTeacherStorage = () => mockStorage;

  try {
    const realRes = await mockAiService.generateImage({
      projectId: "test-p1",
      prompt: "con mèo tam thể"
    });

    assert.equal(realRes.realAi, true, "Must be flagged realAi: true");
    assert.equal(realRes.fallback, false, "Must not be fallback");
    assert.equal(realRes.mimeType, "image/png");
    assert.ok(fs.existsSync(realRes.localPath));

    // 2. Offline / failing provider must strictly return realAi: false and fallback: true
    const failingAiService = new TeacherAiService({
      routerApiKey: "sk-test-fail",
      fetchImpl: async () => { throw new Error("Network timeout"); }
    });

    const fallbackRes = await failingAiService.generateImage({
      projectId: "test-p1",
      prompt: "cái nơ đỏ"
    });

    assert.equal(fallbackRes.realAi, false, "SVG fallback must never be marked realAi: true");
    assert.equal(fallbackRes.fallback, true, "Must be marked fallback: true");
    assert.equal(fallbackRes.mimeType, "image/svg+xml");
    assert.ok(fs.existsSync(fallbackRes.localPath));
    const content = fs.readFileSync(fallbackRes.localPath, "utf-8");
    assert.ok(content.includes("<svg"), "Must be a valid SVG document");
  } finally {
    require("../../src/teacher/storage").getTeacherStorage = originalStorage;
    try { fs.rmSync(tmpDir, { recursive: true, force: true }); } catch (_) {}
  }
});

test("Phase 2: TextbookAssetProvider crops region with bbox and preserves metadata", async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "phase2-sgk-"));
  const pageFile = path.join(tmpDir, "page_44.png");

  // Create a 1280x720 dummy textbook page
  await sharp({
    create: { width: 1280, height: 720, channels: 4, background: { r: 240, g: 240, b: 240, alpha: 1 } }
  }).png().toFile(pageFile);

  const mockStorage = {
    getPageImagePath: (pId, pageNum) => pageFile,
    getImagePath: (pId, fname) => path.join(tmpDir, fname)
  };

  const provider = new TextbookAssetProvider(mockStorage);

  // Search with explicit bbox for region "Cái nơ"
  const bbox = { x: 100, y: 150, width: 300, height: 200 };
  const assets = await provider.findAssets({
    projectId: "proj-1",
    pageNumber: 44,
    semanticQuery: "Tranh SGK Trang 44: Cái nơ",
    bbox
  });

  assert.equal(assets.length, 1);
  const asset = assets[0];
  assert.equal(asset.type, "crop");
  assert.equal(asset.extractionMethod, "bbox_crop");
  assert.equal(asset.width, 300);
  assert.equal(asset.height, 200);
  assert.ok(fs.existsSync(asset.path), "Cropped file must exist on disk");

  const meta = await sharp(asset.path).metadata();
  assert.equal(meta.width, 300);
  assert.equal(meta.height, 200);

  try { fs.rmSync(tmpDir, { recursive: true, force: true }); } catch (_) {}
});

test("Phase 2: VisualEngine.prepareVisualAsset resizes and crops image to target box without distortion", async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "phase2-sharp-"));
  const inputPortrait = path.join(tmpDir, "portrait.png");

  // Create portrait image 400x800 (aspect ratio 0.5)
  await sharp({
    create: { width: 400, height: 800, channels: 4, background: { r: 50, g: 150, b: 250, alpha: 1 } }
  }).png().toFile(inputPortrait);

  const engine = new VisualEngine({
    cache: new AssetCache(tmpDir)
  });

  const rawAsset = {
    assetId: "raw-1",
    path: inputPortrait,
    type: "image",
    width: 400,
    height: 800,
    aspectRatio: 0.5
  };

  // Target landscape box: 600x300 (aspect ratio 2.0) with rounded corners
  const prepared = await engine.prepareVisualAsset(rawAsset, {
    targetWidth: 600,
    targetHeight: 300,
    fit: "cover",
    radius: 16
  });

  assert.ok(prepared.processed, "Asset must be marked processed");
  assert.equal(prepared.width, 600);
  assert.equal(prepared.height, 300);
  assert.equal(prepared.aspectRatio, 2.0);
  assert.ok(fs.existsSync(prepared.path));

  const meta = await sharp(prepared.path).metadata();
  assert.equal(meta.width, 600);
  assert.equal(meta.height, 300);

  try { fs.rmSync(tmpDir, { recursive: true, force: true }); } catch (_) {}
});
