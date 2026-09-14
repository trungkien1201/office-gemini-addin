"use strict";

const test = require("node:test");
const assert = require("node:assert/strict");
const fs = require("fs");
const path = require("path");
const os = require("os");

const {
  assetCache,
  AssetCache,
  imageProcessor,
  iconProvider,
  visualEngine,
  VisualEngine,
  TextbookAssetProvider,
  GeminiImageProvider,
  themeRegistry
} = require("../../src/design-engine");

test("Phase 3: Asset Cache & Deterministic Hashing", (t) => {
  const tmpDir = path.join(os.tmpdir(), `test_asset_cache_${Date.now()}`);
  const cache = new AssetCache(tmpDir);

  const key1 = cache.computeKey({
    sourceHash: "abc1234",
    width: 800,
    height: 600,
    cropStrategy: "cover",
    radius: 12
  });

  const key2 = cache.computeKey({
    sourceHash: "abc1234",
    width: 800,
    height: 600,
    cropStrategy: "cover",
    radius: 12
  });

  assert.equal(key1, key2, "Identical inputs must produce identical cache keys");

  // Save SVG
  const svgContent = "<svg><circle r='10'/></svg>";
  const savedPath = cache.set(key1, svgContent, "svg");
  assert.ok(fs.existsSync(savedPath));

  const retrieved = cache.get(key1);
  assert.ok(retrieved);
  assert.equal(retrieved.svgContent, svgContent);

  // Cleanup
  cache.clear();
  assert.equal(fs.existsSync(savedPath), false);
  try { fs.rmSync(tmpDir, { recursive: true, force: true }); } catch (_) {}
});

test("Phase 3: Image Processor - Dimension & Fallback Handling", async (t) => {
  const dummyBuf = Buffer.from("FAKE_IMAGE_DATA_FOR_TESTING");
  const res = await imageProcessor.processImage({
    input: dummyBuf,
    targetWidth: 800,
    targetHeight: 600,
    fit: "cover"
  });

  assert.ok(res.path && fs.existsSync(res.path));
  assert.equal(res.width, 800);
  assert.equal(res.height, 600);
  assert.equal(res.aspectRatio, 800 / 600);
});

test("Phase 3: IconProvider - Recoloring & Lucide Vectors", (t) => {
  assert.ok(iconProvider.hasIcon("book-open"));
  assert.ok(iconProvider.hasIcon("pencil"));
  assert.ok(iconProvider.hasIcon("lightbulb"));
  assert.ok(iconProvider.hasIcon("check-circle"));

  // Verify recoloring
  const blueSvg = iconProvider.getIconSvg("book-open", { color: "#1D4ED8", size: 64 });
  assert.ok(blueSvg.includes('stroke="#1D4ED8"'), "SVG must use specified theme stroke color");
  assert.ok(blueSvg.includes('width="64"'));

  const amberSvg = iconProvider.getIconSvg("pencil", { color: "#F59E0B", size: 48 });
  assert.ok(amberSvg.includes('stroke="#F59E0B"'));

  // Get icon asset
  const asset = iconProvider.getIconAsset("lightbulb", { color: "#0F766E", size: 96 });
  assert.equal(asset.type, "icon");
  assert.equal(asset.source, "iconify");
  assert.ok(asset.path && fs.existsSync(asset.path));
});

test("Phase 3: Visual Engine - Priority Resolution (Textbook -> Local -> Iconify -> Generated)", async (t) => {
  // Mock TeacherStorage
  const mockStorage = {
    getPageImagePath(projectId, pageNum) {
      const p = path.join(os.tmpdir(), `mock_page_${projectId}_${pageNum}.png`);
      if (!fs.existsSync(p)) {
        fs.writeFileSync(p, Buffer.from("MOCK_PNG_DATA"));
      }
      return p;
    }
  };

  const engine = new VisualEngine({ storage: mockStorage });
  const theme = themeRegistry.get("PRIMARY_PLAYFUL");

  // 1. Priority 1: Textbook source
  const textbookVis = await engine.resolveVisual(
    {
      type: "illustration",
      subject: "Tranh SGK Trang 44: Cái nơ",
      sourcePriority: ["textbook", "generated"]
    },
    { projectId: "p1", sourcePage: 44, theme }
  );

  assert.equal(textbookVis.source, "textbook");
  assert.equal(textbookVis.type, "image");
  assert.ok(textbookVis.path && fs.existsSync(textbookVis.path));

  // 2. Priority: Iconify
  const iconVis = await engine.resolveVisual(
    {
      type: "icon",
      subject: "book-open",
      sourcePriority: ["iconify"]
    },
    { projectId: "p1", theme }
  );

  assert.equal(iconVis.source, "iconify");
  assert.equal(iconVis.type, "icon");
  assert.ok(iconVis.svgContent.includes("<svg"));

  // 3. Fallback: Generated illustration
  const genVis = await engine.resolveVisual(
    {
      type: "illustration",
      subject: "Mô hình phân số một phần tư",
      sourcePriority: ["generated"]
    },
    { projectId: "p1", theme }
  );

  assert.equal(genVis.source, "generated");
  assert.ok(genVis.path && fs.existsSync(genVis.path));
  assert.equal(genVis.width, 800);
  assert.equal(genVis.height, 600);
});
