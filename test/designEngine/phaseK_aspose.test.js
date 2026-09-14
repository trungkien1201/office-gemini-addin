"use strict";

const { test } = require("node:test");
const assert = require("node:assert/strict");
const fs = require("fs");
const path = require("path");
const pptxgen = require("pptxgenjs");
const { AsposeClient, asposeClient } = require("../../src/design-engine/powerpoint/asposeClient");

test("Phase K: Aspose Service client & OOXML validation with graceful fallback", async () => {
  const client = new AsposeClient();

  // 1. Non-existent file validation
  const missingRes = await client.validatePresentation({ pptxPath: "non_existent_file_12345.pptx" });
  assert.equal(missingRes.valid, false);

  // 2. Corrupt file validation
  const tmpDir = path.join(__dirname, "../../tmp");
  if (!fs.existsSync(tmpDir)) fs.mkdirSync(tmpDir, { recursive: true });

  const corruptPath = path.join(tmpDir, "corrupt_test.pptx");
  fs.writeFileSync(corruptPath, "This is not a zip file or pptx archive!");

  const corruptRes = await client.validatePresentation({ pptxPath: corruptPath });
  assert.equal(corruptRes.valid, false);

  // 3. Valid PPTX file validation
  const validPath = path.join(tmpDir, "valid_test.pptx");
  const pres = new pptxgen();
  const slide = pres.addSlide();
  slide.addText("Tiếng Việt Lớp 1", { x: 1, y: 1, w: 8, h: 1 });
  await pres.writeFile({ fileName: validPath });

  const validRes = await client.validatePresentation({ pptxPath: validPath });
  assert.equal(validRes.valid, true);

  // 4. Enhance graceful degradation
  const enhanceRes = await client.enhancePresentation({
    pptxPath: validPath,
    animationPlan: [{ targetId: "test", effect: "fade" }]
  });
  assert.equal(enhanceRes.success, true);
  assert.ok(enhanceRes.outputPath);

  // 5. Render slides response format
  const renderRes = await client.renderSlides({ pptxPath: validPath, slideIndexes: [0, 1] });
  assert.ok(Array.isArray(renderRes.images));
  assert.equal(renderRes.images.length, 2);
  assert.equal(renderRes.images[0].slideIndex, 0);

  // Cleanup
  try {
    if (fs.existsSync(corruptPath)) fs.unlinkSync(corruptPath);
    if (fs.existsSync(validPath)) fs.unlinkSync(validPath);
  } catch (_) {}
});
