"use strict";

const test = require("node:test");
const assert = require("node:assert/strict");
const fs = require("fs");
const path = require("path");
const os = require("os");

const { imageProcessor } = require("../../src/design-engine/visuals/imageProcessor");

test("Phase E: ImageProcessor utilizes Sharp and libvips natively", async (t) => {
  assert.equal(imageProcessor.isSharpAvailable(), true, "Sharp must be available on Node v24 Windows");

  // Create a sample 400x200 test image using sharp
  const sharp = require("sharp");
  const testInputBuf = await sharp({
    create: {
      width: 400,
      height: 200,
      channels: 4,
      background: { r: 37, g: 99, b: 235, alpha: 1 }
    }
  }).png().toBuffer();

  // Test 1: Cover crop to 300x300
  const resCover = await imageProcessor.processImage({
    source: testInputBuf,
    targetWidth: 300,
    targetHeight: 300,
    fit: "cover",
    radius: 12
  });

  assert.ok(resCover.path && fs.existsSync(resCover.path));
  assert.equal(resCover.width, 300);
  assert.equal(resCover.height, 300);

  // Inspect processed image dimensions via sharp
  const metaCover = await sharp(resCover.path).metadata();
  assert.equal(metaCover.width, 300);
  assert.equal(metaCover.height, 300);

  // Test 2: Contain with background color
  const resContain = await imageProcessor.processImage({
    source: testInputBuf,
    targetWidth: 500,
    targetHeight: 500,
    fit: "contain",
    background: "#F8FAFC"
  });

  assert.ok(resContain.path && fs.existsSync(resContain.path));
  const metaContain = await sharp(resContain.path).metadata();
  assert.equal(metaContain.width, 500);
  assert.equal(metaContain.height, 500);

  // Test 3: Caching
  const resCached = await imageProcessor.processImage({
    source: testInputBuf,
    targetWidth: 300,
    targetHeight: 300,
    fit: "cover",
    radius: 12
  });
  assert.equal(resCached.cached, true, "Subsequent calls with same params must hit cache");
});
