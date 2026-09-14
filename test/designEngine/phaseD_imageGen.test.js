"use strict";

const test = require("node:test");
const assert = require("node:assert/strict");

const os = require("os");
const fs = require("fs");
const path = require("path");
const {
  buildEducationalImagePrompt,
  GeminiImageProvider
} = require("../../src/design-engine/visuals/imageProvider");
const { AssetCache } = require("../../src/design-engine/visuals/assetCache");

test("Phase D: buildEducationalImagePrompt ensures child-friendly and no-text prompt", (t) => {
  const promptGrade1 = buildEducationalImagePrompt({
    subject: "cái nơ đỏ",
    grade: 1
  });

  assert.ok(promptGrade1.includes("cái nơ đỏ"));
  assert.ok(promptGrade1.includes("no text"));
  assert.ok(promptGrade1.includes("no words"));
  assert.ok(promptGrade1.includes("child-friendly"));

  const promptSecondary = buildEducationalImagePrompt({
    subject: "tế bào thực vật",
    grade: 7
  });
  assert.ok(promptSecondary.includes("tế bào thực vật"));
  assert.ok(promptSecondary.includes("textbook quality"));
});

test("Phase D: GeminiImageProvider uses real AI service when available and caches output", async (t) => {
  let callCount = 0;
  const mockAiService = {
    async generateImage({ prompt, aspectRatio, model }) {
      callCount++;
      return {
        buffer: Buffer.from("AI_GENERATED_PNG_PIXELS"),
        model
      };
    }
  };

  const tempDir = fs.mkdtempSync(path.join(os.tmpdir(), "gemini-d1-"));
  const isolatedCache = new AssetCache(tempDir);
  const provider = new GeminiImageProvider(mockAiService, isolatedCache);

  // First call: calls mockAiService
  const res1 = await provider.generate({
    subject: "con mèo",
    grade: 1,
    aspectRatio: "16:9"
  });

  assert.equal(callCount, 1);
  assert.equal(res1.realAi, true);
  assert.equal(res1.source, "generated");

  // Second call with same parameters: must hit cache without incrementing callCount
  const res2 = await provider.generate({
    subject: "con mèo",
    grade: 1,
    aspectRatio: "16:9"
  });

  assert.equal(callCount, 1, "Second call must be served from cache");
  assert.equal(res2.cached, true);

  try { fs.rmSync(tempDir, { recursive: true, force: true }); } catch (_) {}
});

test("Phase D: GeminiImageProvider gracefully falls back to SVG placeholder when AI service throws", async (t) => {
  const failingAiService = {
    async generateImage() {
      throw new Error("API rate limit exceeded");
    }
  };

  const tempDir = fs.mkdtempSync(path.join(os.tmpdir(), "gemini-d2-"));
  const isolatedCache = new AssetCache(tempDir);
  const provider = new GeminiImageProvider(failingAiService, isolatedCache);
  const res = await provider.generate("quả bóng");

  assert.ok(res);
  assert.equal(res.source, "generated");
  assert.equal(res.fallback, true);
  assert.ok(res.path && res.path.endsWith(".svg"));

  try { fs.rmSync(tempDir, { recursive: true, force: true }); } catch (_) {}
});
