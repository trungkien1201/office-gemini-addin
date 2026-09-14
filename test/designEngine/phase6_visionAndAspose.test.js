"use strict";

const test = require("node:test");
const assert = require("node:assert/strict");

const { asposeClient, AsposeClient } = require("../../src/design-engine/powerpoint/asposeClient");
const { VisionReviewService, VisionReviewSchema } = require("../../src/design-engine/qa/visionReview");
const { TeacherAiService } = require("../../src/teacher/aiService");

test("Phase 6: Aspose client returns available: false and NO fake PNG paths when unavailable", async (t) => {
  // Using an offline port to simulate unavailable service
  const client = new AsposeClient("http://127.0.0.1:59999");
  const res = await client.renderSlides({ pptxPath: "test.pptx", slideIndexes: [0, 1] });

  assert.equal(res.available, false, "Must report available: false when service is offline");
  assert.equal(res.reason, "ASPOSE_NOT_AVAILABLE");
  assert.ok(res.images.every(img => img.path === null), "Must never return fake non-existent PNG paths");
});

test("Phase 6: TeacherAiService forwards multimodal attachments to chat request", async (t) => {
  let capturedBody = null;
  const mockFetch = async (url, opts) => {
    capturedBody = JSON.parse(opts.body);
    return {
      ok: true,
      json: async () => ({
        choices: [{ message: { content: "```json\n{\"score\":9.2,\"readability\":9,\"hierarchy\":9,\"balance\":9,\"visualQuality\":9,\"ageAppropriateness\":9,\"issues\":[],\"recommendations\":[]}\n```" } }]
      })
    };
  };

  const aiService = new TeacherAiService({
    routerApiKey: "sk-test-fake-key",
    fetchImpl: mockFetch
  });

  const testBuffer = Buffer.from("test-slide-image-binary-data");
  const res = await aiService.callAi("Đánh giá slide", "System prompt", {
    attachments: [{ data: testBuffer, mimeType: "image/png" }]
  });

  assert.ok(capturedBody, "Fetch should be called with request body");
  assert.ok(Array.isArray(capturedBody.messages), "Should format messages for 9router");
  const userMsg = capturedBody.messages.find(m => m.role === "user");
  assert.ok(userMsg);
  assert.ok(Array.isArray(userMsg.content), "Multimodal request should have array content in user message");
  const imgContent = userMsg.content.find(c => c.type === "image_url");
  assert.ok(imgContent, "Content must contain image_url part");
  assert.ok(imgContent.image_url.url.includes(testBuffer.toString("base64")), "Image URL must contain correct base64 data");
});

test("Phase 6: VisionReviewService invokes aiService with multimodal attachment", async (t) => {
  let calledWithAttachments = false;
  const mockAiService = {
    callAi: async (prompt, sys, options) => {
      if (options && options.attachments && options.attachments.length > 0) {
        calledWithAttachments = true;
      }
      return JSON.stringify({
        score: 9.0,
        readability: 9.0,
        hierarchy: 9.0,
        balance: 9.0,
        visualQuality: 9.0,
        ageAppropriateness: 9.0,
        issues: [],
        recommendations: []
      });
    }
  };

  const vision = new VisionReviewService(mockAiService);
  const sampleBuf = Buffer.from("sample-png");
  const review = await vision.reviewSlideImage(sampleBuf, { slideNumber: 1, grade: 1 });

  assert.equal(calledWithAttachments, true, "VisionReviewService must pass attachment to aiService");
  assert.equal(review.score, 9.0);
});
