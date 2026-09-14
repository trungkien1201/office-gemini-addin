"use strict";

const test = require("node:test");
const assert = require("node:assert/strict");
const jszip = require("jszip");

const { renderPowerPointModelToPptx } = require("../../src/design-engine/powerpoint/pptxGenRenderer");

test("Phase 5: Dynamic OpenXML Shape ID mapping & Morph stableId", async (t) => {
  const model = {
    version: "2.0",
    deckId: "deck-phase5-test",
    aspectRatio: "16:9",
    dimensions: { width: 10.0, height: 5.625 },
    slides: [
      {
        id: "slide-1",
        slideNumber: 1,
        background: { color: "FFFFFF" },
        transition: { type: "fade", durationMs: 500 },
        elements: [
          {
            id: "title-header",
            stableId: "!!slide-title",
            type: "text",
            box: { x: 0.8, y: 0.5, width: 8.4, height: 0.8 },
            style: { fontSize: 32, bold: true },
            content: "Bài học ngữ âm"
          },
          {
            id: "shape-card",
            type: "shape",
            shapeType: "roundRect",
            box: { x: 1.0, y: 1.8, width: 3.5, height: 2.5 },
            style: { fillColor: "EFF6FF", strokeColor: "3B82F6", strokeWidth: 2 }
          },
          {
            id: "letter-token",
            stableId: "!!token-n",
            type: "text",
            box: { x: 1.2, y: 2.0, width: 3.1, height: 2.1 },
            style: { fontSize: 48, bold: true },
            content: "N",
            animation: { effect: "fade", trigger: "onClick" }
          }
        ]
      },
      {
        id: "slide-2",
        slideNumber: 2,
        background: { color: "FFFFFF" },
        transition: { type: "morph", durationMs: 700, morphOption: "byObject" },
        elements: [
          {
            id: "title-header-2",
            stableId: "!!slide-title",
            type: "text",
            box: { x: 0.8, y: 0.5, width: 8.4, height: 0.8 },
            style: { fontSize: 32, bold: true },
            content: "Ghép vần cùng N"
          },
          {
            id: "letter-token-moved",
            stableId: "!!token-n",
            type: "text",
            box: { x: 5.0, y: 2.0, width: 3.1, height: 2.1 },
            style: { fontSize: 48, bold: true },
            content: "N",
            animation: { effect: "zoom", trigger: "onClick" }
          }
        ]
      }
    ]
  };

  const renderRes = await renderPowerPointModelToPptx(model);
  assert.ok(renderRes.buffer && Buffer.isBuffer(renderRes.buffer));
  assert.equal(renderRes.slideCount, 2);

  const zip = await jszip.loadAsync(renderRes.buffer);

  // Slide 1 XML verification
  const s1Xml = await zip.file("ppt/slides/slide1.xml").async("text");
  assert.ok(s1Xml.includes('name="!!slide-title"'), "Slide 1 must include name !!slide-title");
  assert.ok(s1Xml.includes('name="!!token-n"'), "Slide 1 must include name !!token-n");

  // Verify that the spid referenced in timing matches the shape having !!token-n
  const tokenMatch = s1Xml.match(/<p:cNvPr[^>]*\sid="(\d+)"[^>]*\sname="!!token-n"/);
  assert.ok(tokenMatch, "Must find shape with !!token-n");
  const tokenSpid = tokenMatch[1];
  assert.ok(s1Xml.includes(`spid="${tokenSpid}"`), `Animation timing must target dynamic spid ${tokenSpid}`);

  // Slide 2 XML verification
  const s2Xml = await zip.file("ppt/slides/slide2.xml").async("text");
  assert.ok(s2Xml.includes('name="!!slide-title"'), "Slide 2 must include name !!slide-title");
  assert.ok(s2Xml.includes('name="!!token-n"'), "Slide 2 must include name !!token-n");
  assert.ok(s2Xml.includes('p160:morph option="byObject"'), "Slide 2 must have Morph transition");
});
