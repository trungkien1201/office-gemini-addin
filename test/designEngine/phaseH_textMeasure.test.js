"use strict";

const { test } = require("node:test");
const assert = require("node:assert/strict");
const {
  TextMeasurer,
  CanvasTextMeasurementProvider,
  HeuristicTextMeasurementProvider,
  isCanvasAvailable
} = require("../../src/design-engine/typography/textMeasurer");
const { fitText } = require("../../src/design-engine/typography/textFit");
const { getTypographyProfile } = require("../../src/design-engine/typography/typographyProfiles");

test("Phase H: Real Font Measurement with Vietnamese Unicode support & Grade 1-2 hard minimums", () => {
  assert.equal(isCanvasAvailable(), true, "@napi-rs/canvas should be available in current environment");

  const canvasProvider = new CanvasTextMeasurementProvider();
  const heuristicProvider = new HeuristicTextMeasurementProvider();

  const vietnameseSample = "Bài 19: Nơ, ca nô, quả thị, nhà nghèo. Tiếng Việt lớp 1 bộ Kết nối tri thức.";

  // 1. Measure with Canvas Provider
  const canvasResult = canvasProvider.measure({
    text: vietnameseSample,
    fontFamily: "Segoe UI",
    fontSizePt: 24,
    maxWidthInch: 4.5,
    lineHeight: 1.3
  });

  assert.ok(canvasResult.width <= 4.5, "Canvas width within maxWidth");
  assert.ok(canvasResult.height > 0, "Canvas height > 0");
  assert.ok(canvasResult.lineCount >= 2, "Line count wrapped into multiple lines");
  assert.ok(canvasResult.lines.length === canvasResult.lineCount);
  assert.equal(canvasResult.fits, true);

  // 2. Measure with Heuristic Fallback
  const heuristicResult = heuristicProvider.measure({
    text: vietnameseSample,
    fontSizePt: 24,
    maxWidthInch: 4.5,
    lineHeight: 1.3
  });

  assert.ok(heuristicResult.width <= 4.5);
  assert.ok(heuristicResult.height > 0);
  assert.ok(heuristicResult.lineCount >= 2);

  // 3. Compare Parity (line counts should be in same ballpark)
  assert.ok(Math.abs(canvasResult.lineCount - heuristicResult.lineCount) <= 1, "Line count parity between canvas and heuristic");

  // 4. Grade 1-2 Typography Hard Minimum Gate
  const grade1Profile = getTypographyProfile(1);
  assert.equal(grade1Profile.body.hardMin, 22, "Grade 1 body hardMin must be >= 22 pt");
  assert.equal(grade1Profile.caption.hardMin, 18, "Grade 1 caption hardMin must be >= 18 pt");

  // 5. Test fitText never drops below 22 pt for Grade 1 body text
  const longVietnameseText = "Hôm nay chúng ta cùng nhau học bài tập đọc mới, các em hãy quan sát thật kỹ bức tranh và đọc to từng từ một nhé các em thân yêu.";
  const fitResult = fitText({
    text: longVietnameseText,
    maxWidth: 3.0,
    maxHeight: 1.0, // Constrained height
    profileRole: "body",
    grade: 1
  });

  assert.ok(fitResult.fontSize >= 22, `Grade 1 font size must not drop below 22 pt, got: ${fitResult.fontSize}`);
});
