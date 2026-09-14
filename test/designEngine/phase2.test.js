"use strict";

const test = require("node:test");
const assert = require("node:assert/strict");

const {
  SLIDE_METRICS,
  isInsideSlide,
  isInsideSafeArea,
  getSlideSafeArea,
  getHeaderBodyZones,
  splitColumns,
  createFlexNode,
  layoutEngine,
  TYPOGRAPHY_PROFILES,
  getTypographyProfile,
  textMeasurer,
  fitText,
  themeRegistry,
  componentRegistry,
  HeroKeywordComponent,
  HeroImageComponent,
  ImageLeftComponent,
  ImageRightComponent,
  TwoColumnComponent
} = require("../../src/design-engine");

test("Phase 2: Safe Area & Layout Zoning", (t) => {
  const safe = getSlideSafeArea();
  assert.equal(safe.x, 0.4);
  assert.equal(safe.y, 0.3);
  assert.equal(safe.width, 9.2);
  assert.equal(safe.height, 5.025);
  assert.ok(isInsideSlide(safe));

  const { header, body } = getHeaderBodyZones(0.8, 0.2);
  assert.ok(isInsideSlide(header));
  assert.ok(isInsideSlide(body));
  assert.ok(header.y + header.height <= body.y, "Header must be above body");

  const [c1, c2] = splitColumns(body, 2, 0.4);
  assert.ok(isInsideSlide(c1));
  assert.ok(isInsideSlide(c2));
  assert.ok(c1.x + c1.width <= c2.x, "Column 1 must not overlap Column 2");
  assert.equal(c1.width, c2.width, "Columns must have equal width");
});

test("Phase 2: Yoga / FlexNode Auto-Layout", (t) => {
  const root = createFlexNode({
    flexDirection: "row",
    gap: 0.4,
    padding: { top: 0.3, left: 0.4, bottom: 0.3, right: 0.4 },
    width: 10.0,
    height: 5.625
  });

  const child1 = createFlexNode({ flexGrow: 1, height: 4.0 });
  child1.setElementData({ id: "left-panel", type: "shape" });

  const child2 = createFlexNode({ flexGrow: 1, height: 4.0 });
  child2.setElementData({ id: "right-panel", type: "shape" });

  root.appendChild(child1);
  root.appendChild(child2);

  root.calculateLayout(10.0, 5.625, 0, 0);

  const pptElements = root.toPowerPointElements();
  assert.equal(pptElements.length, 2);

  for (const el of pptElements) {
    assert.ok(isInsideSlide(el.box), `Element ${el.id} must be inside slide`);
    assert.ok(el.box.x >= 0 && el.box.y >= 0);
    assert.ok(el.box.x + el.box.width <= 10.001);
    assert.ok(el.box.y + el.box.height <= 5.626);
  }

  // Verify gap
  const b1 = pptElements[0].box;
  const b2 = pptElements[1].box;
  assert.ok(b2.x >= b1.x + b1.width, "Second child must be to the right of first child");
});

test("Phase 2: Typography Profiles per Grade Tier", (t) => {
  const early = getTypographyProfile(1);
  assert.equal(early.id, "PRIMARY_EARLY");
  assert.ok(early.body.hardMin >= 20, "Grade 1-2 body text hard minimum must be >= 20pt");

  const upper = getTypographyProfile(4);
  assert.equal(upper.id, "PRIMARY_UPPER");
  assert.ok(upper.body.hardMin >= 20);

  const secondary = getTypographyProfile(8);
  assert.equal(secondary.id, "SECONDARY");
  assert.ok(secondary.body.hardMin >= 18);

  const high = getTypographyProfile(11);
  assert.equal(high.id, "HIGH_SCHOOL");
  assert.ok(high.body.hardMin >= 16);
});

test("Phase 2: TextMeasurer with Vietnamese Accented Characters", (t) => {
  const text1 = "Làm quen với âm n và vần ơ";
  const m1 = textMeasurer.measure(text1, { fontSize: 32, bold: true }, 8.0);

  assert.ok(m1.width > 2.0 && m1.width <= 8.0, `Width expected 2-8 in, got ${m1.width}`);
  assert.equal(m1.lineCount, 1, "Short title should fit on 1 line");

  // Multi-line wrapping test
  const longText = "Hôm nay chúng ta sẽ cùng nhau tìm hiểu về âm n và chữ n. Các em hãy chú ý lắng nghe cô giáo phát âm mẫu và luyện tập cùng bạn bên cạnh.";
  const m2 = textMeasurer.measure(longText, { fontSize: 24, bold: false }, 4.0);

  assert.ok(m2.lineCount >= 3, `Expected at least 3 wrapped lines for 4.0 in width, got ${m2.lineCount}`);
  assert.ok(m2.width <= 4.05, `Line width must not exceed 4.0 in, got ${m2.width}`);
  assert.ok(m2.height > 1.0);
});

test("Phase 2: TextFit Algorithm & Minimum Font Protection", (t) => {
  // 1. Text that fits easily
  const fit1 = fitText({
    text: "Âm n",
    maxWidth: 6.0,
    maxHeight: 2.0,
    profileRole: "title",
    grade: 1
  });
  assert.equal(fit1.fits, true);
  assert.equal(fit1.fontSize, 36);

  // 2. Long text in Grade 1 should NOT drop below hard minimum (20pt)
  const fit2 = fitText({
    text: "Đoạn văn này rất dài và chứa nhiều nội dung để kiểm tra thuật toán giảm cỡ chữ khi chữ không vừa vào khung hiển thị quy định của slide bài giảng tiểu học.",
    maxWidth: 3.0,
    maxHeight: 1.0,
    profileRole: "body",
    grade: 1
  });

  assert.ok(fit2.fontSize >= 20, `Font size must never drop below Grade 1 hard minimum (20pt), got ${fit2.fontSize}`);
  assert.equal(fit2.fits, false, "Should report fits: false when container is too small");
  assert.equal(fit2.overflowReason, "HEIGHT_OVERFLOW");
});

test("Phase 2: All 5 Core Components - 100% Geometry In-Bounds (10.0 x 5.625 in)", (t) => {
  const theme = themeRegistry.get("PRIMARY_PLAYFUL");
  const context = { theme, grade: 1, subject: "Tiếng Việt" };

  const componentsToTest = [
    {
      comp: new HeroKeywordComponent(),
      props: {
        title: "BÀI 19: LÀM QUEN VỚI ÂM n",
        content: { keyword: "n", supportingText: "n + ơ = nơ" }
      }
    },
    {
      comp: new HeroImageComponent(),
      props: {
        title: "Quan sát tranh SGK Trang 44",
        visuals: [{ altText: "Tranh cái nơ đỏ", subject: "Cái nơ" }],
        content: { caption: "Học sinh quan sát tranh và gọi tên sự vật trong hình." }
      }
    },
    {
      comp: new ImageLeftComponent(),
      props: {
        title: "Khám phá âm mới",
        visuals: [{ altText: "Cái nơ" }],
        content: { text: "Chữ n gồm nét móc xuôi và nét móc hai đầu.\nĐọc là: nờ." }
      }
    },
    {
      comp: new ImageRightComponent(),
      props: {
        title: "Luyện tập tiếng khóa",
        visuals: [{ altText: "Ca nô" }],
        content: { text: "Tiếng ca nô có âm n đứng trước âm ô.\nĐọc trơn: ca nô." }
      }
    },
    {
      comp: new TwoColumnComponent(),
      props: {
        title: "So sánh âm n và âm nh",
        content: {
          column1: { title: "Âm n", text: "Gồm một chữ n đơn.\nVí dụ: nơ, na, nụ." },
          column2: { title: "Âm nh", text: "Gồm hai chữ n và h ghép lại.\nVí dụ: nhà, nho, nhím." }
        }
      }
    }
  ];

  for (const { comp, props } of componentsToTest) {
    const layout = layoutEngine.layoutComponent(comp, props, context);
    assert.ok(layout.elements.length > 0, `Component ${comp.id} must produce elements`);

    for (const el of layout.elements) {
      assert.ok(el.box, `Element ${el.id} in ${comp.id} must have a box`);
      const { x, y, width, height } = el.box;

      assert.ok(x >= 0, `Component ${comp.id} element ${el.id} has negative x: ${x}`);
      assert.ok(y >= 0, `Component ${comp.id} element ${el.id} has negative y: ${y}`);
      assert.ok(width > 0, `Component ${comp.id} element ${el.id} has non-positive width: ${width}`);
      assert.ok(height > 0, `Component ${comp.id} element ${el.id} has non-positive height: ${height}`);

      const right = Number((x + width).toFixed(3));
      const bottom = Number((y + height).toFixed(3));

      assert.ok(
        right <= 10.001,
        `Component ${comp.id} element ${el.id} exceeds slide width: ${right} > 10.0`
      );
      assert.ok(
        bottom <= 5.626,
        `Component ${comp.id} element ${el.id} exceeds slide height: ${bottom} > 5.625`
      );

      assert.ok(isInsideSlide(el.box), `Element ${el.id} in ${comp.id} is not inside slide: ${JSON.stringify(el.box)}`);
    }
  }
});
