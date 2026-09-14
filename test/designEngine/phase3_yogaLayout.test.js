"use strict";

const test = require("node:test");
const assert = require("node:assert/strict");

const { isYogaAvailable, createFlexNode } = require("../../src/design-engine/layout/yogaAdapter");
const { layoutEngine } = require("../../src/design-engine/layout/layoutEngine");
const { themeRegistry } = require("../../src/design-engine/theme/themeRegistry");
const { HeroImageComponent } = require("../../src/design-engine/components/heroImage");
const { ImageLeftComponent } = require("../../src/design-engine/components/imageLeft");
const { ImageRightComponent } = require("../../src/design-engine/components/imageRight");
const { ThreeCardsComponent } = require("../../src/design-engine/components/threeCards");
const { Quiz4OptionsComponent } = require("../../src/design-engine/components/quiz4Options");
const { VocabularyComponent } = require("../../src/design-engine/components/vocabulary");

test("Phase 3: Yoga layout provider is active and tracks layoutProvider", async (t) => {
  assert.equal(isYogaAvailable(), true, "Yoga must be available");

  const root = createFlexNode({ flexDirection: "row", gap: 0.2, width: 8.0, height: 4.0 });
  const col1 = createFlexNode({ width: 3.9, height: 4.0 });
  const col2 = createFlexNode({ width: 3.9, height: 4.0 });
  root.appendChild(col1);
  root.appendChild(col2);

  root.calculateLayout(8.0, 4.0, 1.0, 0.5);
  assert.equal(root.layoutProvider, "yoga", "Layout provider on FlexNode should be yoga");
  assert.equal(root.computedLayout.width, 8.0);
  assert.equal(col1.computedLayout.x, 1.0);
  assert.equal(col2.computedLayout.x, 5.1);

  const heroComp = new HeroImageComponent();
  const res = layoutEngine.layoutComponent(heroComp, {
    title: "Tiêu đề bài học",
    variant: "contained"
  }, { theme: themeRegistry.get("primary_playful") });

  assert.equal(res.layoutProvider, "yoga", "LayoutEngine should report layoutProvider as yoga");
});

test("Phase 3: HERO_IMAGE full_bleed and floating_card variants produce distinct layouts", async (t) => {
  const comp = new HeroImageComponent();
  const theme = themeRegistry.get("primary_playful");

  // 1. full_bleed
  const resFull = layoutEngine.layoutComponent(comp, {
    title: "Toàn cảnh thiên nhiên",
    variant: "full_bleed",
    visuals: [{ path: "uploads/nature.png" }]
  }, { theme });

  const imgFull = resFull.elements.find(el => el.id === "hero-img-element");
  assert.ok(imgFull, "full_bleed must produce hero-img-element");
  assert.deepEqual(imgFull.box, { x: 0, y: 0, width: 10.0, height: 5.625 }, "full_bleed visual must be 10.0 x 5.625");

  const scrim = resFull.elements.find(el => el.id === "hero-scrim");
  assert.ok(scrim, "full_bleed must include scrim shape for text readability");

  // 2. floating_card
  const resCard = layoutEngine.layoutComponent(comp, {
    title: "Thẻ nổi bật",
    variant: "floating_card",
    visuals: [{ path: "uploads/nature.png" }]
  }, { theme });

  const cardBg = resCard.elements.find(el => el.id === "hero-floating-card-bg");
  assert.ok(cardBg, "floating_card must produce hero-floating-card-bg");
  assert.deepEqual(cardBg.box, { x: 0.8, y: 0.4, width: 8.4, height: 4.825 });
});

test("Phase 3: IMAGE_LEFT & IMAGE_RIGHT variant column sizing", async (t) => {
  const leftComp = new ImageLeftComponent();
  const theme = themeRegistry.get("primary_playful");

  const resEqual = layoutEngine.layoutComponent(leftComp, {
    title: "Cân bằng",
    variant: "equal_split"
  }, { theme });

  const resWide = layoutEngine.layoutComponent(leftComp, {
    title: "Ảnh rộng",
    variant: "image_wide"
  }, { theme });

  const cardEqual = resEqual.elements.find(el => el.id === "img-left-card");
  const cardWide = resWide.elements.find(el => el.id === "img-left-card");

  assert.ok(cardEqual && cardWide, "Both should render image card");
  assert.ok(cardWide.box.width > cardEqual.box.width, "image_wide should produce wider image card than equal_split");

  // IMAGE_RIGHT
  const rightComp = new ImageRightComponent();
  const resRightEqual = layoutEngine.layoutComponent(rightComp, {
    title: "Nội dung phải",
    variant: "equal_split"
  }, { theme });

  const resContentWide = layoutEngine.layoutComponent(rightComp, {
    title: "Nội dung rộng",
    variant: "content_wide"
  }, { theme });

  const textCardEqual = resRightEqual.elements.find(el => el.id === "img-right-content-card");
  const textCardWide = resContentWide.elements.find(el => el.id === "img-right-content-card");

  assert.ok(textCardEqual && textCardWide);
  assert.ok(textCardWide.box.width > textCardEqual.box.width, "content_wide should produce wider content card");
});

test("Phase 3: THREE_CARDS elevated_center variant gives prominence to center card", async (t) => {
  const comp = new ThreeCardsComponent();
  const theme = themeRegistry.get("primary_playful");

  const res = layoutEngine.layoutComponent(comp, {
    title: "3 Thẻ",
    variant: "elevated_center"
  }, { theme });

  const card0 = res.elements.find(el => el.id === "three-card-0-bg");
  const card1 = res.elements.find(el => el.id === "three-card-1-bg");

  assert.ok(card0 && card1);
  assert.ok(card1.box.height > card0.box.height, "Center card in elevated_center should be taller than outer card");
  assert.equal(card1.style.strokeWidth, 2.5, "Center card should have prominent stroke width");
});

test("Phase 3: QUIZ_4_OPTIONS vertical_list vs grid_2x2", async (t) => {
  const comp = new Quiz4OptionsComponent();
  const theme = themeRegistry.get("primary_playful");

  const resGrid = layoutEngine.layoutComponent(comp, {
    title: "Trắc nghiệm lưới",
    variant: "grid_2x2"
  }, { theme });

  const resList = layoutEngine.layoutComponent(comp, {
    title: "Trắc nghiệm danh sách",
    variant: "vertical_list"
  }, { theme });

  const opt0Grid = resGrid.elements.find(el => el.id === "quiz-opt-0-bg");
  const opt0List = resList.elements.find(el => el.id === "quiz-opt-0-bg");

  assert.ok(opt0Grid && opt0List);
  assert.ok(opt0List.box.width > opt0Grid.box.width * 1.5, "vertical_list option card should span full body width");
});
