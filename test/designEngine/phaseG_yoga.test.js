"use strict";

const { test } = require("node:test");
const assert = require("node:assert/strict");
const {
  FlexNode,
  createFlexNode,
  LegacyFlexLayoutProvider,
  YogaLayoutProvider,
  isYogaAvailable
} = require("../../src/design-engine/layout/yogaAdapter");

test("Phase G: Real Yoga LayoutProvider with Legacy parity and fallback", () => {
  assert.equal(isYogaAvailable(), true, "Real Yoga should be available via yoga-layout-prebuilt");

  const legacyProvider = new LegacyFlexLayoutProvider();
  const yogaProvider = new YogaLayoutProvider();

  // 1. Row layout with gap, padding, and 3 children
  const buildTree = () => {
    const root = createFlexNode({
      flexDirection: "row",
      justifyContent: "space-between",
      alignItems: "center",
      gap: 0.5,
      padding: { top: 0.4, right: 0.5, bottom: 0.4, left: 0.5 },
      width: 9.0,
      height: 4.5
    });

    const c1 = createFlexNode({ width: 2.0, height: 3.0 });
    const c2 = createFlexNode({ width: 2.5, height: 3.2 });
    const c3 = createFlexNode({ width: 2.0, height: 2.8 });

    root.appendChild(c1);
    root.appendChild(c2);
    root.appendChild(c3);

    return { root, c1, c2, c3 };
  };

  const treeLegacy = buildTree();
  legacyProvider.calculate(treeLegacy.root, 9.0, 4.5, 0.5, 0.5);

  const treeYoga = buildTree();
  yogaProvider.calculate(treeYoga.root, 9.0, 4.5, 0.5, 0.5);

  // Parity checks: no bounds overflow
  for (const [name, tree] of [["Legacy", treeLegacy], ["Yoga", treeYoga]]) {
    assert.ok(tree.root.computedLayout.width <= 10.0, `${name} root width within 10`);
    assert.ok(tree.root.computedLayout.height <= 5.625, `${name} root height within 5.625`);

    assert.ok(tree.c1.computedLayout.x >= 0.5, `${name} c1 x >= 0.5`);
    assert.ok(tree.c2.computedLayout.x > tree.c1.computedLayout.x, `${name} c2 after c1`);
    assert.ok(tree.c3.computedLayout.x > tree.c2.computedLayout.x, `${name} c3 after c2`);

    // All children within container
    assert.ok(tree.c3.computedLayout.x + tree.c3.computedLayout.width <= 9.6, `${name} c3 inside container`);
  }

  // 2. Test USE_REAL_YOGA flag behavior
  process.env.USE_REAL_YOGA = "true";
  const flagTree = buildTree();
  flagTree.root.calculateLayout(9.0, 4.5, 0.5, 0.5);
  assert.ok(flagTree.c1.computedLayout.width === 2.0);
  assert.ok(flagTree.c2.computedLayout.width === 2.5);

  // 3. Fallback verification: mock broken yoga engine
  const brokenYoga = new YogaLayoutProvider(null);
  const fallbackTree = buildTree();
  const res = brokenYoga.calculate(fallbackTree.root, 9.0, 4.5, 0.5, 0.5);
  assert.ok(res.width === 9.0);
  assert.ok(fallbackTree.c1.computedLayout.width === 2.0);

  delete process.env.USE_REAL_YOGA;
});
