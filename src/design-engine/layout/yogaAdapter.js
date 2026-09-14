"use strict";

const { SLIDE_METRICS, clampToSlide } = require("./slideMetrics");
const { createBox } = require("../utils/geometry");

let yogaLib = null;
try {
  yogaLib = require("yoga-layout-prebuilt");
} catch (_) {}

function isYogaAvailable() {
  return !!yogaLib && typeof yogaLib.Node?.create === "function";
}

/**
 * Base layout provider abstraction
 */
class LayoutProvider {
  calculate(rootNode, availableWidth, availableHeight, offsetX, offsetY) {
    throw new Error("calculate must be implemented by subclass");
  }
}

/**
 * Legacy pure-JS Flexbox layout simulation operating directly in inches.
 */
class LegacyFlexLayoutProvider extends LayoutProvider {
  calculate(rootNode, availableWidth = SLIDE_METRICS.width, availableHeight = SLIDE_METRICS.height, offsetX = 0, offsetY = 0) {
    const s = rootNode.style;

    const width = s.width !== null ? Math.min(s.maxWidth, Math.max(s.minWidth, s.width)) : availableWidth;
    const height = s.height !== null ? Math.min(s.maxHeight, Math.max(s.minHeight, s.height)) : availableHeight;

    rootNode.computedLayout = {
      x: Number(offsetX.toFixed(3)),
      y: Number(offsetY.toFixed(3)),
      width: Number(width.toFixed(3)),
      height: Number(height.toFixed(3))
    };

    if (rootNode.children.length === 0) {
      return rootNode.computedLayout;
    }

    const innerX = offsetX + s.padding.left;
    const innerY = offsetY + s.padding.top;
    const innerWidth = Math.max(0, width - s.padding.left - s.padding.right);
    const innerHeight = Math.max(0, height - s.padding.top - s.padding.bottom);

    const isRow = s.flexDirection === "row";
    const mainAvailable = isRow ? innerWidth : innerHeight;
    const crossAvailable = isRow ? innerHeight : innerWidth;
    const totalGaps = (rootNode.children.length - 1) * s.gap;

    let totalMainFixed = totalGaps;
    let totalGrow = 0;

    for (const child of rootNode.children) {
      const cs = child.style;
      const childMain = isRow ? cs.width : cs.height;
      if (childMain !== null) {
        totalMainFixed += childMain;
      } else if (cs.flexGrow > 0) {
        totalGrow += cs.flexGrow;
      } else {
        totalMainFixed += (isRow ? 1.0 : 0.5);
      }
    }

    const freeSpace = Math.max(0, mainAvailable - totalMainFixed);

    const childSizes = rootNode.children.map(child => {
      const cs = child.style;
      let mainSize;
      const fixedMain = isRow ? cs.width : cs.height;

      if (fixedMain !== null) {
        mainSize = fixedMain;
      } else if (totalGrow > 0 && cs.flexGrow > 0) {
        mainSize = (cs.flexGrow / totalGrow) * freeSpace;
      } else {
        mainSize = isRow ? 1.0 : 0.5;
      }

      let crossSize;
      const fixedCross = isRow ? cs.height : cs.width;
      if (fixedCross !== null) {
        crossSize = fixedCross;
      } else if (cs.alignItems === "stretch" || s.alignItems === "stretch") {
        crossSize = crossAvailable;
      } else {
        crossSize = isRow ? Math.min(innerHeight, 1.0) : Math.min(innerWidth, 2.0);
      }

      return {
        width: isRow ? mainSize : crossSize,
        height: isRow ? crossSize : mainSize
      };
    });

    const totalUsedMain = childSizes.reduce((sum, sz) => sum + (isRow ? sz.width : sz.height), 0) + totalGaps;
    let mainOffset = isRow ? innerX : innerY;
    let gapBetween = s.gap;

    if (s.justifyContent === "center") {
      mainOffset += Math.max(0, (mainAvailable - totalUsedMain) / 2);
    } else if (s.justifyContent === "flex-end") {
      mainOffset += Math.max(0, mainAvailable - totalUsedMain);
    } else if (s.justifyContent === "space-between" && rootNode.children.length > 1) {
      gapBetween = (mainAvailable - (totalUsedMain - totalGaps)) / (rootNode.children.length - 1);
    }

    for (let i = 0; i < rootNode.children.length; i++) {
      const child = rootNode.children[i];
      const sz = childSizes[i];

      let childX, childY;
      if (isRow) {
        childX = mainOffset;
        if (child.style.alignSelf === "center" || s.alignItems === "center") {
          childY = innerY + (innerHeight - sz.height) / 2;
        } else if (child.style.alignSelf === "flex-end" || s.alignItems === "flex-end") {
          childY = innerY + innerHeight - sz.height;
        } else {
          childY = innerY;
        }
        mainOffset += sz.width + gapBetween;
      } else {
        childY = mainOffset;
        if (child.style.alignSelf === "center" || s.alignItems === "center") {
          childX = innerX + (innerWidth - sz.width) / 2;
        } else if (child.style.alignSelf === "flex-end" || s.alignItems === "flex-end") {
          childX = innerX + innerWidth - sz.width;
        } else {
          childX = innerX;
        }
        mainOffset += sz.height + gapBetween;
      }

      this.calculate(child, sz.width, sz.height, childX, childY);
    }

    return rootNode.computedLayout;
  }
}

/**
 * Yoga-backed layout provider using real Yoga engine.
 * Converts canonical inches into high-resolution points internally,
 * then maps back into slide inches with bounding box safety.
 */
class YogaLayoutProvider extends LayoutProvider {
  constructor(yoga = yogaLib) {
    super();
    this.yoga = yoga || yogaLib;
    this.scale = 100; // 1 inch = 100 pt
  }

  calculate(rootNode, availableWidth = SLIDE_METRICS.width, availableHeight = SLIDE_METRICS.height, offsetX = 0, offsetY = 0) {
    if (!this.yoga || typeof this.yoga.Node?.create !== "function") {
      // Graceful fallback to legacy
      return new LegacyFlexLayoutProvider().calculate(rootNode, availableWidth, availableHeight, offsetX, offsetY);
    }

    const createdYogaNodes = [];

    const buildYogaTree = (flexNode, isChildOfRow = false, childIndex = 0, parentGap = 0) => {
      const yn = this.yoga.Node.create();
      createdYogaNodes.push(yn);
      const s = flexNode.style;

      // Dimensions
      if (s.width !== null) yn.setWidth(s.width * this.scale);
      if (s.height !== null) yn.setHeight(s.height * this.scale);
      if (s.minWidth > 0) yn.setMinWidth(s.minWidth * this.scale);
      if (s.maxWidth < SLIDE_METRICS.width) yn.setMaxWidth(s.maxWidth * this.scale);
      if (s.minHeight > 0) yn.setMinHeight(s.minHeight * this.scale);
      if (s.maxHeight < SLIDE_METRICS.height) yn.setMaxHeight(s.maxHeight * this.scale);

      // Flex properties
      if (s.flexGrow > 0) yn.setFlexGrow(s.flexGrow);
      if (s.flexShrink !== undefined) yn.setFlexShrink(s.flexShrink);

      // Direction
      yn.setFlexDirection(s.flexDirection === "row" ? this.yoga.FLEX_DIRECTION_ROW : this.yoga.FLEX_DIRECTION_COLUMN);

      // Justify content
      const jcMap = {
        "flex-start": this.yoga.JUSTIFY_FLEX_START,
        "center": this.yoga.JUSTIFY_CENTER,
        "flex-end": this.yoga.JUSTIFY_FLEX_END,
        "space-between": this.yoga.JUSTIFY_SPACE_BETWEEN,
        "space-around": this.yoga.JUSTIFY_SPACE_AROUND,
        "space-evenly": this.yoga.JUSTIFY_SPACE_EVENLY
      };
      if (jcMap[s.justifyContent] !== undefined) {
        yn.setJustifyContent(jcMap[s.justifyContent]);
      }

      // Align items
      const aiMap = {
        "flex-start": this.yoga.ALIGN_FLEX_START,
        "center": this.yoga.ALIGN_CENTER,
        "flex-end": this.yoga.ALIGN_FLEX_END,
        "stretch": this.yoga.ALIGN_STRETCH
      };
      if (aiMap[s.alignItems] !== undefined) {
        yn.setAlignItems(aiMap[s.alignItems]);
      }

      // Align self
      if (s.alignSelf && aiMap[s.alignSelf] !== undefined) {
        yn.setAlignSelf(aiMap[s.alignSelf]);
      }

      // Padding
      if (s.padding) {
        if (s.padding.top) yn.setPadding(this.yoga.EDGE_TOP, s.padding.top * this.scale);
        if (s.padding.right) yn.setPadding(this.yoga.EDGE_RIGHT, s.padding.right * this.scale);
        if (s.padding.bottom) yn.setPadding(this.yoga.EDGE_BOTTOM, s.padding.bottom * this.scale);
        if (s.padding.left) yn.setPadding(this.yoga.EDGE_LEFT, s.padding.left * this.scale);
      }

      // Margin & Gap emulation
      let marginLeft = (s.margin?.left || 0) * this.scale;
      let marginTop = (s.margin?.top || 0) * this.scale;
      let marginRight = (s.margin?.right || 0) * this.scale;
      let marginBottom = (s.margin?.bottom || 0) * this.scale;

      if (childIndex > 0 && parentGap > 0) {
        if (isChildOfRow) {
          marginLeft += parentGap * this.scale;
        } else {
          marginTop += parentGap * this.scale;
        }
      }

      if (marginTop) yn.setMargin(this.yoga.EDGE_TOP, marginTop);
      if (marginRight) yn.setMargin(this.yoga.EDGE_RIGHT, marginRight);
      if (marginBottom) yn.setMargin(this.yoga.EDGE_BOTTOM, marginBottom);
      if (marginLeft) yn.setMargin(this.yoga.EDGE_LEFT, marginLeft);

      const isRow = s.flexDirection === "row";
      const gap = s.gap || 0;

      for (let i = 0; i < flexNode.children.length; i++) {
        const childYogaNode = buildYogaTree(flexNode.children[i], isRow, i, gap);
        yn.insertChild(childYogaNode, i);
      }

      return yn;
    };

    try {
      const rootYoga = buildYogaTree(rootNode);

      // Calculate layout at root
      rootYoga.calculateLayout(
        availableWidth * this.scale,
        availableHeight * this.scale,
        this.yoga.DIRECTION_LTR
      );

      const applyLayout = (flexNode, yn, parentX, parentY) => {
        const left = yn.getComputedLeft() / this.scale;
        const top = yn.getComputedTop() / this.scale;
        const width = yn.getComputedWidth() / this.scale;
        const height = yn.getComputedHeight() / this.scale;

        const currentX = parentX + left;
        const currentY = parentY + top;

        flexNode.computedLayout = {
          x: Number(currentX.toFixed(3)),
          y: Number(currentY.toFixed(3)),
          width: Number(width.toFixed(3)),
          height: Number(height.toFixed(3))
        };

        for (let i = 0; i < flexNode.children.length; i++) {
          const childYn = yn.getChild(i);
          applyLayout(flexNode.children[i], childYn, currentX, currentY);
        }
      };

      applyLayout(rootNode, rootYoga, offsetX, offsetY);
      return rootNode.computedLayout;
    } finally {
      // Free all allocated yoga nodes to prevent memory leak
      for (const yn of createdYogaNodes) {
        try {
          yn.free();
        } catch (_) {}
      }
    }
  }
}

const defaultLegacyProvider = new LegacyFlexLayoutProvider();
const defaultYogaProvider = new YogaLayoutProvider();

/**
 * FlexNode representing a flexible auto-layout container or leaf item
 */
class FlexNode {
  constructor(style = {}) {
    this.style = {
      flexDirection: style.flexDirection || "column",
      justifyContent: style.justifyContent || "flex-start",
      alignItems: style.alignItems || "stretch",
      alignSelf: style.alignSelf || "auto",
      gap: style.gap !== undefined ? Number(style.gap) : 0,
      padding: {
        top: (style.padding && style.padding.top) || 0,
        right: (style.padding && style.padding.right) || 0,
        bottom: (style.padding && style.padding.bottom) || 0,
        left: (style.padding && style.padding.left) || 0
      },
      margin: {
        top: (style.margin && style.margin.top) || 0,
        right: (style.margin && style.margin.right) || 0,
        bottom: (style.margin && style.margin.bottom) || 0,
        left: (style.margin && style.margin.left) || 0
      },
      width: style.width !== undefined ? Number(style.width) : null,
      height: style.height !== undefined ? Number(style.height) : null,
      minWidth: style.minWidth || 0,
      minHeight: style.minHeight || 0,
      maxWidth: style.maxWidth || SLIDE_METRICS.width,
      maxHeight: style.maxHeight || SLIDE_METRICS.height,
      flexGrow: style.flexGrow !== undefined ? Number(style.flexGrow) : 0,
      flexShrink: style.flexShrink !== undefined ? Number(style.flexShrink) : 1
    };

    this.children = [];
    this.computedLayout = { x: 0, y: 0, width: 0, height: 0 };
    this.elementData = null;
  }

  appendChild(child) {
    if (child instanceof FlexNode) {
      this.children.push(child);
    }
    return child;
  }

  setElementData(data) {
    this.elementData = data;
    return this;
  }

  calculateLayout(availableWidth = SLIDE_METRICS.width, availableHeight = SLIDE_METRICS.height, offsetX = 0, offsetY = 0, provider = null) {
    let activeProvider = provider;
    if (!activeProvider) {
      const yogaDisabled = process.env.USE_REAL_YOGA === "false";
      activeProvider = (!yogaDisabled && isYogaAvailable()) ? defaultYogaProvider : defaultLegacyProvider;
    }

    try {
      const res = activeProvider.calculate(this, availableWidth, availableHeight, offsetX, offsetY);
      this.layoutProvider = activeProvider === defaultYogaProvider ? "yoga" : "legacy";
      return res;
    } catch (err) {
      // Fallback to legacy if Yoga fails
      const res = defaultLegacyProvider.calculate(this, availableWidth, availableHeight, offsetX, offsetY);
      this.layoutProvider = "legacy";
      return res;
    }
  }

  toPowerPointElements() {
    const elements = [];

    const walk = (node) => {
      if (node.elementData) {
        const box = clampToSlide(
          node.computedLayout.x,
          node.computedLayout.y,
          node.computedLayout.width,
          node.computedLayout.height
        );
        elements.push({
          ...node.elementData,
          box
        });
      }
      for (const child of node.children) {
        walk(child);
      }
    };

    walk(this);
    return elements;
  }
}

function createFlexNode(style = {}) {
  return new FlexNode(style);
}

module.exports = {
  LayoutProvider,
  LegacyFlexLayoutProvider,
  YogaLayoutProvider,
  FlexNode,
  createFlexNode,
  isYogaAvailable
};

