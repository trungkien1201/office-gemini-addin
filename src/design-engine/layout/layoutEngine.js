"use strict";

const { SLIDE_METRICS, clampToSlide, isInsideSlide } = require("./slideMetrics");
const { getSlideSafeArea, getHeaderBodyZones } = require("./safeArea");
const { createFlexNode, isYogaAvailable } = require("./yogaAdapter");

class LayoutEngine {
  constructor(metrics = SLIDE_METRICS) {
    this.metrics = metrics;
  }

  getMetrics() {
    return this.metrics;
  }

  getSafeArea(customMargin) {
    return getSlideSafeArea(customMargin);
  }

  createContainer(style = {}) {
    const safe = this.getSafeArea();
    return createFlexNode({
      width: safe.width,
      height: safe.height,
      ...style
    });
  }

  /**
   * Layout a component definition with props and theme context
   */
  layoutComponent(component, props, context) {
    if (!component || typeof component.renderLayout !== "function") {
      throw new Error("Invalid component passed to layoutComponent");
    }

    const mergedContext = {
      slideMetrics: this.metrics,
      safeArea: this.getSafeArea(),
      layoutEngine: this,
      ...context
    };

    const normalizedContent = typeof component.normalizeContent === "function"
      ? component.normalizeContent(props.content)
      : props.content;
    const normalizedProps = { ...props, content: normalizedContent };

    const layoutResult = component.renderLayout(normalizedProps, mergedContext);
    const elements = Array.isArray(layoutResult.elements) ? layoutResult.elements : [];

    // Ensure all elements are strictly clamped inside 10.0 x 5.625 inches
    const clampedElements = elements.map(el => {
      const b = el.box || { x: 0.5, y: 0.5, width: 9.0, height: 4.0 };
      const clamped = clampToSlide(b.x, b.y, b.width, b.height);
      return {
        ...el,
        box: clamped
      };
    });

    const activeProvider = layoutResult.layoutProvider || (
      isYogaAvailable() && process.env.USE_REAL_YOGA !== "false" ? "yoga" : "legacy"
    );

    return {
      elements: clampedElements,
      animationPlan: layoutResult.animationPlan || [],
      notes: layoutResult.notes || props.speakerNotes || "",
      layoutProvider: activeProvider
    };
  }
}

const defaultLayoutEngine = new LayoutEngine();

module.exports = {
  LayoutEngine,
  layoutEngine: defaultLayoutEngine
};
