"use strict";

const { SLIDE_METRICS, clampToSlide, isInsideSlide } = require("../layout/slideMetrics");

/**
 * Base Component Definition for Design Engine V2
 * All components must subclass or adhere to this contract.
 * Guarantees that rendered boxes are bounded within 10.0 x 5.625 inches.
 */
class BaseComponent {
  constructor(def = {}) {
    if (!def.id) throw new Error("Component definition must have an id");
    this.id = String(def.id).toUpperCase();
    this.name = def.name || this.id;
    this.description = def.description || "";
    this.supportedPurposes = Array.isArray(def.supportedPurposes) ? def.supportedPurposes : (Array.isArray(def.purposes) ? def.purposes : []);
    this.purposes = this.supportedPurposes;
    this.supportedGrades = Array.isArray(def.supportedGrades) ? def.supportedGrades : (Array.isArray(def.gradeRanges) ? def.gradeRanges : ["all"]);
    this.gradeRanges = this.supportedGrades;
    this.variants = Array.isArray(def.variants) && def.variants.length > 0 ? def.variants : ["default"];
    this.complexity = def.complexity || "medium";
    this.contentSchema = def.contentSchema || null;
    this.defaultContent = def.defaultContent || {};
    if (typeof def.normalizeContent === "function") {
      this.normalizeContent = def.normalizeContent.bind(this);
    }
  }

  normalizeContent(content) {
    if (!content || typeof content !== "object") {
      return { ...this.defaultContent };
    }
    return { ...content };
  }

  render(props, context) {
    return this.renderLayout(props, context);
  }

  /**
   * Layout method that subclasses must implement.
   * @param {Object} props - Component properties, semantic content, visuals, variant
   * @param {Object} context - { theme, slideMetrics, textMeasurer, typographyProfile }
   * @returns {Object} Layout result { elements: PptElement[], animationPlan: [] }
   */
  renderLayout(props, context) {
    throw new Error(`renderLayout() must be implemented by component ${this.id}`);
  }

  /**
   * Helper to ensure all elements in the layout strictly stay within slide boundaries
   */
  postProcessElements(elements = []) {
    return elements.map(el => {
      if (!el.box) return el;
      const clamped = clampToSlide(el.box.x, el.box.y, el.box.width, el.box.height);
      return {
        ...el,
        box: clamped
      };
    });
  }

  /**
   * Validate that all rendered elements strictly fit within slide bounds
   */
  validateBounds(elements = []) {
    for (const el of elements) {
      if (!el.box || !isInsideSlide(el.box)) {
        return {
          valid: false,
          violatingElement: el
        };
      }
    }
    return { valid: true };
  }
}

module.exports = {
  BaseComponent
};
