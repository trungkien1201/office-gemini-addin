"use strict";

const SUPPORTED_INTENTS = [
  "NONE",
  "REVEAL",
  "BUILD",
  "BUILD_WORD",
  "COMPARE",
  "HIGHLIGHT",
  "FOCUS",
  "ZOOM_DETAIL",
  "TRANSFORM",
  "STEP_BY_STEP",
  "QUIZ_REVEAL"
];

class AnimationPlanner {
  constructor() {
    this.supportedIntents = SUPPORTED_INTENTS;
  }

  /**
   * Maps high level semantic AnimationIntent to concrete element effect sequences
   * @param {Object} slideModel - Slide containing elements
   * @param {string} animationIntent - Semantic intent
   * @returns {Array} List of planned animation steps with semantic target IDs
   */
  planSlideAnimations(slideModel, animationIntent = "REVEAL") {
    const elements = slideModel.elements || [];
    const plan = [];
    const intent = String(animationIntent || "REVEAL").toUpperCase().trim();

    switch (intent) {
      case "BUILD_WORD": {
        // Step 1: initial sound appear
        // Step 2: plus operator appear
        // Step 3: rhyme appear
        // Step 4: result word zoom/emphasis
        const initEl = elements.find(e => e.id.includes("init") || e.stableId?.includes("letter"));
        const opEl = elements.find(e => e.id.includes("operator") || e.id.includes("plus"));
        const rhymeEl = elements.find(e => e.id.includes("rhyme") || e.id.includes("vowel"));
        const resEl = elements.find(e => e.id.includes("result") || e.stableId?.includes("word"));

        if (initEl) plan.push({ targetId: initEl.id, effect: "appear", trigger: "onClick" });
        if (opEl) plan.push({ targetId: opEl.id, effect: "appear", trigger: "withPrev" });
        if (rhymeEl) plan.push({ targetId: rhymeEl.id, effect: "appear", trigger: "onClick" });
        if (resEl) plan.push({ targetId: resEl.id, effect: "zoom", trigger: "onClick" });
        break;
      }

      case "QUIZ_REVEAL": {
        // Question is visible immediately, options appear sequentially
        const optionCards = elements.filter(e => e.id.includes("quiz-opt-") && (e.id.includes("-bg") || e.type === "shape"));
        const targets = optionCards.length > 0 ? optionCards : elements.filter(e => e.id.includes("quiz-opt-"));
        targets.forEach(opt => {
          plan.push({ targetId: opt.id, effect: "fade", trigger: "onClick" });
        });
        break;
      }

      case "STEP_BY_STEP": {
        const stepCards = elements.filter(e => (e.id.includes("step-") || e.id.includes("proc-card-")) && (e.id.includes("-bg") || e.type === "shape"));
        const targets = stepCards.length > 0 ? stepCards : elements.filter(e => e.id.includes("step-") || e.id.includes("proc-"));
        targets.forEach(step => {
          plan.push({ targetId: step.id, effect: "flyIn", trigger: "onClick" });
        });
        break;
      }

      case "BUILD": {
        // Build cards or bullet items one by one
        const items = elements.filter(e => (e.id.includes("card-") || e.id.includes("item-") || e.id.includes("vocab-card-")) && (e.id.includes("-bg") || e.type === "shape"));
        const targets = items.length > 0 ? items : elements.filter(e => e.type === "text" && !e.id.includes("title"));
        targets.slice(0, 4).forEach(it => {
          plan.push({ targetId: it.id, effect: "fade", trigger: "onClick" });
        });
        break;
      }

      case "COMPARE": {
        const c1 = elements.find(e => e.id.includes("comp-c1") || e.id.includes("c1-bg") || e.id.includes("col1"));
        const c2 = elements.find(e => e.id.includes("comp-c2") || e.id.includes("c2-bg") || e.id.includes("col2"));
        if (c1) plan.push({ targetId: c1.id, effect: "fade", trigger: "onClick" });
        if (c2) plan.push({ targetId: c2.id, effect: "fade", trigger: "onClick" });
        break;
      }

      case "HIGHLIGHT": {
        const highlightTarget = elements.find(e => e.id.includes("highlight") || e.id.includes("keyword") || e.stableId?.includes("word") || e.stableId?.includes("letter"));
        if (highlightTarget) {
          plan.push({ targetId: highlightTarget.id, effect: "zoom", trigger: "onClick" });
        }
        break;
      }

      case "FOCUS": {
        const focusTarget = elements.find(e => e.type === "image" || e.id.includes("hero") || e.id.includes("keyword"));
        if (focusTarget) {
          plan.push({ targetId: focusTarget.id, effect: "zoom", trigger: "onClick" });
        }
        break;
      }

      case "ZOOM_DETAIL": {
        const visual = elements.find(e => e.type === "image" || e.id.includes("hero-keyword") || e.id.includes("hero-img"));
        if (visual) plan.push({ targetId: visual.id, effect: "zoom", trigger: "onClick" });
        break;
      }

      case "TRANSFORM": {
        // Morph continuity intent: flag persistent elements
        const persistent = elements.filter(e => e.stableId && e.stableId.startsWith("!!"));
        persistent.forEach(p => {
          plan.push({ targetId: p.id, effect: "fade", trigger: "withPrev" });
        });
        break;
      }

      case "REVEAL": {
        const contentTexts = elements.filter(e => e.type === "text" && !e.id.includes("title") && !e.id.includes("badge"));
        contentTexts.slice(0, 3).forEach(t => {
          plan.push({ targetId: t.id, effect: "fade", trigger: "onClick" });
        });
        break;
      }

      case "NONE":
      default:
        break;
    }

    // Apply plan properties to element objects
    for (const item of plan) {
      const el = elements.find(e => e.id === item.targetId);
      if (el) {
        el.animation = {
          effect: item.effect || "fade",
          trigger: item.trigger || "onClick",
          delayMs: 0,
          durationMs: 500
        };
      }
    }

    return plan;
  }
}

const defaultAnimationPlanner = new AnimationPlanner();

module.exports = {
  SUPPORTED_INTENTS,
  AnimationPlanner,
  animationPlanner: defaultAnimationPlanner
};
