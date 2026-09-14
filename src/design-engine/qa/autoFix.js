"use strict";

const { clampToSlide } = require("../layout/slideMetrics");
const { getTypographyProfile } = require("../typography/typographyProfiles");
const { designQa } = require("./designQa");
const { darken, getContrastRatio } = require("../utils/color");
const { logger } = require("../utils/logger");

function autoFixSlide(slideModel, grade = 1, maxRounds = 2) {
  let currentSlide = JSON.parse(JSON.stringify(slideModel));
  let round = 0;
  let qaResult = designQa.runQaOnSlide(currentSlide, grade);

  while (!qaResult.passed && round < maxRounds) {
    round++;
    logger.info("slide.autofix.starting_round", { slideId: currentSlide.id, round });

    for (const issue of qaResult.issues) {
      // 1. Fix Out of bounds
      if (issue.type === "OUT_OF_BOUNDS_X" || issue.type === "OUT_OF_BOUNDS_Y" || issue.type === "NEGATIVE_COORDINATES") {
        const el = currentSlide.elements.find(e => e.id === issue.elementId);
        if (el && el.box) {
          el.box = clampToSlide(el.box.x, el.box.y, el.box.width, el.box.height);
        }
      }

      // 2. Fix Font too small
      if (issue.type === "FONT_TOO_SMALL") {
        const el = currentSlide.elements.find(e => e.id === issue.elementId);
        if (el && el.style) {
          const profile = getTypographyProfile(grade);
          el.style.fontSize = profile.body.hardMin;
        }
      }

      // 3. Fix Low Contrast
      if (issue.type === "LOW_CONTRAST") {
        const el = currentSlide.elements.find(e => e.id === issue.elementId);
        if (el && el.style) {
          // Darken text color until it passes or reaches black
          let curColor = el.style.fontColor || "000000";
          for (let step = 0; step < 4; step++) {
            curColor = darken(curColor, 0.25);
            if (getContrastRatio(curColor, "FFFFFF") >= 4.5) break;
          }
          el.style.fontColor = curColor;
        }
      }

      // 4. Safe Non-destructive Text Overflow / Too Many Lines handling
      if (issue.type === "TOO_MANY_LINES" || issue.type === "TEXT_OVERFLOW" || issue.type === "TOO_MANY_WORDS" || issue.type === "TOO_DENSE") {
        const el = currentSlide.elements.find(e => e.id === issue.elementId) || currentSlide.elements.find(e => e.type === "text");
        if (el && el.style) {
          const profile = getTypographyProfile(grade);
          const hardMin = profile.body?.hardMin || 18;

          // Step 1: Zero out extra margins if present
          if (el.style.margin && el.style.margin > 0) {
            el.style.margin = 0;
          }

          // Step 2: Tighten line spacing
          if (el.style.lineSpacing && el.style.lineSpacing > 1.0) {
            el.style.lineSpacing = 1.0;
          }

          // Step 3: Step down font size towards pedagogical floor
          if (el.style.fontSize && el.style.fontSize > hardMin) {
            el.style.fontSize = Math.max(hardMin, el.style.fontSize - 2);
          }

          // Step 4: Expand container safely into available margins
          if (el.box) {
            const availableW = Math.min(9.5, el.box.width + 0.4);
            const availableH = Math.min(5.2 - el.box.y, el.box.height + 0.3);
            if (availableW > el.box.width) el.box.width = Number(availableW.toFixed(3));
            if (availableH > el.box.height) el.box.height = Number(availableH.toFixed(3));
            el.box = clampToSlide(el.box.x, el.box.y, el.box.width, el.box.height);
          }

          // Step 5: If decorative element exists, shrink it
          const decorEl = currentSlide.elements.find(e => e.contentPriority === "decorative" || e.id?.includes("icon") || e.id?.includes("badge"));
          if (decorEl && decorEl.box) {
            decorEl.box.width = Number((decorEl.box.width * 0.85).toFixed(3));
            decorEl.box.height = Number((decorEl.box.height * 0.85).toFixed(3));
          }

          // Step 6: If overflow persists after max rounds, recommend slide split rather than deleting educational text
          if (round >= maxRounds) {
            currentSlide.splitRecommended = true;
            currentSlide.splitReason = "TEXT_OVERFLOW_SPLIT_RECOMMENDED";
          }
        }
      }

      // 5. Fix Low Visual Ratio
      if (issue.type === "LOW_VISUAL_RATIO") {
        const visualEl = currentSlide.elements.find(e => e.type === "image" || e.id?.includes("visual") || e.id?.includes("card"));
        if (visualEl && visualEl.box) {
          visualEl.box.width = Math.min(9.0, Number((visualEl.box.width * 1.15).toFixed(3)));
          visualEl.box.height = Math.min(4.5, Number((visualEl.box.height * 1.15).toFixed(3)));
          visualEl.box = clampToSlide(visualEl.box.x, visualEl.box.y, visualEl.box.width, visualEl.box.height);
        }
      }
    }

    qaResult = designQa.runQaOnSlide(currentSlide, grade);
  }

  return {
    fixedSlide: currentSlide,
    rounds: round,
    passed: qaResult.passed,
    score: qaResult.score,
    remainingIssues: qaResult.issues
  };
}

function autoFixDeck(powerPointModel, grade = 1) {
  const fixedSlides = [];
  let allPassed = true;

  for (const slide of powerPointModel.slides || []) {
    const res = autoFixSlide(slide, grade);
    fixedSlides.push(res.fixedSlide);
    if (!res.passed) allPassed = false;
  }

  return {
    fixedModel: {
      ...powerPointModel,
      slides: fixedSlides
    },
    allPassed,
    overallPassed: allPassed
  };
}

module.exports = {
  autoFixSlide,
  autoFixDeck
};
