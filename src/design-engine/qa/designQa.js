"use strict";

const { checkGeometry } = require("./geometryQa");
const { checkTypography } = require("./typographyQa");
const { checkContrast } = require("./contrastQa");
const { checkDensity } = require("./densityQa");
const { computeLayoutDiversityScore } = require("../layout/variantSelector");
const { logger } = require("../utils/logger");

class DesignQaEngine {
  runQaOnSlide(slideModel, grade = 1) {
    const geoRes = checkGeometry(slideModel);
    const typoRes = checkTypography(slideModel, grade);
    const contrastRes = checkContrast(slideModel);
    const densityRes = checkDensity(slideModel, grade);

    const issues = [
      ...geoRes.issues,
      ...typoRes.issues,
      ...contrastRes.issues,
      ...densityRes.issues
    ];

    // Compute visual ratio metric (area of images & shapes / slide area)
    const slideArea = 10.0 * 5.625;
    let visualArea = 0;
    for (const el of slideModel.elements || []) {
      if (el.type === "image" || (el.type === "shape" && el.id && (el.id.includes("visual") || el.id.includes("image") || el.id.includes("card")))) {
        if (el.box) {
          visualArea += (el.box.width || 0) * (el.box.height || 0);
        }
      }
    }
    const visualRatio = Number((visualArea / slideArea).toFixed(3));

    // Component-specific visual ratio targets
    let detectedComp = "";
    if (slideModel.elements?.some(e => e.id?.startsWith("hero-"))) detectedComp = "HERO_IMAGE";
    else if (slideModel.elements?.some(e => e.id?.startsWith("img-left-"))) detectedComp = "IMAGE_LEFT";
    else if (slideModel.elements?.some(e => e.id?.startsWith("img-right-"))) detectedComp = "IMAGE_RIGHT";
    else if (slideModel.elements?.some(e => e.id?.startsWith("three-card-"))) detectedComp = "THREE_CARDS";
    else if (slideModel.elements?.some(e => e.id?.startsWith("vocab-"))) detectedComp = "VOCABULARY";
    else if (slideModel.elements?.some(e => e.id?.startsWith("quiz-"))) detectedComp = "QUIZ_4_OPTIONS";

    const targetVisualRatios = {
      HERO_IMAGE: { min: 0.35, max: 0.85 },
      IMAGE_LEFT: { min: 0.25, max: 0.60 },
      IMAGE_RIGHT: { min: 0.25, max: 0.60 },
      THREE_CARDS: { min: 0.15, max: 0.50 },
      VOCABULARY: { min: 0.15, max: 0.50 },
      QUIZ_4_OPTIONS: { min: 0.10, max: 0.45 }
    };

    const target = targetVisualRatios[detectedComp];
    const isSpecialSlide = slideModel.elements?.some(e => e.id?.includes("reading") || e.id?.includes("homework"));
    if (!isSpecialSlide && target && visualRatio < target.min && (grade <= 2)) {
      if (!issues.some(i => i.type === "LOW_VISUAL_RATIO")) {
        issues.push({
          type: "LOW_VISUAL_RATIO",
          severity: "warning",
          message: `Visual ratio (${Math.round(visualRatio * 100)}%) is below target (${Math.round(target.min * 100)}%) for ${detectedComp}.`
        });
      }
    } else if (!isSpecialSlide && visualRatio < 0.20 && (grade <= 2)) {
      if (!issues.some(i => i.type === "LOW_VISUAL_RATIO")) {
        issues.push({
          type: "LOW_VISUAL_RATIO",
          severity: "warning",
          message: `Visual area ratio is low (${Math.round(visualRatio * 100)}%) for Grade ${grade} concept slide.`
        });
      }
    }

    const criticalCount = issues.filter(i => i.severity === "critical").length;
    const warningCount = issues.filter(i => i.severity === "warning").length;

    let score = 100;
    score -= criticalCount * 25;
    score -= warningCount * 5;
    score = Math.max(0, Math.min(100, score));

    // Status mapping:
    // >= 90: EXCELLENT, 85-89: PASS, 75-84: NEEDS_FIX, < 75: FAIL
    let status = "FAIL";
    if (score >= 90) status = "EXCELLENT";
    else if (score >= 85) status = "PASS";
    else if (score >= 75) status = "NEEDS_FIX";
    else status = "FAIL";

    // Grade 1-2 requires >= 85 and 0 critical issues
    const minPassingScore = (grade <= 2) ? 85 : 80;
    const passed = criticalCount === 0 && score >= minPassingScore;

    const metrics = {
      visualRatio,
      criticalCount,
      warningCount,
      wordCount: densityRes.wordCount || 0,
      elementCount: slideModel.elements?.length || 0,
      ageAppropriate: typoRes.issues.filter(i => i.type === "FONT_TOO_SMALL").length === 0
    };

    if (!passed) {
      logger.warn("slide.qa.failed", { slideId: slideModel.id, score, status, criticalCount, issues });
    } else {
      logger.info("slide.qa.passed", { slideId: slideModel.id, score, status });
    }

    return {
      passed,
      score,
      status,
      criticalCount,
      warningCount,
      issues,
      metrics,
      geometry: geoRes,
      typography: typoRes,
      contrast: contrastRes,
      density: densityRes
    };
  }

  runQaOnDeck(powerPointModel, grade = 1) {
    const results = [];
    let totalScore = 0;
    let deckPassed = true;

    for (const slide of powerPointModel.slides || []) {
      const res = this.runQaOnSlide(slide, grade);
      results.push({ slideId: slide.id, ...res });
      totalScore += res.score;
      if (!res.passed) deckPassed = false;
    }

    const avgScore = results.length > 0 ? Math.round(totalScore / results.length) : 100;
    const diversityScore = computeLayoutDiversityScore(powerPointModel.slides || []);

    let deckStatus = "FAIL";
    if (avgScore >= 90 && deckPassed) deckStatus = "EXCELLENT";
    else if (avgScore >= 85 && deckPassed) deckStatus = "PASS";
    else if (avgScore >= 75) deckStatus = "NEEDS_FIX";
    else deckStatus = "FAIL";

    return {
      passed: deckPassed,
      status: deckStatus,
      averageScore: avgScore,
      layoutDiversityScore: diversityScore,
      slideResults: results
    };
  }
}

const defaultDesignQaEngine = new DesignQaEngine();

module.exports = {
  DesignQaEngine,
  designQa: defaultDesignQaEngine
};

