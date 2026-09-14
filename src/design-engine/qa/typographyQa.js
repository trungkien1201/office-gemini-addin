"use strict";

const { getTypographyProfile } = require("../typography/typographyProfiles");

function checkTypography(slideModel, grade = 1) {
  const issues = [];
  const profile = getTypographyProfile(grade);
  const elements = slideModel.elements || [];

  for (const el of elements) {
    if (el.type !== "text") continue;

    const text = String(el.content || "").trim();
    if (!text) continue;

    const fontSize = el.style && el.style.fontSize ? Number(el.style.fontSize) : 24;

    // Check if body text drops below grade hard minimum
    const isTitle = el.id.includes("title") || (el.style && el.style.bold && el.box && el.box.y < 1.2);
    if (!isTitle) {
      if (fontSize < profile.body.hardMin) {
        issues.push({
          type: "FONT_TOO_SMALL",
          severity: "critical",
          elementId: el.id,
          fontSize,
          hardMin: profile.body.hardMin,
          message: `Text in ${el.id} has fontSize ${fontSize}pt below classroom minimum ${profile.body.hardMin}pt for Grade ${grade}`
        });
      }
    }

    // Check excessive text length on single slide
    const lineEstimate = text.split("\n").length;
    if (lineEstimate > 8) {
      issues.push({
        type: "TOO_MANY_LINES",
        severity: "warning",
        elementId: el.id,
        lineCount: lineEstimate,
        message: `Element ${el.id} has ${lineEstimate} lines of text, which may overwhelm students`
      });
    }
  }

  return {
    passed: issues.filter(i => i.severity === "critical").length === 0,
    issues
  };
}

module.exports = {
  checkTypography
};
