"use strict";

const { DeckIntentSchema, SlideIntentSchema } = require("../schema/slideIntentSchema");
const { componentRegistry } = require("../components/registry");

function extractJsonBlock(rawText) {
  if (!rawText || typeof rawText !== "string") {
    throw new Error("Raw AI text is empty");
  }

  let clean = rawText.trim();
  if (clean.includes("```json")) {
    clean = clean.split("```json")[1].split("```")[0].trim();
  } else if (clean.includes("```")) {
    clean = clean.split("```")[1].split("```")[0].trim();
  }

  // Find first { or [ and last } or ]
  const firstBrace = clean.search(/[{\[]/);
  const lastBrace = Math.max(clean.lastIndexOf("}"), clean.lastIndexOf("]"));

  if (firstBrace !== -1 && lastBrace !== -1 && lastBrace > firstBrace) {
    clean = clean.slice(firstBrace, lastBrace + 1);
  }

  return JSON.parse(clean);
}

function sanitizeAndValidateDeckIntent(rawObj, fallbackProject = {}) {
  const deckId = rawObj.deckId || fallbackProject.id || "deck-1";
  const topic = rawObj.topic || fallbackProject.title || "Bài giảng";
  const subject = rawObj.subject || fallbackProject.subject || "Tiếng Việt";
  const grade = rawObj.grade || fallbackProject.grade || 1;
  const theme = rawObj.theme || "PRIMARY_PLAYFUL";

  const rawSlides = Array.isArray(rawObj.slides) ? rawObj.slides : [];

  const slides = rawSlides.map((s, idx) => {
    const slideNumber = s.slideNumber || (idx + 1);
    const slideId = s.slideId || `slide-${slideNumber}`;
    const purpose = s.purpose || "general";
    const title = s.title || `Slide ${slideNumber}`;

    // Normalize component preference
    let compId = (s.designIntent && s.designIntent.component) || "HERO_KEYWORD";
    if (!componentRegistry.has(compId)) {
      // Use hybrid selection to find valid component
      const resolved = componentRegistry.selectComponent({ purpose, grade, suggestedComponent: compId });
      compId = resolved.id;
    }

    return {
      slideId,
      slideNumber,
      purpose,
      audience: s.audience || { grade, subject },
      title,
      content: s.content || {},
      visualIntent: s.visualIntent || { type: "illustration", subject: title },
      designIntent: {
        component: compId,
        variant: (s.designIntent && s.designIntent.variant) || "default"
      },
      emphasis: Array.isArray(s.emphasis) ? s.emphasis : [],
      animationIntent: s.animationIntent || "NONE",
      speakerNotes: s.speakerNotes || ""
    };
  });

  return DeckIntentSchema.parse({
    deckId,
    topic,
    subject,
    grade,
    theme,
    slides: slides.length > 0 ? slides : [
      {
        slideId: "slide-1",
        slideNumber: 1,
        purpose: "title",
        audience: { grade, subject },
        title: topic,
        content: { keyword: topic },
        visualIntent: { type: "none" },
        designIntent: { component: "HERO_KEYWORD", variant: "default" },
        emphasis: [],
        animationIntent: "REVEAL",
        speakerNotes: ""
      }
    ]
  });
}

module.exports = {
  extractJsonBlock,
  sanitizeAndValidateDeckIntent
};
