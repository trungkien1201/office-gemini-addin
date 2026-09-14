"use strict";

const { SlideIntentSchema } = require("./schema/slideIntentSchema");
const { SLIDE_METRICS } = require("./layout/slideMetrics");

/**
 * Maps legacy Slide layout string to semantic Purpose and Component
 */
function mapLegacyLayoutToPurpose(layout, title = "", elements = []) {
  const l = String(layout || "").toLowerCase();
  const t = String(title || "").toLowerCase();

  // Detect phonics / letter discovery
  const hasShortLetter = elements.some(el => {
    const text = String(el.text || "").trim();
    return text.length > 0 && text.length <= 3 && !text.includes(" ");
  });

  if (hasShortLetter && (t.includes("làm quen") || t.includes("âm") || t.includes("chữ"))) {
    return { purpose: "introduce_letter", component: "LETTER_DISCOVERY" };
  }

  if (l.includes("title") || l.includes("intro")) {
    return { purpose: "title", component: "HERO_KEYWORD" };
  }
  if (l.includes("obj") || l.includes("goal") || l.includes("muctieu")) {
    return { purpose: "objectives", component: "THREE_CARDS" };
  }
  if (l.includes("compare") || l.includes("sosanh")) {
    return { purpose: "compare", component: "COMPARE" };
  }
  if (l.includes("process") || l.includes("quytrinh") || l.includes("step")) {
    return { purpose: "process", component: "PROCESS_3_STEP" };
  }
  if (l.includes("question") || l.includes("quiz") || l.includes("cauhoi")) {
    return { purpose: "quiz", component: "QUIZ_4_OPTIONS" };
  }
  if (l.includes("summary") || l.includes("tongket")) {
    return { purpose: "summary", component: "SUMMARY" };
  }

  return { purpose: "introduce_concept", component: "IMAGE_LEFT" };
}

/**
 * Convert legacy SlideDeck JSON to array of SlideIntent objects
 */
function legacySlideDeckToSlideIntents(slideDeck, project = {}) {
  if (!slideDeck || !Array.isArray(slideDeck.slides)) {
    return [];
  }

  const grade = project.grade || 1;
  const subject = project.subject || "Tiếng Việt";

  return slideDeck.slides.map((s, idx) => {
    const detected = mapLegacyLayoutToPurpose(s.layout, s.title, s.elements || []);
    const purpose = s.purpose || detected.purpose;
    const component = s.component || s.componentId || detected.component;

    const textElements = (s.elements || []).filter(e => e.type === "text" && e.text);
    const imageElements = (s.elements || []).filter(e => e.type === "image" || e.imageUrl);

    const mainText = textElements.map(e => e.text).join("\n\n");
    const visualUrl = imageElements.length > 0 ? imageElements[0].imageUrl : undefined;

    const rawIntent = {
      slideId: s.id || s.slideId || `sld-${idx + 1}`,
      slideNumber: s.slideNumber || (idx + 1),
      purpose,
      audience: { grade, subject },
      title: s.title || `Slide ${idx + 1}`,
      content: s.content || {
        rawText: mainText,
        items: textElements.map(e => ({ text: e.text, fontSize: e.fontSize, bold: e.fontWeight === "bold" }))
      },
      visualIntent: s.visualIntent || {
        type: visualUrl ? "illustration" : "none",
        subject: s.title || "Minh họa bài học",
        suggestedIcon: component === "QUIZ_4_OPTIONS" ? "help-circle" : "book-open"
      },
      designIntent: {
        component,
        variant: s.variant || "default"
      },
      animationIntent: s.animationIntent || (s.transition && s.transition.type === "morph" ? "TRANSFORM" : "REVEAL"),
      speakerNotes: s.notes || s.speakerNotes || ""
    };

    return SlideIntentSchema.parse(rawIntent);
  });
}

/**
 * Convert PowerPointModel to legacy SlideDeck structure for backward compatibility
 */
function powerPointModelToLegacySlideDeck(model, projectId) {
  if (!model || !Array.isArray(model.slides)) {
    return { projectId: projectId || "p1", aspectRatio: "16:9", slides: [] };
  }

  const slides = model.slides.map((s, idx) => {
    const elements = (s.elements || []).map((el, elIdx) => {
      // Map 10 x 5.625 inches box to 1280 x 720 coordinates
      const box = el.box || { x: 0.5, y: 0.5, width: 9, height: 4 };
      const rawX = Math.round((box.x / SLIDE_METRICS.width) * 1280);
      const rawY = Math.round((box.y / SLIDE_METRICS.height) * 720);
      const rawW = Math.round((box.width / SLIDE_METRICS.width) * 1280);
      const rawH = Math.round((box.height / SLIDE_METRICS.height) * 720);

      const legacyEl = {
        id: el.id || `el-${idx + 1}-${elIdx + 1}`,
        type: el.type === "svg" ? "image" : (el.type || "text"),
        x: rawX,
        y: rawY,
        w: rawW,
        h: rawH
      };

      if (el.stableId) legacyEl.stableId = el.stableId;
      if (el.content !== undefined) legacyEl.text = String(el.content);
      if (el.style) {
        if (el.style.fontSize) legacyEl.fontSize = el.style.fontSize;
        if (el.style.bold) legacyEl.fontWeight = "bold";
        if (el.style.fontColor) legacyEl.fontColor = `#${el.style.fontColor}`;
        if (el.style.align) legacyEl.align = el.style.align;
        if (el.style.fillColor) legacyEl.fillColor = `#${el.style.fillColor}`;
        if (el.style.strokeColor) legacyEl.strokeColor = `#${el.style.strokeColor}`;
      }
      if (el.imageUrl || el.imagePath) legacyEl.imageUrl = el.imageUrl || el.imagePath;
      if (el.animation) legacyEl.animation = el.animation;

      return legacyEl;
    });

    return {
      id: s.id || `sld-${idx + 1}`,
      slideNumber: s.slideNumber || (idx + 1),
      layout: "text_image",
      title: s.title || `Slide ${idx + 1}`,
      transition: s.transition || { type: "fade", durationMs: 500 },
      notes: s.notes || "",
      elements
    };
  });

  return {
    projectId: projectId || model.deckId || "p1",
    aspectRatio: "16:9",
    slides
  };
}

module.exports = {
  mapLegacyLayoutToPurpose,
  legacySlideDeckToSlideIntents,
  powerPointModelToLegacySlideDeck
};
