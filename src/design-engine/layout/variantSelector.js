"use strict";

/**
 * Component Variant Selector & Layout Diversity Engine (Section 13)
 * Intelligently picks component variants based on content structure, grade,
 * visual availability, and previous slides to maintain rhythm and avoid repetitive geometries.
 */

const COMPONENT_VARIANTS = {
  HERO_IMAGE: ["contained", "full_bleed", "image_left", "image_right", "centered_object", "floating_card"],
  LETTER_DISCOVERY: ["visual_left", "visual_right", "center_keyword", "split_letter_word"],
  WORD_BUILD: ["horizontal", "center_build", "progressive_vertical"],
  VOCABULARY: ["image_cards", "word_cards", "two_column", "gallery"],
  COMPARE: ["split", "versus", "table_light"],
  QUIZ: ["card_answers", "large_choices", "game_show"],
  SUMMARY: ["recap_cards", "mindmap_light", "big_3_takeaways"]
};

/**
 * Select the optimal variant for a given component and context
 */
function selectComponentVariant({
  componentId,
  content = {},
  visuals = [],
  grade = 1,
  previousVariants = [],
  previousComponents = []
} = {}) {
  const comp = String(componentId || "").toUpperCase();
  const available = COMPONENT_VARIANTS[comp] || [];
  if (available.length === 0) return "default";

  const hasVisual = Array.isArray(visuals) && visuals.some(v => v.path || v.imageUrl);
  const recentSameCompVariants = previousVariants.slice(-3);

  // Helper to pick alternative if top pick was just used
  const pickAlternative = (preferred, fallback) => {
    if (recentSameCompVariants.includes(preferred) && available.includes(fallback)) {
      return fallback;
    }
    return preferred;
  };

  switch (comp) {
    case "HERO_IMAGE": {
      if (!hasVisual) return "centered_object";
      const captionLen = (content.caption || "").length;
      if (captionLen > 60) return pickAlternative("image_left", "image_right");
      if (recentSameCompVariants.includes("full_bleed")) return "floating_card";
      return pickAlternative("contained", "full_bleed");
    }

    case "LETTER_DISCOVERY": {
      if (!hasVisual) return "center_keyword";
      const lastDiscovery = previousVariants.filter(v => ["visual_left", "visual_right"].includes(v)).pop();
      if (lastDiscovery === "visual_left") return "visual_right";
      return "visual_left";
    }

    case "WORD_BUILD": {
      const parts = content.parts || [];
      if (parts.length > 2) return "progressive_vertical";
      return pickAlternative("horizontal", "center_build");
    }

    case "VOCABULARY": {
      const items = content.items || content.words || [];
      if (!hasVisual || items.length <= 2) return "word_cards";
      if (items.length >= 4) return pickAlternative("image_cards", "two_column");
      return pickAlternative("image_cards", "gallery");
    }

    case "COMPARE": {
      const isVs = (content.criterion || "").toLowerCase().includes("vs") || (content.leftTitle && content.rightTitle);
      if (isVs && !recentSameCompVariants.includes("versus")) return "versus";
      return pickAlternative("split", "table_light");
    }

    case "QUIZ": {
      const options = content.options || [];
      const hasLongOption = options.some(o => (typeof o === "string" ? o : o.text || "").length > 40);
      if (hasLongOption) return "large_choices";
      if (grade <= 2) return pickAlternative("game_show", "card_answers");
      return "card_answers";
    }

    case "SUMMARY": {
      const takeaways = content.takeaways || content.points || [];
      if (takeaways.length === 3) return pickAlternative("big_3_takeaways", "recap_cards");
      return "recap_cards";
    }

    default:
      return available[0] || "default";
  }
}

/**
 * Calculates a Layout Diversity Score (0-100) for a slide sequence.
 * Penalizes 3+ identical consecutive components or 2+ identical consecutive variants.
 */
function computeLayoutDiversityScore(slides = []) {
  if (!Array.isArray(slides) || slides.length <= 1) return 100;

  let score = 100;
  let consecutiveComponentCount = 1;
  let consecutiveVariantCount = 1;

  for (let i = 1; i < slides.length; i++) {
    const prev = slides[i - 1];
    const curr = slides[i];

    // Component repetition penalty
    if (prev.component === curr.component) {
      consecutiveComponentCount++;
      if (consecutiveComponentCount >= 3) {
        score -= (consecutiveComponentCount - 2) * 12;
      }
    } else {
      consecutiveComponentCount = 1;
    }

    // Variant repetition penalty
    if (prev.variant && curr.variant && prev.variant === curr.variant && prev.component === curr.component) {
      consecutiveVariantCount++;
      if (consecutiveVariantCount >= 2) {
        score -= (consecutiveVariantCount - 1) * 8;
      }
    } else {
      consecutiveVariantCount = 1;
    }
  }

  return Math.max(0, Math.min(100, Math.round(score)));
}

module.exports = {
  COMPONENT_VARIANTS,
  selectComponentVariant,
  computeLayoutDiversityScore
};
