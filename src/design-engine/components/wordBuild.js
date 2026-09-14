"use strict";

const { BaseComponent } = require("./baseComponent");
const { getHeaderBodyZones } = require("../layout/safeArea");
const { cleanHex } = require("../utils/color");
const { WordBuildContentSchema, normalizeWordBuildContent } = require("../schema/componentContentSchemas");

/**
 * WORD_BUILD Component (Section VIII)
 * Semantic phonics assembly for primary school:
 * [ Initial Sound (n) ] + [ Rhyme (ơ) ]
 *               ↓
 *       [ Result Word (nơ) ]
 * Enables smooth PowerPoint Morph transitions matching stableIds from LETTER_DISCOVERY.
 */
class WordBuildComponent extends BaseComponent {
  constructor() {
    super({
      id: "WORD_BUILD",
      name: "Ghép tiếng & Đánh vần (Tiểu học)",
      description: "Quy trình ghép âm đầu và vần thành tiếng mới kèm dấu thanh và hình ảnh.",
      supportedPurposes: ["build_word", "practice", "introduce_concept"],
      supportedGrades: ["1", "2", "tiểu học"],
      variants: ["horizontal", "center_build", "progressive_vertical", "horizontal_assembly", "card_stack"],
      contentSchema: WordBuildContentSchema,
      defaultContent: {
        parts: ["n", "ơ"],
        result: "nơ",
        annotation: "Tiếng nơ có âm n đứng trước, âm ơ đứng sau."
      },
      normalizeContent: normalizeWordBuildContent
    });
  }

  renderLayout(props, context) {
    const { theme } = context;
    const { header, body } = getHeaderBodyZones(0.75, 0.2);

    const titleText = props.title || "Luyện đọc ghép tiếng";
    const norm = normalizeWordBuildContent(props.content);

    const initialSound = norm.parts[0] || "n";
    const rhyme = norm.parts.slice(1).join("") || "ơ";
    const resultWord = norm.result || `${initialSound}${rhyme}`;
    const meaning = norm.annotation || `Tiếng ${resultWord} có âm ${initialSound} đứng trước, âm ${rhyme} đứng sau.`;

    const elements = [];

    // Title Header
    elements.push({
      id: "wb-title",
      stableId: "!!slide-title",
      type: "text",
      box: header,
      style: {
        fontFace: theme.typography.headingFont,
        fontSize: 34,
        bold: true,
        fontColor: cleanHex(theme.colors.textPrimary),
        align: "center",
        valign: "middle"
      },
      content: titleText
    });

    // Body dimensions
    const topRowH = 1.4;
    const arrowH = 0.5;
    const bottomCardH = 1.6;

    // Top Row: [ Initial Sound ]  +  [ Rhyme ]
    const boxW = 2.4;
    const plusW = 0.8;
    const totalTopW = boxW + plusW + boxW;
    const startX = Number((body.x + (body.width - totalTopW) / 2).toFixed(3));
    const topY = Number((body.y + 0.1).toFixed(3));

    // Box 1: Initial sound (stableId matching letter from previous slide!)
    const initialBox = { x: startX, y: topY, width: boxW, height: topRowH };
    elements.push({
      id: "wb-initial-bg",
      type: "shape",
      shapeType: "roundRect",
      box: initialBox,
      style: {
        fillColor: cleanHex(theme.colors.surface),
        strokeColor: cleanHex(theme.colors.primary),
        strokeWidth: 2,
        radius: theme.radius.medium || 0.16
      }
    });

    elements.push({
      id: "wb-initial-text",
      stableId: `!!letter-${initialSound.toLowerCase()}`,
      type: "text",
      box: initialBox,
      style: {
        fontFace: theme.typography.keywordFont,
        fontSize: 52,
        bold: true,
        fontColor: cleanHex(theme.colors.primary),
        align: "center",
        valign: "middle"
      },
      content: initialSound,
      animation: { effect: "appear", trigger: "onClick" }
    });

    // Plus operator
    const plusBox = { x: Number((startX + boxW).toFixed(3)), y: topY, width: plusW, height: topRowH };
    elements.push({
      id: "wb-plus",
      type: "text",
      box: plusBox,
      style: {
        fontFace: theme.typography.headingFont,
        fontSize: 40,
        bold: true,
        fontColor: cleanHex(theme.colors.accent),
        align: "center",
        valign: "middle"
      },
      content: "+",
      animation: { effect: "appear", trigger: "withPrev" }
    });

    // Box 2: Rhyme
    const rhymeBox = { x: Number((startX + boxW + plusW).toFixed(3)), y: topY, width: boxW, height: topRowH };
    elements.push({
      id: "wb-rhyme-bg",
      type: "shape",
      shapeType: "roundRect",
      box: rhymeBox,
      style: {
        fillColor: cleanHex(theme.colors.surface),
        strokeColor: cleanHex(theme.colors.secondary),
        strokeWidth: 2,
        radius: theme.radius.medium || 0.16
      }
    });

    elements.push({
      id: "wb-rhyme-text",
      stableId: `!!rhyme-${rhyme.toLowerCase()}`,
      type: "text",
      box: rhymeBox,
      style: {
        fontFace: theme.typography.keywordFont,
        fontSize: 52,
        bold: true,
        fontColor: cleanHex(theme.colors.secondary),
        align: "center",
        valign: "middle"
      },
      content: rhyme,
      animation: { effect: "appear", trigger: "onClick" }
    });

    // Middle Row: Arrow Down
    const arrowY = Number((topY + topRowH + 0.1).toFixed(3));
    const arrowBox = {
      x: Number((body.x + (body.width - 2.0) / 2).toFixed(3)),
      y: arrowY,
      width: 2.0,
      height: arrowH
    };

    elements.push({
      id: "wb-arrow-down",
      type: "text",
      box: arrowBox,
      style: {
        fontFace: theme.typography.headingFont,
        fontSize: 32,
        bold: true,
        fontColor: cleanHex(theme.colors.textSecondary),
        align: "center",
        valign: "middle"
      },
      content: "↓",
      animation: { effect: "appear", trigger: "withPrev" }
    });

    // Bottom Row: Result Word Card
    const resultCardW = 4.8;
    const resultX = Number((body.x + (body.width - resultCardW) / 2).toFixed(3));
    const resultY = Number((arrowY + arrowH + 0.1).toFixed(3));
    const resultBox = { x: resultX, y: resultY, width: resultCardW, height: bottomCardH };

    elements.push({
      id: "wb-result-bg",
      type: "shape",
      shapeType: "roundRect",
      box: resultBox,
      style: {
        fillColor: cleanHex(theme.colors.surfaceElevated),
        strokeColor: cleanHex(theme.colors.primary),
        strokeWidth: 2.5,
        radius: theme.radius.large || 0.28
      }
    });

    elements.push({
      id: "wb-result-word",
      stableId: `!!word-${resultWord.toLowerCase()}`,
      type: "text",
      box: {
        x: resultX,
        y: resultY,
        width: resultCardW,
        height: Number((bottomCardH * 0.65).toFixed(3))
      },
      style: {
        fontFace: theme.typography.keywordFont,
        fontSize: 58,
        bold: true,
        fontColor: cleanHex(theme.colors.primary),
        align: "center",
        valign: "middle"
      },
      content: resultWord,
      animation: { effect: "zoom", trigger: "onClick" }
    });

    // Result Explanation / Meaning
    elements.push({
      id: "wb-result-meaning",
      type: "text",
      box: {
        x: Number((resultX + 0.2).toFixed(3)),
        y: Number((resultY + bottomCardH * 0.65).toFixed(3)),
        width: Number((resultCardW - 0.4).toFixed(3)),
        height: Number((bottomCardH * 0.35).toFixed(3))
      },
      style: {
        fontFace: theme.typography.bodyFont,
        fontSize: 20,
        bold: false,
        fontColor: cleanHex(theme.colors.textSecondary),
        align: "center",
        valign: "middle"
      },
      content: meaning,
      animation: { effect: "fade", trigger: "withPrev" }
    });

    return {
      elements: this.postProcessElements(elements),
      animationPlan: [
        { targetId: "wb-initial-text", effect: "appear" },
        { targetId: "wb-rhyme-text", effect: "appear" },
        { targetId: "wb-result-word", effect: "zoom" }
      ]
    };
  }
}

module.exports = {
  WordBuildComponent
};
