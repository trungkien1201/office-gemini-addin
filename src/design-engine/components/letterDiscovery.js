"use strict";

const { BaseComponent } = require("./baseComponent");
const { getHeaderBodyZones, splitColumns } = require("../layout/safeArea");
const { fitText } = require("../typography/textFit");
const { cleanHex } = require("../utils/color");

/**
 * LETTER_DISCOVERY Component (Section VIII)
 * Specially designed for Grade 1 Vietnamese phonics (Tiếng Việt Lớp 1).
 * Features:
 * - Slide Title (e.g. "Làm quen với âm n")
 * - Left: Textbook image (e.g. "cái nơ")
 * - Right: Giant lowercase & uppercase letters (n, N)
 * - Bottom banner: Phonics blending formula (n + ơ = nơ)
 * - Stable ID for seamless Morph into WORD_BUILD
 */
const { LetterDiscoveryContentSchema, normalizeLetterDiscoveryContent } = require("../schema/componentContentSchemas");

class LetterDiscoveryComponent extends BaseComponent {
  constructor() {
    super({
      id: "LETTER_DISCOVERY",
      name: "Làm quen âm chữ (Tiểu học)",
      description: "Dành cho môn Tiếng Việt Lớp 1: Khám phá âm, nhận diện chữ in thường, in hoa và tiếng khóa.",
      supportedPurposes: ["introduce_letter", "introduce_concept"],
      supportedGrades: ["1", "2", "tiểu học"],
      variants: ["visual_left", "visual_right", "center_keyword", "split_letter_word"],
      contentSchema: LetterDiscoveryContentSchema,
      defaultContent: {
        letter: "n",
        uppercaseLetter: "N",
        keyword: "nơ",
        composition: "n + ơ = nơ"
      },
      normalizeContent: normalizeLetterDiscoveryContent
    });
  }

  renderLayout(props, context) {
    const { theme } = context;
    const { header, body } = getHeaderBodyZones(0.75, 0.15);

    const titleText = props.title || "Làm quen với âm chữ mới";
    const norm = normalizeLetterDiscoveryContent(props.content);

    const letterLower = norm.letter;
    const letterUpper = norm.uppercaseLetter || letterLower.toUpperCase();
    const exampleWord = norm.keyword;
    const blendingFormula = norm.composition || `${letterLower} + ơ = ${exampleWord}`;
    const variant = props.variant || "visual_left";

    const visual = (props.visuals && props.visuals[0]) || {};

    const elements = [];

    // 1. Slide Title Header
    elements.push({
      id: "ld-title",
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

    // 2. Main Body: Split into Upper Work Zone (70%) and Blending Formula Banner (30%)
    const formulaHeight = 0.9;
    const formulaGap = 0.2;
    const workZoneHeight = Number((body.height - formulaHeight - formulaGap).toFixed(3));

    const workZone = {
      x: body.x,
      y: body.y,
      width: body.width,
      height: workZoneHeight
    };

    const [colA, colB] = splitColumns(workZone, 2, 0.4);
    const isRight = variant === "visual_right";
    const leftWork = isRight ? colB : colA;
    const rightWork = isRight ? colA : colB;

    // Left Work: Textbook Image Container
    if (visual.path || visual.imageUrl) {
      elements.push({
        id: "ld-image",
        type: "image",
        box: leftWork,
        imagePath: visual.path,
        imageUrl: visual.imageUrl,
        animation: { effect: "fade", trigger: "onClick" }
      });
    } else {
      // Elegant Illustration Placeholder card
      elements.push({
        id: "ld-image-card",
        type: "shape",
        shapeType: "roundRect",
        box: leftWork,
        style: {
          fillColor: cleanHex(theme.colors.surfaceElevated),
          strokeColor: cleanHex(theme.colors.primary),
          strokeWidth: 2,
          radius: theme.radius.large || 0.28
        }
      });
      elements.push({
        id: "ld-image-label",
        type: "text",
        box: leftWork,
        style: {
          fontFace: theme.typography.headingFont,
          fontSize: 24,
          bold: true,
          fontColor: cleanHex(theme.colors.primary),
          align: "center",
          valign: "middle"
        },
        content: `🖼️ [${visual.altText || visual.subject || `Hình ${exampleWord}`}]`
      });
    }

    // Right Work: Giant Letter Display Card (lowercase + uppercase)
    elements.push({
      id: "ld-letters-card",
      type: "shape",
      shapeType: "roundRect",
      box: rightWork,
      style: {
        fillColor: cleanHex(theme.colors.surface),
        strokeColor: cleanHex(theme.colors.accent),
        strokeWidth: 2,
        radius: theme.radius.large || 0.28
      }
    });

    // Lowercase letter (Giant font e.g. 64pt)
    const letterBoxHeight = Number((rightWork.height * 0.55).toFixed(3));
    elements.push({
      id: "ld-letter-lower",
      stableId: `!!letter-${letterLower}`,
      type: "text",
      box: {
        x: rightWork.x,
        y: Number((rightWork.y + 0.15).toFixed(3)),
        width: rightWork.width,
        height: letterBoxHeight
      },
      style: {
        fontFace: theme.typography.keywordFont,
        fontSize: 64,
        bold: true,
        fontColor: cleanHex(theme.colors.primary),
        align: "center",
        valign: "middle"
      },
      content: letterLower,
      animation: { effect: "zoom", trigger: "onClick" }
    });

    // Uppercase letter (Secondary headline font e.g. 36pt)
    elements.push({
      id: "ld-letter-upper",
      stableId: `!!letter-upper-${letterLower}`,
      type: "text",
      box: {
        x: rightWork.x,
        y: Number((rightWork.y + letterBoxHeight + 0.1).toFixed(3)),
        width: rightWork.width,
        height: Number((rightWork.height - letterBoxHeight - 0.2).toFixed(3))
      },
      style: {
        fontFace: theme.typography.keywordFont,
        fontSize: 36,
        bold: true,
        fontColor: cleanHex(theme.colors.textSecondary),
        align: "center",
        valign: "middle"
      },
      content: `Chữ hoa: ${letterUpper}`,
      animation: { effect: "fade", trigger: "withPrev" }
    });

    // 3. Bottom Banner: Blending formula (n + ơ = nơ)
    const formulaY = Number((body.y + workZoneHeight + formulaGap).toFixed(3));
    const formulaBox = {
      x: body.x,
      y: formulaY,
      width: body.width,
      height: formulaHeight
    };

    elements.push({
      id: "ld-formula-bg",
      type: "shape",
      shapeType: "roundRect",
      box: formulaBox,
      style: {
        fillColor: cleanHex(theme.colors.surfaceElevated),
        strokeColor: cleanHex(theme.colors.primary),
        strokeWidth: 1.5,
        radius: theme.radius.medium || 0.16
      }
    });

    elements.push({
      id: "ld-formula-text",
      stableId: `!!formula-${letterLower}`,
      type: "text",
      box: formulaBox,
      style: {
        fontFace: theme.typography.headingFont,
        fontSize: 32,
        bold: true,
        fontColor: cleanHex(theme.colors.textPrimary),
        align: "center",
        valign: "middle"
      },
      content: blendingFormula,
      animation: { effect: "appear", trigger: "onClick" }
    });

    return {
      elements: this.postProcessElements(elements),
      animationPlan: [
        { targetId: "ld-letter-lower", effect: "zoom" },
        { targetId: "ld-formula-text", effect: "appear" }
      ]
    };
  }
}

module.exports = {
  LetterDiscoveryComponent
};
