"use strict";

const { BaseComponent } = require("./baseComponent");
const { getHeaderBodyZones } = require("../layout/safeArea");
const { createFlexNode } = require("../layout/yogaAdapter");
const { fitText } = require("../typography/textFit");
const { cleanHex } = require("../utils/color");

const { HeroKeywordContentSchema, normalizeHeroKeywordContent } = require("../schema/componentContentSchemas");

class HeroKeywordComponent extends BaseComponent {
  constructor() {
    super({
      id: "HERO_KEYWORD",
      name: "Từ khóa nổi bật / Tiêu đề chính",
      description: "Dành cho slide tiêu đề bài học, từ khóa trung tâm hoặc giới thiệu âm vần lớn.",
      supportedPurposes: ["title", "intro", "introduce_concept", "introduce_letter"],
      supportedGrades: ["all"],
      variants: ["center", "card_elevated"],
      contentSchema: HeroKeywordContentSchema,
      defaultContent: {
        keyword: "Từ khóa trọng tâm",
        supportingText: ""
      },
      normalizeContent: normalizeHeroKeywordContent
    });
  }

  renderLayout(props, context) {
    const { theme, typographyProfile } = context;
    const { header, body } = getHeaderBodyZones(0.9, 0.2);

    const titleText = props.title || "Bài giảng";
    const keywordText = props.content && (props.content.keyword || props.content.keyConcept || props.content.mainKeyword)
      ? String(props.content.keyword || props.content.keyConcept || props.content.mainKeyword)
      : titleText;
    const supportingText = props.content && (props.content.supportingText || props.content.subtitle || props.subtitle) || "";

    const elements = [];

    // 1. Title Header Element
    const titleColor = cleanHex(theme.colors.textPrimary);
    elements.push({
      id: "hero-title",
      stableId: "!!hero-title",
      type: "text",
      box: header,
      style: {
        fontFace: theme.typography.headingFont,
        fontSize: 34,
        bold: true,
        fontColor: titleColor,
        align: "center",
        valign: "middle"
      },
      content: titleText
    });

    // 2. Central Keyword Card
    const cardBg = cleanHex(theme.colors.surfaceElevated);
    const cardBorder = cleanHex(theme.colors.primary);
    elements.push({
      id: "hero-card-bg",
      type: "shape",
      shapeType: "roundRect",
      box: body,
      style: {
        fillColor: cardBg,
        strokeColor: cardBorder,
        strokeWidth: 2,
        radius: theme.radius.large || 0.28
      }
    });

    // 3. Fitted Keyword Text inside card
    const kwFit = fitText({
      text: keywordText,
      maxWidth: body.width - 0.6,
      maxHeight: supportingText ? body.height * 0.55 : body.height - 0.6,
      profileRole: "keyword",
      grade: context.grade || 1,
      bold: true
    });

    const kwY = supportingText ? Number((body.y + 0.3).toFixed(3)) : Number((body.y + (body.height - kwFit.estimatedHeight) / 2).toFixed(3));
    elements.push({
      id: "hero-keyword",
      stableId: `!!kw-${keywordText.slice(0, 10).toLowerCase().replace(/[^a-z0-9]/g, "")}`,
      type: "text",
      box: {
        x: Number((body.x + 0.3).toFixed(3)),
        y: kwY,
        width: Number((body.width - 0.6).toFixed(3)),
        height: Math.max(0.8, kwFit.estimatedHeight)
      },
      style: {
        fontFace: theme.typography.keywordFont,
        fontSize: kwFit.fontSize,
        bold: true,
        fontColor: cleanHex(theme.colors.primary),
        align: "center",
        valign: "middle"
      },
      content: keywordText,
      animation: { effect: "zoom", trigger: "onClick" }
    });

    // 4. Supporting Text (e.g. n + ơ = nơ, or subtitle)
    if (supportingText) {
      const subY = Number((kwY + kwFit.estimatedHeight + 0.2).toFixed(3));
      const subH = Number((body.y + body.height - subY - 0.2).toFixed(3));
      elements.push({
        id: "hero-supporting-text",
        type: "text",
        box: {
          x: Number((body.x + 0.5).toFixed(3)),
          y: subY,
          width: Number((body.width - 1.0).toFixed(3)),
          height: Math.max(0.4, subH)
        },
        style: {
          fontFace: theme.typography.bodyFont,
          fontSize: 24,
          bold: false,
          fontColor: cleanHex(theme.colors.textSecondary),
          align: "center",
          valign: "middle"
        },
        content: supportingText,
        animation: { effect: "fade", trigger: "withPrev" }
      });
    }

    return {
      elements: this.postProcessElements(elements),
      animationPlan: [
        { targetId: "hero-keyword", effect: "zoom" },
        { targetId: "hero-supporting-text", effect: "fade" }
      ]
    };
  }
}

module.exports = {
  HeroKeywordComponent
};
