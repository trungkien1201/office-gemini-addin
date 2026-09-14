"use strict";

const { BaseComponent } = require("./baseComponent");
const { getHeaderBodyZones } = require("../layout/safeArea");
const { createFlexNode } = require("../layout/yogaAdapter");
const { fitText } = require("../typography/textFit");
const { cleanHex } = require("../utils/color");

/**
 * THREE_CARDS Component
 * Triple cards layout: Perfect for Lesson Objectives (Kiến thức, Kỹ năng, Phẩm chất).
 */
const { ThreeCardsContentSchema, normalizeThreeCardsContent } = require("../schema/componentContentSchemas");

class ThreeCardsComponent extends BaseComponent {
  constructor() {
    super({
      id: "THREE_CARDS",
      name: "3 Thẻ thông tin / Mục tiêu bài học",
      description: "Bố cục 3 thẻ song song dành cho mục tiêu kiến thức, kỹ năng, phẩm chất hoặc 3 ý chính.",
      supportedPurposes: ["objectives", "general", "practice", "summary"],
      supportedGrades: ["all"],
      variants: ["equal_cards", "elevated_center"],
      contentSchema: ThreeCardsContentSchema,
      defaultContent: {
        cards: [
          { title: "Kiến thức", desc: "Nắm vững nội dung trọng tâm bài học.", icon: "book-open" },
          { title: "Kỹ năng", desc: "Thực hành giải bài tập và vận dụng linh hoạt.", icon: "check-circle" },
          { title: "Phẩm chất", desc: "Chăm chỉ, tích cực tham gia các hoạt động học tập.", icon: "star" }
        ]
      },
      normalizeContent: normalizeThreeCardsContent
    });
  }

  renderLayout(props, context) {
    const { theme } = context;
    const { header, body } = getHeaderBodyZones(0.75, 0.2);

    const titleText = props.title || "Mục tiêu bài học";
    const hasCards = props.content && Array.isArray(props.content.cards) && props.content.cards.length > 0;
    const content = hasCards ? props.content : this.defaultContent;
    const norm = normalizeThreeCardsContent(content);
    const rawCards = norm.cards.map((c, i) => ({
      title: c.title,
      icon: c.icon === "book-open" ? "🧠" : (c.icon === "check-circle" ? "🛠️" : "🌟"),
      text: c.desc || c.text || "Nội dung bài học."
    }));

    const cards = rawCards.length > 0 ? rawCards.slice(0, 4) : [];
    const numCards = Math.max(1, cards.length);

    const variant = props.variant || "equal_cards";
    const isElevatedCenter = variant === "elevated_center" && numCards === 3;
    const colGap = numCards > 1 ? 0.3 : 0;
    const colW = Number(((body.width - colGap * (numCards - 1)) / numCards).toFixed(3));

    const rowContainer = createFlexNode({
      flexDirection: "row",
      gap: colGap,
      alignItems: "center",
      width: body.width,
      height: body.height
    });

    const cardNodes = cards.map((c, i) => {
      const isCenter = isElevatedCenter && i === 1;
      const cardH = isCenter ? body.height : Number((body.height * (isElevatedCenter ? 0.92 : 1.0)).toFixed(3));
      const node = createFlexNode({
        width: colW,
        height: cardH,
        margin: { top: (isElevatedCenter && !isCenter) ? 0.18 : 0 }
      });
      rowContainer.appendChild(node);
      return node;
    });

    rowContainer.calculateLayout(body.width, body.height, body.x, body.y);
    const columns = cardNodes.map(cn => cn.computedLayout);
    const elements = [];

    // Header
    elements.push({
      id: "three-title",
      stableId: "!!slide-title",
      type: "text",
      box: header,
      style: {
        fontFace: theme.typography.headingFont,
        fontSize: 32,
        bold: true,
        fontColor: cleanHex(theme.colors.textPrimary),
        align: "center",
        valign: "middle"
      },
      content: `🎯 ${titleText}`
    });

    for (let i = 0; i < numCards; i++) {
      const col = columns[i] || { x: body.x, y: body.y, width: colW, height: body.height };
      const card = cards[i] || {};
      const cTitle = card.title || `Mục ${i + 1}`;
      const cIcon = card.icon || "📌";
      const cText = card.text || "";
      const isCenter = isElevatedCenter && i === 1;
      const isCenterElevated = isCenter;

      // Background Card
      elements.push({
        id: `three-card-${i}-bg`,
        type: "shape",
        shapeType: "roundRect",
        box: col,
        style: {
          fillColor: cleanHex(isCenterElevated ? (theme.colors.surfaceElevated || theme.colors.surface) : theme.colors.surface),
          strokeColor: isCenterElevated ? cleanHex(theme.colors.primary) : (i === 0 ? cleanHex(theme.colors.primary) : (i === 1 ? cleanHex(theme.colors.secondary) : cleanHex(theme.colors.accent))),
          strokeWidth: isCenterElevated ? 2.5 : 1.5,
          radius: theme.radius.medium || 0.16
        },
        animation: { effect: "fade", trigger: "onClick" }
      });

      // Card Header (Icon + Title)
      elements.push({
        id: `three-card-title-${i}`,
        type: "text",
        box: {
          x: Number((col.x + 0.15).toFixed(3)),
          y: Number((col.y + 0.15).toFixed(3)),
          width: Number((col.width - 0.3).toFixed(3)),
          height: 0.65
        },
        style: {
          fontFace: theme.typography.headingFont,
          fontSize: 22,
          bold: true,
          fontColor: i === 0 ? cleanHex(theme.colors.primary) : (i === 1 ? cleanHex(theme.colors.secondary) : cleanHex(theme.colors.accent)),
          align: "center",
          valign: "middle"
        },
        content: `${cIcon} ${cTitle}`
      });

      // Card Body Text
      const textY = Number((col.y + 0.85).toFixed(3));
      const textH = Number((col.y + col.height - textY - 0.15).toFixed(3));
      const fitRes = fitText({ text: cText, maxWidth: col.width - 0.3, maxHeight: textH, profileRole: "body", grade: context.grade || 1 });

      elements.push({
        id: `three-card-text-${i}`,
        type: "text",
        box: {
          x: Number((col.x + 0.15).toFixed(3)),
          y: textY,
          width: Number((col.width - 0.3).toFixed(3)),
          height: textH
        },
        style: {
          fontFace: theme.typography.bodyFont,
          fontSize: fitRes.fontSize,
          bold: false,
          fontColor: cleanHex(theme.colors.textPrimary),
          align: "left",
          valign: "top"
        },
        content: cText
      });
    }

    return {
      elements: this.postProcessElements(elements),
      animationPlan: [
        { targetId: "three-card-0-bg", effect: "fade" },
        { targetId: "three-card-1-bg", effect: "fade" },
        { targetId: "three-card-2-bg", effect: "fade" }
      ],
      layoutProvider: rowContainer.layoutProvider
    };
  }
}

module.exports = {
  ThreeCardsComponent
};
