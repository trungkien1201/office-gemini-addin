"use strict";

const { BaseComponent } = require("./baseComponent");
const { getHeaderBodyZones } = require("../layout/safeArea");
const { createFlexNode } = require("../layout/yogaAdapter");
const { fitText } = require("../typography/textFit");
const { cleanHex } = require("../utils/color");

const { VocabularyContentSchema, normalizeVocabularyContent } = require("../schema/componentContentSchemas");

/**
 * VOCABULARY Component
 * Educational vocabulary card presentation:
 * - 2 to 3 cards displaying keyword, explanation and example sentence
 */
class VocabularyComponent extends BaseComponent {
  constructor() {
    super({
      id: "VOCABULARY",
      name: "Từ vựng & Giải nghĩa",
      description: "Thẻ từ vựng gồm từ ngữ, từ loại/phát âm, giải nghĩa và câu ví dụ minh họa.",
      supportedPurposes: ["vocabulary", "introduce_concept", "practice"],
      supportedGrades: ["all"],
      variants: ["image_cards", "word_cards", "two_column", "gallery", "two_cards", "three_cards"],
      contentSchema: VocabularyContentSchema,
      defaultContent: {
        items: [
          { word: "nơ", meaning: "Dải lụa hoặc ruy băng thắt thành hình cánh bướm.", example: "Bé cài chiếc nơ đỏ rất xinh." },
          { word: "ca nô", meaning: "Thuyền nhỏ có động cơ chạy nhanh trên mặt nước.", example: "Bố mẹ cho em đi dạo bằng ca nô." }
        ]
      },
      normalizeContent: normalizeVocabularyContent
    });
  }

  renderLayout(props, context) {
    const { theme } = context;
    const { header, body } = getHeaderBodyZones(0.75, 0.2);

    const titleText = props.title || "Từ vựng trọng tâm";
    const hasItems = props.content && (
      (Array.isArray(props.content.items) && props.content.items.length > 0) ||
      (Array.isArray(props.content.words) && props.content.words.length > 0) ||
      (Array.isArray(props.content.vocabulary) && props.content.vocabulary.length > 0)
    );
    const content = hasItems ? props.content : (props.content === undefined ? this.defaultContent : props.content);
    const norm = normalizeVocabularyContent(content);
    const rawItems = norm.items;

    const count = Math.min(3, Math.max(1, rawItems.length));
    const items = rawItems.slice(0, count);
    const colGap = 0.35;
    const colW = Number(((body.width - colGap * (count - 1)) / count).toFixed(3));
    const rowContainer = createFlexNode({
      flexDirection: "row",
      gap: colGap,
      width: body.width,
      height: body.height
    });
    const colNodes = [];
    for (let i = 0; i < count; i++) {
      const node = createFlexNode({ width: colW, height: body.height });
      rowContainer.appendChild(node);
      colNodes.push(node);
    }
    rowContainer.calculateLayout(body.width, body.height, body.x, body.y);
    const columns = colNodes.map(cn => cn.computedLayout);

    const elements = [];

    // Header
    elements.push({
      id: "vocab-title",
      stableId: "!!slide-title",
      type: "text",
      box: header,
      style: {
        fontFace: theme.typography.headingFont,
        fontSize: 32,
        bold: true,
        fontColor: cleanHex(theme.colors.textPrimary),
        align: "left",
        valign: "middle"
      },
      content: `📖 ${titleText}`
    });

    for (let i = 0; i < count; i++) {
      const col = columns[i];
      const item = items[i] || {};
      const wordText = item.word || `Từ vựng ${i + 1}`;
      const meaningText = item.meaning || item.definition || "Giải nghĩa từ.";
      const exampleText = item.example || "";

      // Background card
      elements.push({
        id: `vocab-card-${i}-bg`,
        type: "shape",
        shapeType: "roundRect",
        box: col,
        style: {
          fillColor: cleanHex(theme.colors.surface),
          strokeColor: cleanHex(theme.colors.primary),
          strokeWidth: 1.5,
          radius: theme.radius.medium || 0.16
        }
      });

      // Word title
      const wordH = 0.8;
      elements.push({
        id: `vocab-word-${i}`,
        type: "text",
        box: {
          x: Number((col.x + 0.2).toFixed(3)),
          y: Number((col.y + 0.2).toFixed(3)),
          width: Number((col.width - 0.4).toFixed(3)),
          height: wordH
        },
        style: {
          fontFace: theme.typography.headingFont,
          fontSize: 32,
          bold: true,
          fontColor: cleanHex(theme.colors.primary),
          align: "center",
          valign: "middle"
        },
        content: wordText,
        animation: { effect: "zoom", trigger: "onClick" }
      });

      // Divider line
      elements.push({
        id: `vocab-div-${i}`,
        type: "shape",
        shapeType: "rect",
        box: {
          x: Number((col.x + 0.4).toFixed(3)),
          y: Number((col.y + wordH + 0.2).toFixed(3)),
          width: Number((col.width - 0.8).toFixed(3)),
          height: 0.02
        },
        style: {
          fillColor: cleanHex(theme.colors.surfaceElevated),
          strokeColor: cleanHex(theme.colors.surfaceElevated),
          strokeWidth: 1
        }
      });

      // Meaning text
      const textStartY = Number((col.y + wordH + 0.35).toFixed(3));
      const textH = Number((col.y + col.height - textStartY - 0.2).toFixed(3));
      const fullContent = exampleText
        ? `Nghĩa: ${meaningText}\n\nVí dụ: "${exampleText}"`
        : `Nghĩa: ${meaningText}`;

      const fitRes = fitText({
        text: fullContent,
        maxWidth: col.width - 0.4,
        maxHeight: textH,
        profileRole: "body",
        grade: context.grade || 1
      });

      elements.push({
        id: `vocab-text-${i}`,
        type: "text",
        box: {
          x: Number((col.x + 0.2).toFixed(3)),
          y: textStartY,
          width: Number((col.width - 0.4).toFixed(3)),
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
        content: fullContent,
        animation: { effect: "fade", trigger: "withPrev" }
      });
    }

    return {
      elements: this.postProcessElements(elements),
      animationPlan: [
        { targetId: "vocab-word-0", effect: "zoom" },
        { targetId: "vocab-word-1", effect: "zoom" }
      ],
      layoutProvider: rowContainer.layoutProvider
    };
  }
}

module.exports = {
  VocabularyComponent
};
