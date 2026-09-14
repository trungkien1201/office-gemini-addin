"use strict";

const { BaseComponent } = require("./baseComponent");
const { getHeaderBodyZones, splitColumns } = require("../layout/safeArea");
const { fitText } = require("../typography/textFit");
const { cleanHex } = require("../utils/color");

/**
 * COMPARE Component
 * Comparative analysis between 2 concepts, letters, or problems.
 */
const { CompareContentSchema, normalizeCompareContent } = require("../schema/componentContentSchemas");

class CompareComponent extends BaseComponent {
  constructor() {
    super({
      id: "COMPARE",
      name: "So sánh & Đối chiếu (2 Cột)",
      description: "So sánh hai khái niệm, âm vần hoặc phương pháp với màu sắc phân biệt trực quan.",
      supportedPurposes: ["compare", "introduce_concept", "practice"],
      supportedGrades: ["all"],
      variants: ["split", "versus", "table_light", "side_by_side", "vs_badge"],
      contentSchema: CompareContentSchema,
      defaultContent: {
        col1Title: "Đối tượng A",
        col1Points: ["Đặc điểm 1"],
        col2Title: "Đối tượng B",
        col2Points: ["Đặc điểm 2"]
      },
      normalizeContent: normalizeCompareContent
    });
  }

  renderLayout(props, context) {
    const { theme } = context;
    const { header, body } = getHeaderBodyZones(0.75, 0.2);

    const titleText = props.title || "So sánh và đối chiếu";
    const [col1, col2] = splitColumns(body, 2, 0.4);

    const item1 = props.content && (props.content.concept1 || props.content.left || props.content.item1) || {
      title: "Âm n",
      points: ["Gồm 1 chữ n đơn", "Đọc là: nờ", "Ví dụ: quả na, chiếc nơ"]
    };
    const item2 = props.content && (props.content.concept2 || props.content.right || props.content.item2) || {
      title: "Âm nh",
      points: ["Gồm 2 chữ n và h ghép lại", "Đọc là: nhờ", "Ví dụ: ngôi nhà, quả nho"]
    };

    const elements = [];

    // Header
    elements.push({
      id: "comp-title",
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
      content: `⚖️ ${titleText}`
    });

    // Column 1 Card (Primary Color Accent)
    elements.push({
      id: "comp-c1-bg",
      type: "shape",
      shapeType: "roundRect",
      box: col1,
      style: {
        fillColor: cleanHex(theme.colors.surface),
        strokeColor: cleanHex(theme.colors.primary),
        strokeWidth: 2,
        radius: theme.radius.large || 0.28
      }
    });

    const cTitleH = 0.65;
    elements.push({
      id: "comp-c1-title",
      stableId: `!!compare-${String(item1.title || "c1").slice(0, 5).toLowerCase()}`,
      type: "text",
      box: {
        x: col1.x,
        y: Number((col1.y + 0.15).toFixed(3)),
        width: col1.width,
        height: cTitleH
      },
      style: {
        fontFace: theme.typography.headingFont,
        fontSize: 28,
        bold: true,
        fontColor: cleanHex(theme.colors.primary),
        align: "center",
        valign: "middle"
      },
      content: item1.title || "Khái niệm 1",
      animation: { effect: "fade", trigger: "onClick" }
    });

    const text1Y = Number((col1.y + cTitleH + 0.2).toFixed(3));
    const text1H = Number((col1.y + col1.height - text1Y - 0.2).toFixed(3));
    const rawText1 = Array.isArray(item1.points) ? item1.points.map(p => `• ${p}`).join("\n\n") : String(item1.text || "");
    const fit1 = fitText({ text: rawText1, maxWidth: col1.width - 0.4, maxHeight: text1H, profileRole: "body", grade: context.grade || 1 });

    elements.push({
      id: "comp-c1-body",
      type: "text",
      box: {
        x: Number((col1.x + 0.2).toFixed(3)),
        y: text1Y,
        width: Number((col1.width - 0.4).toFixed(3)),
        height: text1H
      },
      style: {
        fontFace: theme.typography.bodyFont,
        fontSize: fit1.fontSize,
        bold: false,
        fontColor: cleanHex(theme.colors.textPrimary),
        align: "left",
        valign: "top"
      },
      content: rawText1,
      animation: { effect: "fade", trigger: "withPrev" }
    });

    // Column 2 Card (Secondary/Purple Color Accent)
    elements.push({
      id: "comp-c2-bg",
      type: "shape",
      shapeType: "roundRect",
      box: col2,
      style: {
        fillColor: cleanHex(theme.colors.surfaceElevated),
        strokeColor: cleanHex(theme.colors.secondary),
        strokeWidth: 2,
        radius: theme.radius.large || 0.28
      }
    });

    elements.push({
      id: "comp-c2-title",
      stableId: `!!compare-${String(item2.title || "c2").slice(0, 5).toLowerCase()}`,
      type: "text",
      box: {
        x: col2.x,
        y: Number((col2.y + 0.15).toFixed(3)),
        width: col2.width,
        height: cTitleH
      },
      style: {
        fontFace: theme.typography.headingFont,
        fontSize: 28,
        bold: true,
        fontColor: cleanHex(theme.colors.secondary),
        align: "center",
        valign: "middle"
      },
      content: item2.title || "Khái niệm 2",
      animation: { effect: "fade", trigger: "onClick" }
    });

    const rawText2 = Array.isArray(item2.points) ? item2.points.map(p => `• ${p}`).join("\n\n") : String(item2.text || "");
    const fit2 = fitText({ text: rawText2, maxWidth: col2.width - 0.4, maxHeight: text1H, profileRole: "body", grade: context.grade || 1 });

    elements.push({
      id: "comp-c2-body",
      type: "text",
      box: {
        x: Number((col2.x + 0.2).toFixed(3)),
        y: text1Y,
        width: Number((col2.width - 0.4).toFixed(3)),
        height: text1H
      },
      style: {
        fontFace: theme.typography.bodyFont,
        fontSize: fit2.fontSize,
        bold: false,
        fontColor: cleanHex(theme.colors.textPrimary),
        align: "left",
        valign: "top"
      },
      content: rawText2,
      animation: { effect: "fade", trigger: "withPrev" }
    });

    return {
      elements: this.postProcessElements(elements),
      animationPlan: [
        { targetId: "comp-c1-title", effect: "fade" },
        { targetId: "comp-c2-title", effect: "fade" }
      ]
    };
  }
}

module.exports = {
  CompareComponent
};
