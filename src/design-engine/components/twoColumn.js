"use strict";

const { BaseComponent } = require("./baseComponent");
const { getHeaderBodyZones, splitColumns } = require("../layout/safeArea");
const { fitText } = require("../typography/textFit");
const { cleanHex } = require("../utils/color");

const { TwoColumnContentSchema, normalizeTwoColumnContent } = require("../schema/componentContentSchemas");

class TwoColumnComponent extends BaseComponent {
  constructor() {
    super({
      id: "TWO_COLUMN",
      name: "Hai cột thông tin / Hoạt động song hành",
      description: "Bố cục hai cột đối xứng cho hoạt động học tập, hai phần kiến thức hoặc thẻ bài tập.",
      supportedPurposes: ["introduce_concept", "practice", "general", "compare"],
      supportedGrades: ["all"],
      variants: ["cards", "minimal"],
      contentSchema: TwoColumnContentSchema,
      defaultContent: {
        col1Title: "Cột 1",
        col1Text: "",
        col2Title: "Cột 2",
        col2Text: ""
      },
      normalizeContent: normalizeTwoColumnContent
    });
  }

  renderLayout(props, context) {
    const { theme } = context;
    const { header, body } = getHeaderBodyZones(0.75, 0.2);

    const titleText = props.title || "Nội dung bài học";
    const [col1, col2] = splitColumns(body, 2, 0.35);

    const leftData = props.content && (props.content.column1 || props.content.left || props.content.part1) || {};
    const rightData = props.content && (props.content.column2 || props.content.right || props.content.part2) || {};

    const leftTitle = leftData.title || "Phần 1";
    const leftText = leftData.text || leftData.content || (typeof leftData === "string" ? leftData : "Nội dung cột 1");

    const rightTitle = rightData.title || "Phần 2";
    const rightText = rightData.text || rightData.content || (typeof rightData === "string" ? rightData : "Nội dung cột 2");

    const elements = [];

    // Title Header
    elements.push({
      id: "two-col-title",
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
      content: titleText
    });

    // Column 1 Background Card
    elements.push({
      id: "col1-bg",
      type: "shape",
      shapeType: "roundRect",
      box: col1,
      style: {
        fillColor: cleanHex(theme.colors.surface),
        strokeColor: cleanHex(theme.colors.primary),
        strokeWidth: 1.5,
        radius: theme.radius.medium || 0.16
      }
    });

    // Column 1 Title Header
    const colTitleH = 0.55;
    elements.push({
      id: "col1-title",
      type: "text",
      box: {
        x: Number((col1.x + 0.2).toFixed(3)),
        y: Number((col1.y + 0.15).toFixed(3)),
        width: Number((col1.width - 0.4).toFixed(3)),
        height: colTitleH
      },
      style: {
        fontFace: theme.typography.headingFont,
        fontSize: 24,
        bold: true,
        fontColor: cleanHex(theme.colors.primary),
        align: "center",
        valign: "middle"
      },
      content: leftTitle
    });

    // Column 1 Text
    const colTextY = Number((col1.y + colTitleH + 0.2).toFixed(3));
    const colTextH = Number((col1.y + col1.height - colTextY - 0.2).toFixed(3));
    const col1Fit = fitText({
      text: leftText,
      maxWidth: col1.width - 0.4,
      maxHeight: colTextH,
      profileRole: "body",
      grade: context.grade || 1
    });

    elements.push({
      id: "col1-text",
      type: "text",
      box: {
        x: Number((col1.x + 0.2).toFixed(3)),
        y: colTextY,
        width: Number((col1.width - 0.4).toFixed(3)),
        height: colTextH
      },
      style: {
        fontFace: theme.typography.bodyFont,
        fontSize: col1Fit.fontSize,
        bold: false,
        fontColor: cleanHex(theme.colors.textPrimary),
        align: "left",
        valign: "top"
      },
      content: leftText,
      animation: { effect: "fade", trigger: "onClick" }
    });

    // Column 2 Background Card
    elements.push({
      id: "col2-bg",
      type: "shape",
      shapeType: "roundRect",
      box: col2,
      style: {
        fillColor: cleanHex(theme.colors.surfaceElevated),
        strokeColor: cleanHex(theme.colors.secondary),
        strokeWidth: 1.5,
        radius: theme.radius.medium || 0.16
      }
    });

    // Column 2 Title Header
    elements.push({
      id: "col2-title",
      type: "text",
      box: {
        x: Number((col2.x + 0.2).toFixed(3)),
        y: Number((col2.y + 0.15).toFixed(3)),
        width: Number((col2.width - 0.4).toFixed(3)),
        height: colTitleH
      },
      style: {
        fontFace: theme.typography.headingFont,
        fontSize: 24,
        bold: true,
        fontColor: cleanHex(theme.colors.secondary),
        align: "center",
        valign: "middle"
      },
      content: rightTitle
    });

    // Column 2 Text
    const col2Fit = fitText({
      text: rightText,
      maxWidth: col2.width - 0.4,
      maxHeight: colTextH,
      profileRole: "body",
      grade: context.grade || 1
    });

    elements.push({
      id: "col2-text",
      type: "text",
      box: {
        x: Number((col2.x + 0.2).toFixed(3)),
        y: colTextY,
        width: Number((col2.width - 0.4).toFixed(3)),
        height: colTextH
      },
      style: {
        fontFace: theme.typography.bodyFont,
        fontSize: col2Fit.fontSize,
        bold: false,
        fontColor: cleanHex(theme.colors.textPrimary),
        align: "left",
        valign: "top"
      },
      content: rightText,
      animation: { effect: "fade", trigger: "onClick" }
    });

    return {
      elements: this.postProcessElements(elements),
      animationPlan: [
        { targetId: "col1-text", effect: "fade" },
        { targetId: "col2-text", effect: "fade" }
      ]
    };
  }
}

module.exports = {
  TwoColumnComponent
};
