"use strict";

const { BaseComponent } = require("./baseComponent");
const { getHeaderBodyZones } = require("../layout/safeArea");
const { fitText } = require("../typography/textFit");
const { cleanHex } = require("../utils/color");

/**
 * SUMMARY Component
 * Final recap of the lesson objectives and student achievements.
 */
const { SummaryContentSchema, normalizeSummaryContent } = require("../schema/componentContentSchemas");

class SummaryComponent extends BaseComponent {
  constructor() {
    super({
      id: "SUMMARY",
      name: "Tổng kết & Ghi nhớ",
      description: "Tổng kết các kiến thức trọng tâm đã học trong tiết học và tuyên dương học sinh.",
      supportedPurposes: ["summary", "general"],
      supportedGrades: ["all"],
      variants: ["recap_cards", "mindmap_light", "big_3_takeaways", "bullet_cards", "badge_center"],
      contentSchema: SummaryContentSchema,
      defaultContent: {
        takeaways: [
          "Ghi nhớ các kiến thức trọng tâm của bài học.",
          "Vận dụng kiến thức đã học vào thực tế và bài tập mở rộng."
        ]
      },
      normalizeContent: normalizeSummaryContent
    });
  }

  renderLayout(props, context) {
    const { theme } = context;
    const { header, body } = getHeaderBodyZones(0.75, 0.2);

    const titleText = props.title || "Tổng kết bài học";
    const rawTakeaways = Array.isArray(props.content && props.content.takeaways)
      ? props.content.takeaways
      : (Array.isArray(props.content && props.content.items)
          ? props.content.items
          : [
              "Nhận biết và phát âm đúng âm n và chữ n.",
              "Đọc trơn các tiếng, từ ngữ ứng dụng chứa âm n.",
              "Biết viết chữ n và các từ ngữ khóa vào vở bài tập."
            ]);

    const elements = [];

    // Header
    elements.push({
      id: "sum-title",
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
      content: `🎉 ${titleText}`
    });

    // Main Card Background
    elements.push({
      id: "sum-card-bg",
      type: "shape",
      shapeType: "roundRect",
      box: body,
      style: {
        fillColor: cleanHex(theme.colors.surface),
        strokeColor: cleanHex(theme.colors.primary),
        strokeWidth: 2,
        radius: theme.radius.large || 0.28
      }
    });

    // Award / Praise Banner at Top of Card
    const badgeH = 0.7;
    elements.push({
      id: "sum-badge",
      type: "text",
      box: {
        x: body.x,
        y: Number((body.y + 0.15).toFixed(3)),
        width: body.width,
        height: badgeH
      },
      style: {
        fontFace: theme.typography.headingFont,
        fontSize: 24,
        bold: true,
        fontColor: cleanHex(theme.colors.accent),
        align: "center",
        valign: "middle"
      },
      content: "⭐ EM ĐÃ HOÀN THÀNH TỐT TIẾT HỌC HÔM NAY! ⭐"
    });

    // Takeaways list
    const listY = Number((body.y + badgeH + 0.25).toFixed(3));
    const listH = Number((body.y + body.height - listY - 0.2).toFixed(3));
    const listText = rawTakeaways.map(t => `✓  ${t}`).join("\n\n");

    const fitRes = fitText({
      text: listText,
      maxWidth: body.width - 0.8,
      maxHeight: listH,
      profileRole: "body",
      grade: context.grade || 1
    });

    elements.push({
      id: "sum-list-text",
      type: "text",
      box: {
        x: Number((body.x + 0.4).toFixed(3)),
        y: listY,
        width: Number((body.width - 0.8).toFixed(3)),
        height: listH
      },
      style: {
        fontFace: theme.typography.bodyFont,
        fontSize: fitRes.fontSize,
        bold: false,
        fontColor: cleanHex(theme.colors.textPrimary),
        align: "left",
        valign: "top"
      },
      content: listText,
      animation: { effect: "fade", trigger: "onClick" }
    });

    return {
      elements: this.postProcessElements(elements),
      animationPlan: [
        { targetId: "sum-list-text", effect: "fade" }
      ]
    };
  }
}

module.exports = {
  SummaryComponent
};
