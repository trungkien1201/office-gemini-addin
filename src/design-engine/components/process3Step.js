"use strict";

const { BaseComponent } = require("./baseComponent");
const { getHeaderBodyZones, splitColumns } = require("../layout/safeArea");
const { fitText } = require("../typography/textFit");
const { cleanHex } = require("../utils/color");

/**
 * PROCESS_3_STEP Component
 * Sequential 3-step learning pathway (Bước 1 -> Bước 2 -> Bước 3).
 */
const { Process3StepContentSchema, normalizeProcess3StepContent } = require("../schema/componentContentSchemas");

class Process3StepComponent extends BaseComponent {
  constructor() {
    super({
      id: "PROCESS_3_STEP",
      name: "Quy trình 3 bước / Tiến trình bài học",
      description: "Quy trình 3 bước tuần tự có đánh số và mũi tên liên kết.",
      supportedPurposes: ["process", "practice", "experiment", "general"],
      supportedGrades: ["all"],
      variants: ["horizontal_cards", "numbered_path"],
      contentSchema: Process3StepContentSchema,
      defaultContent: {
        steps: [
          { title: "Quan sát & Nhận biết", description: "Theo dõi hình vẽ và phát hiện dấu hiệu." },
          { title: "Luyện tập & Thực hành", description: "Làm theo hướng dẫn mẫu của thầy cô." },
          { title: "Vận dụng & Ghi nhớ", description: "Tự giải quyết bài tập tương tự." }
        ]
      },
      normalizeContent: normalizeProcess3StepContent
    });
  }

  renderLayout(props, context) {
    const { theme } = context;
    const { header, body } = getHeaderBodyZones(0.75, 0.2);

    const titleText = props.title || "Các bước thực hiện";
    const norm = normalizeProcess3StepContent(props.content);
    const steps = norm.steps.map((s, idx) => ({
      step: idx + 1,
      title: s.title,
      desc: s.description || ""
    }));

    const columns = splitColumns(body, 3, 0.3);
    const elements = [];

    // Header
    elements.push({
      id: "proc-title",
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
      content: `⚡ ${titleText}`
    });

    for (let i = 0; i < 3; i++) {
      const col = columns[i];
      const sData = (steps && steps[i]) || {};
      const sNum = i + 1;
      const sTitle = sData.title || `Bước ${sNum}`;
      const sDesc = sData.desc || sData.text || "";

      // Step Background Card
      elements.push({
        id: `proc-card-${i}-bg`,
        type: "shape",
        shapeType: "roundRect",
        box: col,
        style: {
          fillColor: cleanHex(theme.colors.surface),
          strokeColor: i === 0 ? cleanHex(theme.colors.primary) : (i === 1 ? cleanHex(theme.colors.accent) : cleanHex(theme.colors.success)),
          strokeWidth: 1.5,
          radius: theme.radius.medium || 0.16
        },
        animation: { effect: "flyIn", trigger: "onClick" }
      });

      // Step Number Badge (Circle or Pill)
      const badgeH = 0.65;
      elements.push({
        id: `proc-badge-${i}`,
        type: "shape",
        shapeType: "circle",
        box: {
          x: Number((col.x + (col.width - 0.65) / 2).toFixed(3)),
          y: Number((col.y + 0.2).toFixed(3)),
          width: 0.65,
          height: badgeH
        },
        style: {
          fillColor: i === 0 ? cleanHex(theme.colors.primary) : (i === 1 ? cleanHex(theme.colors.accent) : cleanHex(theme.colors.success)),
          strokeColor: "FFFFFF",
          strokeWidth: 1
        }
      });

      elements.push({
        id: `proc-num-${i}`,
        type: "text",
        box: {
          x: Number((col.x + (col.width - 0.65) / 2).toFixed(3)),
          y: Number((col.y + 0.2).toFixed(3)),
          width: 0.65,
          height: badgeH
        },
        style: {
          fontFace: theme.typography.headingFont,
          fontSize: 22,
          bold: true,
          fontColor: "FFFFFF",
          align: "center",
          valign: "middle"
        },
        content: String(sNum)
      });

      // Step Title
      const titleY = Number((col.y + badgeH + 0.35).toFixed(3));
      elements.push({
        id: `proc-step-title-${i}`,
        type: "text",
        box: {
          x: Number((col.x + 0.15).toFixed(3)),
          y: titleY,
          width: Number((col.width - 0.3).toFixed(3)),
          height: 0.65
        },
        style: {
          fontFace: theme.typography.headingFont,
          fontSize: 22,
          bold: true,
          fontColor: cleanHex(theme.colors.textPrimary),
          align: "center",
          valign: "middle"
        },
        content: sTitle
      });

      // Step Description
      const descY = Number((titleY + 0.75).toFixed(3));
      const descH = Number((col.y + col.height - descY - 0.15).toFixed(3));
      const fitDesc = fitText({ text: sDesc, maxWidth: col.width - 0.3, maxHeight: descH, profileRole: "body", grade: context.grade || 1 });

      elements.push({
        id: `proc-desc-${i}`,
        type: "text",
        box: {
          x: Number((col.x + 0.15).toFixed(3)),
          y: descY,
          width: Number((col.width - 0.3).toFixed(3)),
          height: descH
        },
        style: {
          fontFace: theme.typography.bodyFont,
          fontSize: fitDesc.fontSize,
          bold: false,
          fontColor: cleanHex(theme.colors.textSecondary),
          align: "center",
          valign: "top"
        },
        content: sDesc
      });
    }

    return {
      elements: this.postProcessElements(elements),
      animationPlan: [
        { targetId: "proc-card-0-bg", effect: "flyIn" },
        { targetId: "proc-card-1-bg", effect: "flyIn" },
        { targetId: "proc-card-2-bg", effect: "flyIn" }
      ]
    };
  }
}

module.exports = {
  Process3StepComponent
};
