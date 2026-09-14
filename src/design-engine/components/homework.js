"use strict";

const { BaseComponent } = require("./baseComponent");
const { getHeaderBodyZones, splitColumns } = require("../layout/safeArea");
const { fitText } = require("../typography/textFit");
const { cleanHex } = require("../utils/color");

/**
 * HOMEWORK Component
 * Teacher instructions for follow-up homework, reading practice, and preparation.
 */
const { HomeworkContentSchema, normalizeHomeworkContent } = require("../schema/componentContentSchemas");

class HomeworkComponent extends BaseComponent {
  constructor() {
    super({
      id: "HOMEWORK",
      name: "Bài tập về nhà & Dặn dò",
      description: "Dặn dò học sinh ôn tập bài cũ, hoàn thành bài tập và chuẩn bị bài mới.",
      supportedPurposes: ["homework", "summary", "general"],
      supportedGrades: ["all"],
      variants: ["task_cards", "checklist"],
      contentSchema: HomeworkContentSchema,
      defaultContent: {
        tasks: [
          { title: "Ôn lại bài học", desc: "Đọc lại nội dung bài học trong sách giáo khoa." },
          { title: "Làm bài tập", desc: "Hoàn thành các bài tập trong vở bài tập." }
        ]
      },
      normalizeContent: normalizeHomeworkContent
    });
  }

  renderLayout(props, context) {
    const { theme } = context;
    const { header, body } = getHeaderBodyZones(0.75, 0.2);

    const titleText = props.title || "Dặn dò về nhà";
    const rawTasks = Array.isArray(props.content && props.content.tasks)
      ? props.content.tasks
      : (Array.isArray(props.content && props.content.items)
          ? props.content.items
          : [
              { title: "1. Đọc lại bài", desc: "Luyện đọc lại bài 19 trong SGK 3 lần cho người thân nghe." },
              { title: "2. Viết vở bài tập", desc: "Viết 2 dòng chữ n và 2 dòng từ nơ vào vở tập viết." },
              { title: "3. Chuẩn bị bài mới", desc: "Tìm trước 3 đồ vật có âm nh trong gia đình." }
            ]);

    const tasks = rawTasks.slice(0, 3);
    while (tasks.length < 3) {
      tasks.push({ title: `Nhiệm vụ ${tasks.length + 1}`, desc: "Ôn tập kiến thức đã học." });
    }

    const columns = splitColumns(body, 3, 0.3);
    const elements = [];

    // Header
    elements.push({
      id: "hw-title",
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
      content: `📝 ${titleText}`
    });

    const icons = ["📖", "✍️", "🔍"];

    for (let i = 0; i < 3; i++) {
      const col = columns[i];
      const task = tasks[i];
      const tTitle = task.title || `Nhiệm vụ ${i + 1}`;
      const tDesc = task.desc || task.text || (typeof task === "string" ? task : "");

      // Card Background
      elements.push({
        id: `hw-card-${i}-bg`,
        type: "shape",
        shapeType: "roundRect",
        box: col,
        style: {
          fillColor: cleanHex(theme.colors.surface),
          strokeColor: cleanHex(theme.colors.primary),
          strokeWidth: 1.5,
          radius: theme.radius.medium || 0.16
        },
        animation: { effect: "fade", trigger: "onClick" }
      });

      // Card Header
      elements.push({
        id: `hw-card-title-${i}`,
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
          fontColor: cleanHex(theme.colors.primary),
          align: "center",
          valign: "middle"
        },
        content: `${icons[i]} ${tTitle}`
      });

      // Card Content
      const textY = Number((col.y + 0.85).toFixed(3));
      const textH = Number((col.y + col.height - textY - 0.15).toFixed(3));
      const fitRes = fitText({ text: tDesc, maxWidth: col.width - 0.3, maxHeight: textH, profileRole: "body", grade: context.grade || 1 });

      elements.push({
        id: `hw-card-desc-${i}`,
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
        content: tDesc
      });
    }

    return {
      elements: this.postProcessElements(elements),
      animationPlan: [
        { targetId: "hw-card-0-bg", effect: "fade" },
        { targetId: "hw-card-1-bg", effect: "fade" },
        { targetId: "hw-card-2-bg", effect: "fade" }
      ]
    };
  }
}

module.exports = {
  HomeworkComponent
};
