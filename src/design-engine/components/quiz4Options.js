"use strict";

const { BaseComponent } = require("./baseComponent");
const { getHeaderBodyZones } = require("../layout/safeArea");
const { createFlexNode } = require("../layout/yogaAdapter");
const { fitText } = require("../typography/textFit");
const { cleanHex } = require("../utils/color");

/**
 * QUIZ_4_OPTIONS Component
 * Pedagogical multiple-choice interactive slide:
 * - Prominent Question Card on top
 * - 2x2 Grid or Vertical List of Option Cards (A, B, C, D) below
 * - Supports QUIZ_REVEAL animation
 */
const { Quiz4OptionsContentSchema, normalizeQuiz4OptionsContent } = require("../schema/componentContentSchemas");

class Quiz4OptionsComponent extends BaseComponent {
  constructor() {
    super({
      id: "QUIZ_4_OPTIONS",
      name: "Câu hỏi trắc nghiệm (4 đáp án)",
      description: "Thẻ câu hỏi nổi bật phía trên, 4 đáp án A-B-C-D xếp lưới 2x2 bên dưới.",
      supportedPurposes: ["quiz", "practice", "general"],
      supportedGrades: ["all"],
      variants: ["card_answers", "large_choices", "game_show", "grid_2x2", "vertical_list"],
      contentSchema: Quiz4OptionsContentSchema,
      defaultContent: {
        question: "Em hãy quan sát và chọn đáp án đúng nhất:",
        answers: [
          { id: "A", text: "Đáp án A", correct: true },
          { id: "B", text: "Đáp án B", correct: false },
          { id: "C", text: "Đáp án C", correct: false },
          { id: "D", text: "Đáp án D", correct: false }
        ]
      },
      normalizeContent: normalizeQuiz4OptionsContent
    });
  }

  renderLayout(props, context) {
    const { theme } = context;
    const { header, body } = getHeaderBodyZones(0.7, 0.15);

    const titleText = props.title || "Câu hỏi tương tác";
    const norm = normalizeQuiz4OptionsContent(props.content || this.defaultContent);

    const questionText = norm.question || this.defaultContent.question;
    const answers = Array.isArray(norm.answers) && norm.answers.length === 4 ? norm.answers : this.defaultContent.answers;
    const options = answers.map(a => a.text);
    const correctIndex = answers.findIndex(a => a.correct);
    const variant = props.variant || "grid_2x2";

    const elements = [];

    // Header: Quiz Title
    elements.push({
      id: "quiz-header",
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
      content: `❓ ${titleText}`
    });

    // Question Box (occupies top 35% of body)
    const qHeight = Number((body.height * 0.35).toFixed(3));
    const qBox = {
      x: body.x,
      y: body.y,
      width: body.width,
      height: qHeight
    };

    elements.push({
      id: "quiz-q-bg",
      type: "shape",
      shapeType: "roundRect",
      box: qBox,
      style: {
        fillColor: cleanHex(theme.colors.surfaceElevated),
        strokeColor: cleanHex(theme.colors.primary),
        strokeWidth: 2,
        radius: theme.radius.medium || 0.16
      }
    });

    const qFit = fitText({
      text: questionText,
      maxWidth: qBox.width - 0.6,
      maxHeight: qBox.height - 0.3,
      profileRole: "body",
      grade: context.grade || 1,
      bold: true
    });

    elements.push({
      id: "quiz-q-text",
      type: "text",
      box: {
        x: Number((qBox.x + 0.3).toFixed(3)),
        y: Number((qBox.y + 0.15).toFixed(3)),
        width: Number((qBox.width - 0.6).toFixed(3)),
        height: Number((qBox.height - 0.3).toFixed(3))
      },
      style: {
        fontFace: theme.typography.headingFont,
        fontSize: qFit.fontSize,
        bold: true,
        fontColor: cleanHex(theme.colors.primary),
        align: "left",
        valign: "middle"
      },
      content: questionText
    });

    const labels = ["A", "B", "C", "D"];
    const optBoxes = [];
    const isVerticalList = variant === "vertical_list";
    let activeContainer = null;

    if (isVerticalList) {
      const vGap = 0.12;
      const listH = Number((body.y + body.height - (body.y + qHeight + 0.18)).toFixed(3));
      const listY = Number((body.y + qHeight + 0.18).toFixed(3));
      const itemH = Number(((listH - 3 * vGap) / 4).toFixed(3));

      const vContainer = createFlexNode({
        flexDirection: "column",
        gap: vGap,
        width: body.width,
        height: listH
      });

      const optNodes = [0, 1, 2, 3].map(() => {
        const node = createFlexNode({ width: body.width, height: itemH });
        vContainer.appendChild(node);
        return node;
      });

      vContainer.calculateLayout(body.width, listH, body.x, listY);
      activeContainer = vContainer;
      optBoxes.push(...optNodes.map(n => n.computedLayout));
    } else {
      // 2x2 Grid via FlexNode
      const gridGap = 0.25;
      const gridY = Number((body.y + qHeight + 0.2).toFixed(3));
      const gridH = Number((body.y + body.height - gridY).toFixed(3));
      const colW = Number(((body.width - gridGap) / 2).toFixed(3));
      const rowH = Number(((gridH - gridGap) / 2).toFixed(3));

      const gridContainer = createFlexNode({
        flexDirection: "column",
        gap: gridGap,
        width: body.width,
        height: gridH
      });

      const row1 = createFlexNode({ flexDirection: "row", gap: gridGap, width: body.width, height: rowH });
      const row2 = createFlexNode({ flexDirection: "row", gap: gridGap, width: body.width, height: rowH });

      const n0 = createFlexNode({ width: colW, height: rowH });
      const n1 = createFlexNode({ width: colW, height: rowH });
      const n2 = createFlexNode({ width: colW, height: rowH });
      const n3 = createFlexNode({ width: colW, height: rowH });

      row1.appendChild(n0);
      row1.appendChild(n1);
      row2.appendChild(n2);
      row2.appendChild(n3);

      gridContainer.appendChild(row1);
      gridContainer.appendChild(row2);
      gridContainer.calculateLayout(body.width, gridH, body.x, gridY);
      activeContainer = gridContainer;

      optBoxes.push(n0.computedLayout, n1.computedLayout, n2.computedLayout, n3.computedLayout);
    }

    for (let i = 0; i < 4; i++) {
      const optBox = optBoxes[i];
      const isCorrect = i === correctIndex;
      const optText = String(options[i] || `Lựa chọn ${labels[i]}`);

      // Option Card Background
      elements.push({
        id: `quiz-opt-${i}-bg`,
        type: "shape",
        shapeType: "roundRect",
        box: optBox,
        style: {
          fillColor: cleanHex(theme.colors.surface),
          strokeColor: isCorrect ? cleanHex(theme.colors.success) : cleanHex(theme.colors.surfaceElevated),
          strokeWidth: isCorrect ? 2 : 1.5,
          radius: theme.radius.small || 0.1
        },
        animation: { effect: "fade", trigger: "onClick" }
      });

      // Option Letter Badge (A, B, C, D)
      const badgeW = 0.55;
      elements.push({
        id: `quiz-opt-${i}-badge`,
        type: "text",
        box: {
          x: Number((optBox.x + 0.15).toFixed(3)),
          y: Number((optBox.y + 0.1).toFixed(3)),
          width: badgeW,
          height: Number((optBox.height - 0.2).toFixed(3))
        },
        style: {
          fontFace: theme.typography.headingFont,
          fontSize: 22,
          bold: true,
          fontColor: cleanHex(theme.colors.primary),
          align: "center",
          valign: "middle"
        },
        content: `${labels[i]}.`,
        animation: { effect: "fade", trigger: "withPrev" }
      });

      // Option Content Text
      elements.push({
        id: `quiz-opt-${i}-text`,
        type: "text",
        box: {
          x: Number((optBox.x + badgeW + 0.2).toFixed(3)),
          y: Number((optBox.y + 0.1).toFixed(3)),
          width: Number((optBox.width - badgeW - 0.35).toFixed(3)),
          height: Number((optBox.height - 0.2).toFixed(3))
        },
        style: {
          fontFace: theme.typography.bodyFont,
          fontSize: 20,
          bold: false,
          fontColor: cleanHex(theme.colors.textPrimary),
          align: "left",
          valign: "middle"
        },
        content: optText,
        animation: { effect: "fade", trigger: "withPrev" }
      });
    }

    return {
      elements: this.postProcessElements(elements),
      animationPlan: [
        { targetId: "quiz-opt-0-bg", effect: "fade" },
        { targetId: "quiz-opt-1-bg", effect: "fade" },
        { targetId: "quiz-opt-2-bg", effect: "fade" },
        { targetId: "quiz-opt-3-bg", effect: "fade" }
      ],
      layoutProvider: activeContainer ? activeContainer.layoutProvider : "legacy"
    };
  }
}

module.exports = {
  Quiz4OptionsComponent
};
