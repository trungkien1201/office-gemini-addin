"use strict";

const { BaseComponent } = require("./baseComponent");
const { getHeaderBodyZones } = require("../layout/safeArea");
const { createFlexNode } = require("../layout/yogaAdapter");
const { fitText } = require("../typography/textFit");
const { cleanHex } = require("../utils/color");

const { ImageSplitContentSchema, normalizeImageSplitContent } = require("../schema/componentContentSchemas");

class ImageLeftComponent extends BaseComponent {
  constructor() {
    super({
      id: "IMAGE_LEFT",
      name: "Hình ảnh trái - Nội dung phải",
      description: "Hình ảnh trực quan bên trái, văn bản bài giảng hoặc các điểm trọng tâm bên phải.",
      supportedPurposes: ["introduce_concept", "warmup", "reading", "experiment", "general"],
      supportedGrades: ["all"],
      variants: ["equal_split", "image_wide"],
      contentSchema: ImageSplitContentSchema,
      defaultContent: {
        text: "",
        bulletPoints: []
      },
      normalizeContent: normalizeImageSplitContent
    });
  }

  renderLayout(props, context) {
    const { theme } = context;
    const { header, body } = getHeaderBodyZones(0.75, 0.2);

    const titleText = props.title || "Khám phá kiến thức";
    const visual = (props.visuals && props.visuals[0]) || {};
    const variant = props.variant || "equal_split";
    const colGap = 0.35;
    const isImageWide = variant === "image_wide";
    const leftWidth = Number(((body.width - colGap) * (isImageWide ? 0.6 : 0.5)).toFixed(3));
    const rightWidth = Number(((body.width - colGap) * (isImageWide ? 0.4 : 0.5)).toFixed(3));

    const rowContainer = createFlexNode({
      flexDirection: "row",
      gap: colGap,
      width: body.width,
      height: body.height
    });

    const leftNode = createFlexNode({ width: leftWidth, height: body.height });
    const rightNode = createFlexNode({ width: rightWidth, height: body.height });

    rowContainer.appendChild(leftNode);
    rowContainer.appendChild(rightNode);
    rowContainer.calculateLayout(body.width, body.height, body.x, body.y);

    const leftCol = leftNode.computedLayout;
    const rightCol = rightNode.computedLayout;

    const elements = [];

    // Title Header
    elements.push({
      id: "img-left-title",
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
      content: titleText
    });

    // Left Column: Visual container / image
    if (visual.path || visual.imageUrl) {
      elements.push({
        id: "img-left-visual",
        type: "image",
        box: leftCol,
        imagePath: visual.path,
        imageUrl: visual.imageUrl,
        animation: { effect: "fade", trigger: "onClick" }
      });
    } else {
      elements.push({
        id: "img-left-card",
        type: "shape",
        shapeType: "roundRect",
        box: leftCol,
        style: {
          fillColor: cleanHex(theme.colors.surfaceElevated),
          strokeColor: cleanHex(theme.colors.primary),
          strokeWidth: 1.5,
          radius: theme.radius.medium || 0.16
        }
      });
      elements.push({
        id: "img-left-label",
        type: "text",
        box: leftCol,
        style: {
          fontFace: theme.typography.headingFont,
          fontSize: 22,
          bold: true,
          fontColor: cleanHex(theme.colors.primary),
          align: "center",
          valign: "middle"
        },
        content: `🖼️ [${visual.altText || visual.subject || "Hình minh họa"}]`
      });
    }

    // Right Column: Content Card
    elements.push({
      id: "img-left-content-card",
      type: "shape",
      shapeType: "roundRect",
      box: rightCol,
      style: {
        fillColor: cleanHex(theme.colors.surface),
        strokeColor: cleanHex(theme.colors.secondary),
        strokeWidth: 1.5,
        radius: theme.radius.medium || 0.16
      }
    });

    // Content text inside right column
    const contentText = props.content && (props.content.text || props.content.rawText || props.content.description)
      ? String(props.content.text || props.content.rawText || props.content.description)
      : (Array.isArray(props.content && props.content.items)
          ? props.content.items.map(i => `• ${i.text || i}`).join("\n\n")
          : "Nội dung bài học.");

    const textFitResult = fitText({
      text: contentText,
      maxWidth: rightCol.width - 0.4,
      maxHeight: rightCol.height - 0.4,
      profileRole: "body",
      grade: context.grade || 1
    });

    elements.push({
      id: "img-left-body-text",
      type: "text",
      box: {
        x: Number((rightCol.x + 0.2).toFixed(3)),
        y: Number((rightCol.y + 0.2).toFixed(3)),
        width: Number((rightCol.width - 0.4).toFixed(3)),
        height: Number((rightCol.height - 0.4).toFixed(3))
      },
      style: {
        fontFace: theme.typography.bodyFont,
        fontSize: textFitResult.fontSize,
        bold: false,
        fontColor: cleanHex(theme.colors.textPrimary),
        align: "left",
        valign: "top"
      },
      content: contentText,
      animation: { effect: "flyIn", trigger: "onClick" }
    });

    return {
      elements: this.postProcessElements(elements),
      animationPlan: [
        { targetId: "img-left-visual", effect: "fade" },
        { targetId: "img-left-body-text", effect: "flyIn" }
      ],
      layoutProvider: rowContainer.layoutProvider
    };
  }
}

module.exports = {
  ImageLeftComponent
};
