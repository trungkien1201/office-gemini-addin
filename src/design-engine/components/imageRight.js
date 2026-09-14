"use strict";

const { BaseComponent } = require("./baseComponent");
const { getHeaderBodyZones } = require("../layout/safeArea");
const { createFlexNode } = require("../layout/yogaAdapter");
const { fitText } = require("../typography/textFit");
const { cleanHex } = require("../utils/color");

const { ImageSplitContentSchema, normalizeImageSplitContent } = require("../schema/componentContentSchemas");

class ImageRightComponent extends BaseComponent {
  constructor() {
    super({
      id: "IMAGE_RIGHT",
      name: "Nội dung trái - Hình ảnh phải",
      description: "Văn bản bài giảng bên trái, hình ảnh minh họa bên phải.",
      supportedPurposes: ["introduce_concept", "practice", "general"],
      supportedGrades: ["all"],
      variants: ["equal_split", "content_wide"],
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

    const titleText = props.title || "Bài học";
    const visual = (props.visuals && props.visuals[0]) || {};
    const variant = props.variant || "equal_split";
    const colGap = 0.35;
    const isContentWide = variant === "content_wide";
    const leftWidth = Number(((body.width - colGap) * (isContentWide ? 0.6 : 0.5)).toFixed(3));
    const rightWidth = Number(((body.width - colGap) * (isContentWide ? 0.4 : 0.5)).toFixed(3));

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
      id: "img-right-title",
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

    // Left Column: Content Card
    elements.push({
      id: "img-right-content-card",
      type: "shape",
      shapeType: "roundRect",
      box: leftCol,
      style: {
        fillColor: cleanHex(theme.colors.surface),
        strokeColor: cleanHex(theme.colors.primary),
        strokeWidth: 1.5,
        radius: theme.radius.medium || 0.16
      }
    });

    const contentText = props.content && (props.content.text || props.content.rawText || props.content.description)
      ? String(props.content.text || props.content.rawText || props.content.description)
      : (Array.isArray(props.content && props.content.items)
          ? props.content.items.map(i => `• ${i.text || i}`).join("\n\n")
          : "Nội dung bài học.");

    const textFitResult = fitText({
      text: contentText,
      maxWidth: leftCol.width - 0.4,
      maxHeight: leftCol.height - 0.4,
      profileRole: "body",
      grade: context.grade || 1
    });

    elements.push({
      id: "img-right-body-text",
      type: "text",
      box: {
        x: Number((leftCol.x + 0.2).toFixed(3)),
        y: Number((leftCol.y + 0.2).toFixed(3)),
        width: Number((leftCol.width - 0.4).toFixed(3)),
        height: Number((leftCol.height - 0.4).toFixed(3))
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
      animation: { effect: "fade", trigger: "onClick" }
    });

    // Right Column: Visual container
    if (visual.path || visual.imageUrl) {
      elements.push({
        id: "img-right-visual",
        type: "image",
        box: rightCol,
        imagePath: visual.path,
        imageUrl: visual.imageUrl,
        animation: { effect: "zoom", trigger: "onClick" }
      });
    } else {
      elements.push({
        id: "img-right-card",
        type: "shape",
        shapeType: "roundRect",
        box: rightCol,
        style: {
          fillColor: cleanHex(theme.colors.surfaceElevated),
          strokeColor: cleanHex(theme.colors.secondary),
          strokeWidth: 1.5,
          radius: theme.radius.medium || 0.16
        }
      });
      elements.push({
        id: "img-right-label",
        type: "text",
        box: rightCol,
        style: {
          fontFace: theme.typography.headingFont,
          fontSize: 22,
          bold: true,
          fontColor: cleanHex(theme.colors.secondary),
          align: "center",
          valign: "middle"
        },
        content: `🖼️ [${visual.altText || visual.subject || "Hình minh họa"}]`
      });
    }

    return {
      elements: this.postProcessElements(elements),
      animationPlan: [
        { targetId: "img-right-body-text", effect: "fade" },
        { targetId: "img-right-visual", effect: "zoom" }
      ],
      layoutProvider: rowContainer.layoutProvider
    };
  }
}

module.exports = {
  ImageRightComponent
};
