"use strict";

const { BaseComponent } = require("./baseComponent");
const { getHeaderBodyZones } = require("../layout/safeArea");
const { cleanHex } = require("../utils/color");
const { createFlexNode } = require("../layout/yogaAdapter");

const { HeroImageContentSchema, normalizeHeroImageContent } = require("../schema/componentContentSchemas");

class HeroImageComponent extends BaseComponent {
  constructor() {
    super({
      id: "HERO_IMAGE",
      name: "Hình ảnh trọng tâm / Trực quan lớn",
      description: "Dành cho slide quan sát tranh SGK, thí nghiệm, sơ đồ địa lý hoặc hình minh họa lớn.",
      supportedPurposes: ["warmup", "introduce_concept", "experiment", "reading"],
      supportedGrades: ["all"],
      variants: ["contained", "full_bleed", "image_left", "image_right", "centered_object", "floating_card"],
      contentSchema: HeroImageContentSchema,
      defaultContent: {
        headline: "",
        caption: ""
      },
      normalizeContent: normalizeHeroImageContent
    });
  }

  renderLayout(props, context) {
    const { theme } = context;
    const { header, body } = getHeaderBodyZones(0.8, 0.2);

    const flexContainer = createFlexNode({
      flexDirection: "column",
      alignItems: "center",
      width: body.width,
      height: body.height
    });
    flexContainer.calculateLayout(body.width, body.height, body.x, body.y);

    const titleText = props.title || "Hình ảnh bài học";
    const visual = (props.visuals && props.visuals[0]) || {};
    const captionText = props.content && (props.content.caption || props.content.description || visual.altText) || "";
    const variant = props.variant || "contained";

    const elements = [];

    // 1. Variant: image_left or image_right
    if (variant === "image_left" || variant === "image_right") {
      const isLeft = variant === "image_left";
      const colGap = 0.4;
      const imgFlexWidth = Number(((body.width - colGap) * 0.55).toFixed(3));
      const textFlexWidth = Number(((body.width - colGap) * 0.45).toFixed(3));

      const rowContainer = createFlexNode({
        flexDirection: isLeft ? "row" : "row-reverse",
        gap: colGap,
        width: body.width,
        height: body.height
      });
      const imgFlexNode = createFlexNode({
        width: imgFlexWidth,
        height: body.height
      });
      const textFlexNode = createFlexNode({
        width: textFlexWidth,
        height: body.height
      });

      if (isLeft) {
        rowContainer.appendChild(imgFlexNode);
        rowContainer.appendChild(textFlexNode);
      } else {
        rowContainer.appendChild(textFlexNode);
        rowContainer.appendChild(imgFlexNode);
      }

      rowContainer.calculateLayout(body.width, body.height, body.x, body.y);
      const imgBox = imgFlexNode.computedLayout;
      const textBox = textFlexNode.computedLayout;

      // Title & caption side
      elements.push({
        id: "hero-img-title",
        stableId: "!!hero-title",
        type: "text",
        box: { x: textBox.x, y: textBox.y + 0.2, width: textBox.width, height: 1.0 },
        style: {
          fontFace: theme.typography.headingFont,
          fontSize: 30,
          bold: true,
          fontColor: cleanHex(theme.colors.textPrimary),
          align: "left",
          valign: "top"
        },
        content: titleText
      });

      if (captionText) {
        elements.push({
          id: "hero-img-caption",
          type: "text",
          box: { x: textBox.x, y: textBox.y + 1.3, width: textBox.width, height: Number((textBox.height - 1.4).toFixed(3)) },
          style: {
            fontFace: theme.typography.bodyFont,
            fontSize: 22,
            bold: false,
            fontColor: cleanHex(theme.colors.textSecondary),
            align: "left",
            valign: "top"
          },
          content: captionText
        });
      }

      if (visual.path || visual.imageUrl) {
        elements.push({
          id: "hero-img-element",
          type: "image",
          box: imgBox,
          imagePath: visual.path,
          imageUrl: visual.imageUrl,
          animation: { effect: "fade", trigger: "onClick" }
        });
      } else {
        elements.push({
          id: "hero-img-placeholder",
          type: "shape",
          shapeType: "roundRect",
          box: imgBox,
          style: {
            fillColor: cleanHex(theme.colors.surfaceElevated),
            strokeColor: cleanHex(theme.colors.primary),
            strokeWidth: 2,
            radius: theme.radius.medium || 0.16
          }
        });
        elements.push({
          id: "hero-img-label",
          type: "text",
          box: imgBox,
          style: {
            fontFace: theme.typography.headingFont,
            fontSize: 24,
            bold: true,
            fontColor: cleanHex(theme.colors.primary),
            align: "center",
            valign: "middle"
          },
          content: `🖼️ [${visual.altText || visual.subject || "Hình ảnh minh họa"}]`
        });
      }

      return {
        elements: this.postProcessElements(elements),
        animationPlan: [{ targetId: "hero-img-element", effect: "fade" }],
        layoutProvider: rowContainer.layoutProvider
      };
    }

    // 2. Variant: full_bleed (edge-to-edge 10.0 x 5.625)
    if (variant === "full_bleed") {
      const fullBox = { x: 0, y: 0, width: 10.0, height: 5.625 };
      if (visual.path || visual.imageUrl) {
        elements.push({
          id: "hero-img-element",
          type: "image",
          box: fullBox,
          imagePath: visual.path,
          imageUrl: visual.imageUrl,
          animation: { effect: "fade", trigger: "onClick" }
        });
      } else {
        elements.push({
          id: "hero-img-placeholder",
          type: "shape",
          shapeType: "rect",
          box: fullBox,
          style: {
            fillColor: cleanHex(theme.colors.surfaceElevated || "1E293B"),
            strokeWidth: 0
          }
        });
      }

      // Overlay container scrim for readability
      const scrimBox = { x: 0.6, y: 3.2, width: 8.8, height: 2.0 };
      elements.push({
        id: "hero-scrim",
        type: "shape",
        shapeType: "roundRect",
        box: scrimBox,
        style: {
          fillColor: "000000",
          fillOpacity: 0.7,
          strokeWidth: 0,
          radius: 0.16
        }
      });

      elements.push({
        id: "hero-img-title",
        stableId: "!!hero-title",
        type: "text",
        box: { x: 0.9, y: 3.35, width: 8.2, height: 0.7 },
        style: {
          fontFace: theme.typography.headingFont,
          fontSize: 30,
          bold: true,
          fontColor: "FFFFFF",
          align: "left",
          valign: "middle"
        },
        content: titleText
      });

      if (captionText) {
        elements.push({
          id: "hero-img-caption",
          type: "text",
          box: { x: 0.9, y: 4.15, width: 8.2, height: 0.8 },
          style: {
            fontFace: theme.typography.bodyFont,
            fontSize: 20,
            bold: false,
            fontColor: "E2E8F0",
            align: "left",
            valign: "top"
          },
          content: captionText
        });
      }

      return {
        elements: this.postProcessElements(elements),
        animationPlan: [{ targetId: "hero-img-element", effect: "fade" }],
        layoutProvider: "legacy"
      };
    }

    // 3. Variant: floating_card (elevated centered card container)
    if (variant === "floating_card") {
      const cardBox = { x: 0.8, y: 0.4, width: 8.4, height: 4.825 };
      elements.push({
        id: "hero-floating-card-bg",
        type: "shape",
        shapeType: "roundRect",
        box: cardBox,
        style: {
          fillColor: cleanHex(theme.colors.surfaceElevated || theme.colors.surface),
          strokeColor: cleanHex(theme.colors.primary),
          strokeWidth: 2,
          radius: 0.2
        }
      });

      // Title inside floating card
      elements.push({
        id: "hero-img-title",
        stableId: "!!hero-title",
        type: "text",
        box: { x: 1.1, y: 0.6, width: 7.8, height: 0.65 },
        style: {
          fontFace: theme.typography.headingFont,
          fontSize: 28,
          bold: true,
          fontColor: cleanHex(theme.colors.textPrimary),
          align: "center",
          valign: "middle"
        },
        content: titleText
      });

      const imgH = captionText ? 2.6 : 3.2;
      const imgBox = { x: 1.2, y: 1.35, width: 7.6, height: imgH };
      if (visual.path || visual.imageUrl) {
        elements.push({
          id: "hero-img-element",
          type: "image",
          box: imgBox,
          imagePath: visual.path,
          imageUrl: visual.imageUrl,
          animation: { effect: "fade", trigger: "onClick" }
        });
      } else {
        elements.push({
          id: "hero-img-placeholder",
          type: "shape",
          shapeType: "roundRect",
          box: imgBox,
          style: {
            fillColor: cleanHex(theme.colors.surface),
            strokeColor: cleanHex(theme.colors.secondary),
            strokeWidth: 1.5,
            radius: 0.16
          }
        });
        elements.push({
          id: "hero-img-label",
          type: "text",
          box: imgBox,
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

      if (captionText) {
        elements.push({
          id: "hero-img-caption",
          type: "text",
          box: { x: 1.1, y: Number((1.35 + imgH + 0.15).toFixed(3)), width: 7.8, height: 0.65 },
          style: {
            fontFace: theme.typography.bodyFont,
            fontSize: 18,
            bold: false,
            fontColor: cleanHex(theme.colors.textSecondary),
            align: "center",
            valign: "middle"
          },
          content: captionText
        });
      }

      return {
        elements: this.postProcessElements(elements),
        animationPlan: [{ targetId: "hero-img-element", effect: "fade" }],
        layoutProvider: "legacy"
      };
    }

    // 4. Default & Centered / Contained
    // Title
    elements.push({
      id: "hero-img-title",
      stableId: "!!hero-title",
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

    const isCentered = variant === "centered_object";
    const isContained = variant === "contained" || variant === "default" || !variant;
    let colContainer = null;
    let computedImgBox = null;
    let computedCapBox = null;

    if (isContained) {
      colContainer = createFlexNode({
        width: body.width,
        height: body.height,
        flexDirection: "column",
        gap: 0.15
      });
      const imgNode = createFlexNode({
        width: body.width,
        height: captionText ? Number((body.height - 0.7).toFixed(3)) : body.height
      });
      colContainer.appendChild(imgNode);
      let capNode = null;
      if (captionText) {
        capNode = createFlexNode({
          width: body.width,
          height: 0.55
        });
        colContainer.appendChild(capNode);
      }
      colContainer.calculateLayout(body.width, body.height, body.x, body.y);
      computedImgBox = imgNode.computedLayout;
      if (capNode) computedCapBox = capNode.computedLayout;
    }

    const imgWidth = isCentered ? 6.2 : body.width;
    const imgX = isCentered ? Number((body.x + (body.width - 6.2) / 2).toFixed(3)) : body.x;
    const imgHeight = captionText ? Number((body.height - 0.7).toFixed(3)) : body.height;
    const imgBox = computedImgBox || {
      x: imgX,
      y: body.y,
      width: imgWidth,
      height: imgHeight
    };

    if (visual.path || visual.imageUrl) {
      elements.push({
        id: "hero-img-element",
        type: "image",
        box: imgBox,
        imagePath: visual.path,
        imageUrl: visual.imageUrl,
        animation: { effect: "fade", trigger: "onClick" }
      });
    } else {
      // Placeholder illustration card
      elements.push({
        id: "hero-img-placeholder",
        type: "shape",
        shapeType: "roundRect",
        box: imgBox,
        style: {
          fillColor: cleanHex(theme.colors.surfaceElevated),
          strokeColor: cleanHex(theme.colors.primary),
          strokeWidth: 2,
          radius: theme.radius.medium || 0.16
        }
      });

      elements.push({
        id: "hero-img-label",
        type: "text",
        box: imgBox,
        style: {
          fontFace: theme.typography.headingFont,
          fontSize: 24,
          bold: true,
          fontColor: cleanHex(theme.colors.primary),
          align: "center",
          valign: "middle"
        },
        content: `🖼️ [${visual.altText || visual.subject || "Hình ảnh minh họa bài học"}]`
      });
    }

    // Caption Card below image
    if (captionText) {
      const capBox = computedCapBox || {
        x: body.x,
        y: Number((body.y + imgHeight + 0.15).toFixed(3)),
        width: body.width,
        height: Math.max(0.4, Number((body.y + body.height - (body.y + imgHeight + 0.15)).toFixed(3)))
      };
      elements.push({
        id: "hero-img-caption",
        type: "text",
        box: capBox,
        style: {
          fontFace: theme.typography.bodyFont,
          fontSize: 20,
          bold: false,
          fontColor: cleanHex(theme.colors.textSecondary),
          align: "center",
          valign: "middle"
        },
        content: captionText,
        animation: { effect: "fade", trigger: "withPrev" }
      });
    }

    return {
      elements: this.postProcessElements(elements),
      animationPlan: [
        { targetId: "hero-img-element", effect: "fade" }
      ],
      layoutProvider: (isContained && colContainer) ? colContainer.layoutProvider : "legacy"
    };
  }
}

module.exports = {
  HeroImageComponent
};
