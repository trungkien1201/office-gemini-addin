"use strict";

const { BaseComponent } = require("./baseComponent");
const { getHeaderBodyZones } = require("../layout/safeArea");
const { cleanHex } = require("../utils/color");

/**
 * IMAGE_GRID Component
 * 2x2 Grid of visual cards with image container and label.
 * Essential for primary school picture recognition (e.g. na, nơ, ca nô, nhà lá).
 */
const { ImageGridContentSchema, normalizeImageGridContent } = require("../schema/componentContentSchemas");

class ImageGridComponent extends BaseComponent {
  constructor() {
    super({
      id: "IMAGE_GRID",
      name: "Lưới 4 hình ảnh minh họa (2x2)",
      description: "Lưới 2x2 gồm 4 khung hình ảnh và thẻ từ vựng minh họa bên dưới mỗi hình.",
      supportedPurposes: ["practice", "vocabulary", "introduce_concept", "general"],
      supportedGrades: ["all"],
      variants: ["grid_2x2", "gallery_3"],
      contentSchema: ImageGridContentSchema,
      defaultContent: {
        items: [
          { label: "Hình 1", desc: "Mô tả 1" },
          { label: "Hình 2", desc: "Mô tả 2" }
        ]
      },
      normalizeContent: normalizeImageGridContent
    });
  }

  renderLayout(props, context) {
    const { theme } = context;
    const { header, body } = getHeaderBodyZones(0.7, 0.15);

    const titleText = props.title || "Hình ảnh và từ ngữ bài học";
    const rawItems = Array.isArray(props.content && props.content.items)
      ? props.content.items
      : [
          { label: "Quả na", imageText: "Quả na" },
          { label: "Cái nơ", imageText: "Cái nơ" },
          { label: "Ca nô", imageText: "Ca nô" },
          { label: "Nhà lá", imageText: "Nhà lá" }
        ];

    const items = rawItems.slice(0, 4);
    while (items.length < 4) {
      items.push({ label: `Mục ${items.length + 1}`, imageText: `Mục ${items.length + 1}` });
    }

    const gridGap = 0.25;
    const colW = Number(((body.width - gridGap) / 2).toFixed(3));
    const rowH = Number(((body.height - gridGap) / 2).toFixed(3));

    const elements = [];

    // Header
    elements.push({
      id: "ig-title",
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
      content: `🖼️ ${titleText}`
    });

    for (let i = 0; i < 4; i++) {
      const colIdx = i % 2;
      const rowIdx = Math.floor(i / 2);

      const cellX = Number((body.x + colIdx * (colW + gridGap)).toFixed(3));
      const cellY = Number((body.y + rowIdx * (rowH + gridGap)).toFixed(3));
      const cellBox = { x: cellX, y: cellY, width: colW, height: rowH };

      const item = items[i];
      const visual = (props.visuals && props.visuals[i]) || {};
      const label = item.label || item.word || item.text || `Hình ${i + 1}`;

      // Card Background
      elements.push({
        id: `ig-card-${i}-bg`,
        type: "shape",
        shapeType: "roundRect",
        box: cellBox,
        style: {
          fillColor: cleanHex(theme.colors.surface),
          strokeColor: cleanHex(theme.colors.primary),
          strokeWidth: 1.5,
          radius: theme.radius.medium || 0.16
        },
        animation: { effect: "fade", trigger: "onClick" }
      });

      // Visual Zone (top 70% of cell)
      const imgH = Number((rowH * 0.65).toFixed(3));
      const imgBox = {
        x: Number((cellX + 0.1).toFixed(3)),
        y: Number((cellY + 0.1).toFixed(3)),
        width: Number((colW - 0.2).toFixed(3)),
        height: imgH
      };

      if (visual.path || visual.imageUrl) {
        elements.push({
          id: `ig-img-${i}`,
          type: "image",
          box: imgBox,
          imagePath: visual.path,
          imageUrl: visual.imageUrl
        });
      } else {
        elements.push({
          id: `ig-img-placeholder-${i}`,
          type: "shape",
          shapeType: "roundRect",
          box: imgBox,
          style: {
            fillColor: cleanHex(theme.colors.surfaceElevated),
            strokeColor: cleanHex(theme.colors.surfaceElevated),
            strokeWidth: 1
          }
        });
        elements.push({
          id: `ig-img-label-${i}`,
          type: "text",
          box: imgBox,
          style: {
            fontFace: theme.typography.headingFont,
            fontSize: 20,
            bold: true,
            fontColor: cleanHex(theme.colors.primary),
            align: "center",
            valign: "middle"
          },
          content: `🖼️ [${item.imageText || label}]`
        });
      }

      // Label Banner (bottom 30% of cell)
      const labelY = Number((cellY + imgH + 0.15).toFixed(3));
      const labelH = Number((cellY + rowH - labelY - 0.05).toFixed(3));
      elements.push({
        id: `ig-text-${i}`,
        type: "text",
        box: {
          x: cellX,
          y: labelY,
          width: colW,
          height: labelH
        },
        style: {
          fontFace: theme.typography.keywordFont,
          fontSize: 24,
          bold: true,
          fontColor: cleanHex(theme.colors.textPrimary),
          align: "center",
          valign: "middle"
        },
        content: label
      });
    }

    return {
      elements: this.postProcessElements(elements),
      animationPlan: [
        { targetId: "ig-card-0-bg", effect: "fade" },
        { targetId: "ig-card-1-bg", effect: "fade" },
        { targetId: "ig-card-2-bg", effect: "fade" },
        { targetId: "ig-card-3-bg", effect: "fade" }
      ]
    };
  }
}

module.exports = {
  ImageGridComponent
};
