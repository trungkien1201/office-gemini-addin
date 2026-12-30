"use strict";

const docx = require("docx");
const {
  Document,
  Paragraph,
  TextRun,
  Table,
  TableRow,
  TableCell,
  WidthType,
  AlignmentType,
  BorderStyle,
  TabStopType,
  LeaderType,
  LineRuleType,
  Tab
} = docx;

// Các thông số kích thước A4 chuẩn Nghị định 30/2020/NĐ-CP (đơn vị DXA / twips, 1mm ≈ 56.7 DXA)
const A4_PAGE_WIDTH = 11906;  // 210mm
const A4_PAGE_HEIGHT = 16838; // 297mm
const MARGIN_TOP = 1134;      // 20mm
const MARGIN_BOTTOM = 1134;   // 20mm
const MARGIN_LEFT = 1701;     // 30mm
const MARGIN_RIGHT = 1134;    // 20mm

// Chiều rộng vùng in khả dụng: 11906 - 1701 - 1134 = 9071 DXA (~9070 DXA)
const PRINTABLE_WIDTH = 9070;
const FIRST_LINE_INDENT = 720; // 1.27cm (0.5 inch)
const DEFAULT_FONT = "Times New Roman";
const DEFAULT_FONT_SIZE_HALF_PTS = 26; // 13pt = 26 half-points (14pt = 28)
const DEFAULT_LINE_SPACING = 288;      // 1.2x line spacing (240 = 1.0x)
const DEFAULT_PARA_AFTER = 120;        // 6pt space after

// Định nghĩa viền ẩn (borders: none)
const NO_BORDER_DEF = Object.freeze({ style: BorderStyle.NONE, size: 0, color: "auto" });
const TABLE_NO_BORDERS = Object.freeze({
  top: NO_BORDER_DEF,
  bottom: NO_BORDER_DEF,
  left: NO_BORDER_DEF,
  right: NO_BORDER_DEF,
  insideHorizontal: NO_BORDER_DEF,
  insideVertical: NO_BORDER_DEF
});
const CELL_NO_BORDERS = Object.freeze({
  top: NO_BORDER_DEF,
  bottom: NO_BORDER_DEF,
  left: NO_BORDER_DEF,
  right: NO_BORDER_DEF
});

const ZERO_INDENT = Object.freeze({ firstLine: 0, left: 0, right: 0 });

function resolveBaseFontSize(options) {
  if (options && typeof options.fontSize === "number" && options.fontSize > 0) {
    // Nếu truyền pt (10..20) thì nhân 2 sang half-points; nếu đã truyền half-points (>= 22) giữ nguyên
    return options.fontSize <= 20 ? Math.round(options.fontSize * 2) : Math.round(options.fontSize);
  }
  if (options && typeof options.fontSizePt === "number" && options.fontSizePt > 0) {
    return Math.round(options.fontSizePt * 2);
  }
  return DEFAULT_FONT_SIZE_HALF_PTS;
}

function resolveFontName(options) {
  return (options && typeof options.fontName === "string" && options.fontName.trim())
    ? options.fontName.trim()
    : DEFAULT_FONT;
}

/**
 * Đảm bảo quy tắc chống lệch tâm:
 * Mọi đoạn căn giữa (CENTER) hoặc căn phải (RIGHT) bắt buộc gán cứng indent: { firstLine: 0, left: 0, right: 0 }.
 */
function buildSafeIndent(alignment, requestedIndent) {
  if (alignment === AlignmentType.CENTER || alignment === AlignmentType.RIGHT) {
    return { firstLine: 0, left: 0, right: 0 };
  }
  if (requestedIndent && typeof requestedIndent === "object") {
    return {
      firstLine: typeof requestedIndent.firstLine === "number" ? requestedIndent.firstLine : 0,
      left: typeof requestedIndent.left === "number" ? requestedIndent.left : 0,
      right: typeof requestedIndent.right === "number" ? requestedIndent.right : 0
    };
  }
  return { firstLine: 0, left: 0, right: 0 };
}

/**
 * Xử lý chuỗi văn bản chứa ký hiệu inline bold/italic (**bold**, *italic*)
 */
function parseInlineRuns(text, baseStyle) {
  if (!text) return [];
  const base = Object.assign({ font: DEFAULT_FONT, size: DEFAULT_FONT_SIZE_HALF_PTS, color: "000000" }, baseStyle || {});
  const runs = [];
  const regex = /(\*\*\*[^*]+\*\*\*|\*\*[^*]+\*\*|\*[^*]+\*)/g;
  let lastIndex = 0;
  let match;

  while ((match = regex.exec(text)) !== null) {
    if (match.index > lastIndex) {
      runs.push(new TextRun(Object.assign({}, base, { text: text.substring(lastIndex, match.index) })));
    }
    const token = match[0];
    if (token.startsWith("***") && token.endsWith("***")) {
      runs.push(new TextRun(Object.assign({}, base, { text: token.slice(3, -3), bold: true, italics: true })));
    } else if (token.startsWith("**") && token.endsWith("**")) {
      runs.push(new TextRun(Object.assign({}, base, { text: token.slice(2, -2), bold: true })));
    } else if (token.startsWith("*") && token.endsWith("*")) {
      runs.push(new TextRun(Object.assign({}, base, { text: token.slice(1, -1), italics: true })));
    }
    lastIndex = regex.lastIndex;
  }

  if (lastIndex < text.length) {
    runs.push(new TextRun(Object.assign({}, base, { text: text.substring(lastIndex) })));
  }

  if (runs.length === 0) {
    runs.push(new TextRun(Object.assign({}, base, { text: "" })));
  }
  return runs;
}

/**
 * Render khối Quốc hiệu, Tiêu ngữ và Cơ quan ban hành (header_table)
 * BẮT BUỘC dựng bằng Bảng 2 cột không viền (borders: none), tuyệt đối không dùng dấu cách/Tab.
 */
function renderHeaderTable(block, options) {
  const fontSize = resolveBaseFontSize(options);
  const fontName = resolveFontName(options);
  const colLeftWidth = 3800;
  const colRightWidth = PRINTABLE_WIDTH - colLeftWidth; // 5270 DXA

  const leftAgency = block.agency || block.organization || block.leftLines || block.leftContent || "";
  const leftNumber = block.documentNumber || block.number || "";
  const rightQuocHieu = block.quocHieu || block.nationalMottoTop || "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM";
  const rightTieuNgu = block.tieuNgu || block.nationalMottoBottom || "Độc lập - Tự do - Hạnh phúc";
  const separatorText = typeof block.separator === "string" ? block.separator : "──────────────";

  const leftParagraphs = [];
  if (Array.isArray(leftAgency)) {
    leftAgency.forEach((line, idx) => {
      const cleaned = String(line || "").trim();
      if (!cleaned) return;
      leftParagraphs.push(new Paragraph({
        alignment: AlignmentType.CENTER,
        indent: ZERO_INDENT,
        spacing: { before: 0, after: 40 },
        children: [new TextRun({ text: cleaned, bold: idx > 0, font: fontName, size: fontSize - 2, color: "000000" })]
      }));
    });
  } else if (typeof leftAgency === "string" && leftAgency.trim()) {
    const parts = leftAgency.split(/\r?\n/).map(s => s.trim()).filter(Boolean);
    parts.forEach((line, idx) => {
      leftParagraphs.push(new Paragraph({
        alignment: AlignmentType.CENTER,
        indent: ZERO_INDENT,
        spacing: { before: 0, after: 40 },
        children: [new TextRun({ text: line, bold: parts.length === 1 || idx > 0, font: fontName, size: fontSize - 2, color: "000000" })]
      }));
    });
  }

  if (leftNumber && String(leftNumber).trim()) {
    leftParagraphs.push(new Paragraph({
      alignment: AlignmentType.CENTER,
      indent: ZERO_INDENT,
      spacing: { before: 60, after: 40 },
      children: [new TextRun({ text: String(leftNumber).trim(), font: fontName, size: fontSize - 2, color: "000000" })]
    }));
  }

  const rightParagraphs = [
    new Paragraph({
      alignment: AlignmentType.CENTER,
      indent: ZERO_INDENT,
      spacing: { before: 0, after: 40 },
      children: [new TextRun({ text: String(rightQuocHieu).trim(), bold: true, font: fontName, size: fontSize - 2, color: "000000" })]
    }),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      indent: ZERO_INDENT,
      spacing: { before: 0, after: 20 },
      children: [new TextRun({ text: String(rightTieuNgu).trim(), bold: true, font: fontName, size: fontSize, color: "000000" })]
    })
  ];

  if (separatorText) {
    rightParagraphs.push(new Paragraph({
      alignment: AlignmentType.CENTER,
      indent: ZERO_INDENT,
      spacing: { before: 0, after: 100 },
      children: [new TextRun({ text: separatorText, font: fontName, size: Math.max(16, fontSize - 6), color: "000000" })]
    }));
  }

  // Nếu không có tên cơ quan bên trái (ví dụ: Đơn cá nhân) và không ép chế độ 2 cột riêng biệt:
  // Vẫn dùng bảng 2 cột ẩn viền nhưng gộp 2 cột (columnSpan: 2) để Quốc hiệu & Tiêu ngữ căn giữa chính xác theo khổ A4
  const hasLeftContent = leftParagraphs.length > 0;
  if (!hasLeftContent && block.forceTwoColumns !== true) {
    return new Table({
      width: { size: PRINTABLE_WIDTH, type: WidthType.DXA },
      columnWidths: [colLeftWidth, colRightWidth],
      borders: TABLE_NO_BORDERS,
      rows: [
        new TableRow({
          cantSplit: true,
          children: [
            new TableCell({
              columnSpan: 2,
              width: { size: PRINTABLE_WIDTH, type: WidthType.DXA },
              borders: CELL_NO_BORDERS,
              children: rightParagraphs
            })
          ]
        })
      ]
    });
  }

  if (!hasLeftContent) {
    leftParagraphs.push(new Paragraph({ alignment: AlignmentType.CENTER, indent: ZERO_INDENT, children: [new TextRun("")] }));
  }

  return new Table({
    width: { size: PRINTABLE_WIDTH, type: WidthType.DXA },
    columnWidths: [colLeftWidth, colRightWidth],
    borders: TABLE_NO_BORDERS,
    rows: [
      new TableRow({
        cantSplit: true,
        children: [
          new TableCell({
            width: { size: colLeftWidth, type: WidthType.DXA },
            borders: CELL_NO_BORDERS,
            children: leftParagraphs
          }),
          new TableCell({
            width: { size: colRightWidth, type: WidthType.DXA },
            borders: CELL_NO_BORDERS,
            children: rightParagraphs
          })
        ]
      })
    ]
  });
}

/**
 * Render khối địa danh ngày tháng (date_line)
 * Căn phải, in nghiêng, ép cứng indent = 0
 */
function renderDateLine(block, options) {
  const fontSize = resolveBaseFontSize(options);
  const fontName = resolveFontName(options);
  const text = String(block.text || block.content || "").trim();
  return new Paragraph({
    alignment: AlignmentType.RIGHT,
    indent: buildSafeIndent(AlignmentType.RIGHT),
    spacing: { before: 120, after: 140 },
    children: [new TextRun({ text: text, italics: true, font: fontName, size: fontSize, color: "000000" })]
  });
}

/**
 * Render tiêu đề chính văn bản (title)
 * Căn giữa, in đậm, cỡ 14-15pt, ép cứng indent = 0
 */
function renderTitle(block, options) {
  const baseSize = resolveBaseFontSize(options);
  const fontSize = Math.max(28, baseSize + 2); // tối thiểu 14pt (28 half-points)
  const fontName = resolveFontName(options);
  const text = String(block.text || block.content || "").trim();
  return new Paragraph({
    alignment: AlignmentType.CENTER,
    indent: buildSafeIndent(AlignmentType.CENTER),
    spacing: { before: 180, after: block.subtitle ? 60 : 140 },
    children: [new TextRun({ text: text, bold: true, font: fontName, size: fontSize, color: "000000" })]
  });
}

/**
 * Render trích yếu nội dung (subtitle)
 * Căn giữa, in nghiêng (hoặc đậm nghiêng), ép cứng indent = 0
 */
function renderSubtitle(block, options) {
  const fontSize = resolveBaseFontSize(options);
  const fontName = resolveFontName(options);
  const text = String(block.text || block.content || "").trim();
  return new Paragraph({
    alignment: AlignmentType.CENTER,
    indent: buildSafeIndent(AlignmentType.CENTER),
    spacing: { before: 20, after: 160 },
    children: [new TextRun({ text: text, italics: block.italics !== false, bold: block.bold === true, font: fontName, size: fontSize, color: "000000" })]
  });
}

/**
 * Render danh sách nơi gửi / Kính gửi (recipient_list)
 * Dùng bảng 2 cột không viền để "Kính gửi:" và các gạch đầu dòng thẳng hàng tuyệt đối
 */
function renderRecipientList(block, options) {
  const fontSize = resolveBaseFontSize(options);
  const fontName = resolveFontName(options);
  const header = typeof block.header === "string" ? block.header.trim() : (typeof block.label === "string" ? block.label.trim() : "Kính gửi:");
  const rawItems = Array.isArray(block.items)
    ? block.items
    : (block.text ? String(block.text).split(/\r?\n/) : []);
  const items = rawItems
    .map(item => String(item || "").trim())
    .filter(Boolean);

  if (items.length === 0) {
    return [new Paragraph({
      alignment: AlignmentType.LEFT,
      indent: ZERO_INDENT,
      spacing: { before: 80, after: 80 },
      children: [new TextRun({ text: header, bold: true, font: fontName, size: fontSize, color: "000000" })]
    })];
  }

  // Nếu chỉ có 1 nơi nhận và header là Kính gửi: có thể trình bày gọn trong bảng 2 cột không viền
  const labelColWidth = 1750;
  const listColWidth = PRINTABLE_WIDTH - labelColWidth; // 7320 DXA

  const itemParagraphs = items.map((item) => {
    const hasDash = /^[-–—•\*\+]\s*/.test(item);
    const displayText = items.length > 1
      ? (hasDash ? item : ("– " + item))
      : item;
    return new Paragraph({
      alignment: AlignmentType.LEFT,
      indent: ZERO_INDENT,
      spacing: { before: 30, after: 40, line: DEFAULT_LINE_SPACING, lineRule: LineRuleType.AUTO },
      children: parseInlineRuns(displayText, { font: fontName, size: fontSize, bold: block.boldItems === true })
    });
  });

  return [
    new Table({
      width: { size: PRINTABLE_WIDTH, type: WidthType.DXA },
      columnWidths: [labelColWidth, listColWidth],
      borders: TABLE_NO_BORDERS,
      rows: [
        new TableRow({
          cantSplit: true,
          children: [
            new TableCell({
              width: { size: labelColWidth, type: WidthType.DXA },
              borders: CELL_NO_BORDERS,
              children: [
                new Paragraph({
                  alignment: AlignmentType.RIGHT,
                  indent: ZERO_INDENT,
                  spacing: { before: 30, after: 40 },
                  children: [new TextRun({ text: header ? (header + " ") : "", bold: true, font: fontName, size: fontSize, color: "000000" })]
                })
              ]
            }),
            new TableCell({
              width: { size: listColWidth, type: WidthType.DXA },
              borders: CELL_NO_BORDERS,
              children: itemParagraphs
            })
          ]
        })
      ]
    })
  ];
}

/**
 * Tách chuỗi form_field thô thành danh sách trường nếu chứa nhiều điểm điền chấm trên cùng một dòng
 * Ví dụ: "Tôi là: ........... Sinh ngày: ..........." -> [{ label: "Tôi là:", value: "" }, { label: "Sinh ngày:", value: "" }]
 */
function parseMultiFieldText(rawText) {
  if (!rawText || typeof rawText !== "string") return null;
  const normalized = rawText.replace(/\u2026+/g, "...").trim();
  const dotRuns = normalized.match(/(?:\.{3,}|_{3,}|\t+)/g);
  if (!dotRuns || dotRuns.length < 2) return null;

  const segments = normalized.split(/(?:\.{3,}|_{3,}|\t+)/);
  const fields = [];
  for (let i = 0; i < segments.length; i++) {
    const seg = segments[i].trim();
    if (!seg) continue;
    // Bỏ qua dấu '/' đơn lẻ trong mẫu ngày tháng như ...../...../........
    if (/^[\/\-\.,;]+$/.test(seg)) return null;
    fields.push({ label: seg, value: "" });
  }
  return fields.length >= 2 ? fields : null;
}

/**
 * Render trường điền thông tin (form_field)
 * Quy tắc bắt buộc:
 * - TUYỆT ĐỐI KHÔNG dùng chuỗi dấu chấm cứng '.....'
 * - Sử dụng TabStops với LeaderType.DOT kéo sát lề phải (~9070 DXA) và chèn <w:tab/>
 * - Dòng nhiều trường (ví dụ: Sinh ngày: ... Giới tính: ...): dùng bảng ẩn viền chia cột đều, mỗi ô có TabStop DOT riêng
 */
function renderFormField(block, options) {
  const fontSize = resolveBaseFontSize(options);
  const fontName = resolveFontName(options);
  const elements = [];

  let fields = Array.isArray(block.fields) && block.fields.length > 0 ? block.fields : null;
  const rawText = String(block.label || block.text || block.content || "").trim();

  if (!fields && rawText) {
    const parsedMulti = parseMultiFieldText(rawText);
    if (parsedMulti) {
      fields = parsedMulti;
    }
  }

  // Trường hợp 1: Dòng có nhiều trường con (multi-field row) -> Bảng ẩn viền + TabStop DOT trong từng ô
  if (fields && fields.length > 1) {
    const numCols = fields.length;
    const colWidth = Math.floor(PRINTABLE_WIDTH / numCols);
    const colWidths = [];
    const cells = fields.map((fld, idx) => {
      const fLabelRaw = typeof fld === "string" ? fld : (fld.label || fld.name || fld.text || "");
      const fLabel = String(fLabelRaw).replace(/(?:\.{3,}|_{3,}|…+)/g, "").trim();
      const fValue = (typeof fld === "object" && fld !== null && fld.value !== undefined && fld.value !== null)
        ? String(fld.value).replace(/(?:\.{3,}|_{3,}|…+)/g, "").trim()
        : "";
      const actualWidth = (idx === numCols - 1) ? (PRINTABLE_WIDTH - colWidth * (numCols - 1)) : colWidth;
      colWidths.push(actualWidth);
      const tabTargetPos = Math.max(1000, actualWidth - 120);

      const children = [];
      if (fLabel) {
        const displayLabel = (fLabel.endsWith(":") ? fLabel : (fLabel + ":")) + " ";
        children.push(new TextRun({
          text: displayLabel,
          font: fontName,
          size: fontSize,
          bold: block.boldLabels === true || (typeof fld === "object" && fld.bold === true),
          color: "000000"
        }));
      }

      const needsDots = !fValue || (typeof fld === "object" && fld.hasDots === true);
      if (fValue) {
        children.push(new TextRun({ text: fValue, font: fontName, size: fontSize, color: "000000" }));
      }
      if (needsDots) {
        children.push(new Tab());
      }

      return new TableCell({
        width: { size: actualWidth, type: WidthType.DXA },
        borders: CELL_NO_BORDERS,
        children: [
          new Paragraph({
            alignment: AlignmentType.LEFT,
            indent: ZERO_INDENT,
            spacing: { before: 40, after: 40, line: DEFAULT_LINE_SPACING, lineRule: LineRuleType.AUTO },
            tabStops: needsDots ? [
              { type: TabStopType.RIGHT, position: tabTargetPos, leader: LeaderType.DOT }
            ] : [],
            children: children
          })
        ]
      });
    });

    elements.push(new Table({
      width: { size: PRINTABLE_WIDTH, type: WidthType.DXA },
      columnWidths: colWidths,
      borders: TABLE_NO_BORDERS,
      rows: [new TableRow({ cantSplit: true, children: cells })]
    }));
  } else {
    // Trường hợp 2: Dòng đơn thông thường với 1 nhãn kéo dấu chấm TabStop DOT sát lề phải 9070 DXA
    const singleObj = (fields && fields.length === 1 && typeof fields[0] === "object") ? fields[0] : null;
    const sourceLabel = singleObj ? (singleObj.label || singleObj.text || "") : rawText;
    const labelClean = String(sourceLabel).replace(/(?:\.{3,}|_{3,}|…+)/g, "").trim();
    const rawValue = singleObj && singleObj.value !== undefined ? singleObj.value : block.value;
    const value = rawValue !== undefined && rawValue !== null
      ? String(rawValue).replace(/(?:\.{3,}|_{3,}|…+)/g, "").trim()
      : "";

    const children = [];
    if (labelClean) {
      const displayLabel = (labelClean.endsWith(":") ? labelClean : (labelClean + ":")) + " ";
      children.push(new TextRun({
        text: displayLabel,
        bold: block.bold === true || block.boldLabel === true,
        italics: block.italics === true,
        font: fontName,
        size: fontSize,
        color: "000000"
      }));
    }

    const needsDotsSingle = !value || block.hasDots === true || (singleObj && singleObj.hasDots === true);
    if (value) {
      children.push(new TextRun({ text: value, font: fontName, size: fontSize, color: "000000" }));
    }
    if (needsDotsSingle) {
      children.push(new Tab());
    }

    elements.push(new Paragraph({
      alignment: AlignmentType.LEFT,
      indent: ZERO_INDENT,
      spacing: { before: 50, after: 50, line: DEFAULT_LINE_SPACING, lineRule: LineRuleType.AUTO },
      tabStops: needsDotsSingle ? [
        { type: TabStopType.RIGHT, position: PRINTABLE_WIDTH, leader: LeaderType.DOT }
      ] : [],
      children: children
    }));
  }

  // Hỗ trợ thêm các dòng chấm trắng nối tiếp (extraLines / blankLines) nếu biểu mẫu yêu cầu
  const extraLines = Number(block.extraLines || block.blankLines || 0);
  if (Number.isInteger(extraLines) && extraLines > 0) {
    const count = Math.min(extraLines, 15);
    for (let k = 0; k < count; k++) {
      elements.push(new Paragraph({
        alignment: AlignmentType.LEFT,
        indent: ZERO_INDENT,
        spacing: { before: 40, after: 40, line: DEFAULT_LINE_SPACING, lineRule: LineRuleType.AUTO },
        tabStops: [
          { type: TabStopType.RIGHT, position: PRINTABLE_WIDTH, leader: LeaderType.DOT }
        ],
        children: [new Tab()]
      }));
    }
  }

  return elements;
}

/**
 * Render đoạn nội dung thường (body_paragraph)
 * Chuẩn: Căn đều 2 bên (JUSTIFIED), thụt đầu dòng 1.27cm (720 DXA), giãn dòng 1.2x
 * Tự động chống giãn chữ nếu đoạn kết thúc bằng chuỗi chấm dài hoặc chứa yêu cầu căn giữa/phải.
 */
function renderBodyParagraph(block, options) {
  const fontSize = resolveBaseFontSize(options);
  const fontName = resolveFontName(options);
  const lineSpacing = (options && options.lineSpacing) || DEFAULT_LINE_SPACING;
  const text = String(block.text || block.content || "").trim();

  // Nếu đoạn kết thúc bằng chuỗi chấm điền dài (>= 4 chấm), chuyển sang TabStop DOT + căn trái để tránh giãn chữ toạc dòng
  const trailingDotsMatch = text.match(/^(.*?)\s*(?:\.{4,}|_{4,}|…{2,})\s*$/);
  if (trailingDotsMatch && trailingDotsMatch[1] && trailingDotsMatch[1].length < 180) {
    return renderFormField({
      type: "form_field",
      label: trailingDotsMatch[1].trim(),
      bold: block.bold === true,
      italics: block.italics === true
    }, options);
  }

  const reqAlign = String(block.alignment || block.align || "").toLowerCase();
  const isCanCu = /^Căn\s+cứ\b/i.test(text);
  const isBullet = /^[-–—•\*\+]\s+/.test(text);
  const hasInlineLongDots = /(?:\.{5,}|_{5,})/.test(text);

  let alignment = AlignmentType.JUSTIFIED;
  if (reqAlign === "center" || reqAlign === "centered") alignment = AlignmentType.CENTER;
  else if (reqAlign === "right") alignment = AlignmentType.RIGHT;
  else if (reqAlign === "left" || isBullet || hasInlineLongDots) alignment = AlignmentType.LEFT;

  let requestedFirstLine = FIRST_LINE_INDENT;
  if (block.indent === false || block.firstLine === 0 || isBullet) {
    requestedFirstLine = 0;
  } else if (typeof block.firstLine === "number") {
    requestedFirstLine = block.firstLine;
  }

  const safeIndent = buildSafeIndent(alignment, { firstLine: requestedFirstLine, left: 0, right: 0 });
  const runs = parseInlineRuns(text, {
    font: fontName,
    size: fontSize,
    bold: block.bold === true,
    italics: block.italics === true || isCanCu
  });

  return [
    new Paragraph({
      alignment: alignment,
      indent: safeIndent,
      spacing: { before: 40, after: DEFAULT_PARA_AFTER, line: lineSpacing, lineRule: LineRuleType.AUTO },
      children: runs
    })
  ];
}

/**
 * Render khối chữ ký cuối văn bản (signature_table)
 * BẮT BUỘC dựng bằng Bảng 2 cột ẩn viền: Trái là Nơi nhận (hoặc trống); Phải là Chức vụ, khoảng ký & Họ tên
 */
function renderSignatureTable(block, options) {
  const fontSize = resolveBaseFontSize(options);
  const fontName = resolveFontName(options);
  const colLeftWidth = 4200;
  const colRightWidth = PRINTABLE_WIDTH - colLeftWidth; // 4870 DXA

  // Cột Trái: Nơi nhận (hoặc người ký bên trái nếu có)
  const leftParagraphs = [];
  const noiNhanItems = Array.isArray(block.noiNhan)
    ? block.noiNhan
    : (Array.isArray(block.recipients)
      ? block.recipients
      : (block.noiNhanText ? String(block.noiNhanText).split(/\r?\n/) : []));
  const cleanedNoiNhan = noiNhanItems.map(s => String(s || "").trim()).filter(Boolean);

  if (cleanedNoiNhan.length > 0 || block.noiNhanHeader) {
    const noiNhanHeader = block.noiNhanHeader || "Nơi nhận:";
    leftParagraphs.push(new Paragraph({
      alignment: AlignmentType.LEFT,
      indent: ZERO_INDENT,
      spacing: { before: 0, after: 40 },
      children: [new TextRun({ text: noiNhanHeader, bold: true, italics: true, font: fontName, size: fontSize - 2, color: "000000" })]
    }));

    cleanedNoiNhan.forEach(item => {
      leftParagraphs.push(new Paragraph({
        alignment: AlignmentType.LEFT,
        indent: { firstLine: 0, left: 140, right: 0 },
        spacing: { before: 20, after: 20 },
        children: [new TextRun({ text: /^[-–—]/.test(item) ? item : ("- " + item), font: fontName, size: Math.max(20, fontSize - 4), color: "000000" })]
      }));
    });
  } else if (block.leftTitle) {
    leftParagraphs.push(new Paragraph({
      alignment: AlignmentType.CENTER,
      indent: ZERO_INDENT,
      spacing: { before: 0, after: 40 },
      children: [new TextRun({ text: String(block.leftTitle).trim(), bold: true, font: fontName, size: fontSize, color: "000000" })]
    }));
    if (block.leftNote) {
      leftParagraphs.push(new Paragraph({
        alignment: AlignmentType.CENTER,
        indent: ZERO_INDENT,
        spacing: { before: 0, after: 120 },
        children: [new TextRun({ text: String(block.leftNote).trim(), italics: true, font: fontName, size: fontSize - 2, color: "000000" })]
      }));
    }
    if (block.leftName) {
      leftParagraphs.push(new Paragraph({
        alignment: AlignmentType.CENTER,
        indent: ZERO_INDENT,
        spacing: { before: 720, after: 40 },
        children: [new TextRun({ text: String(block.leftName).trim(), bold: true, font: fontName, size: fontSize, color: "000000" })]
      }));
    }
  } else {
    leftParagraphs.push(new Paragraph({ alignment: AlignmentType.LEFT, indent: ZERO_INDENT, children: [new TextRun("")] }));
  }

  // Cột Phải: Chức vụ & Người ký (căn giữa trong ô, indent = 0)
  const rightParagraphs = [];
  const signerTitle = block.signerTitle || block.rightTitle || block.title || block.role || "Người làm đơn";
  const signerNote = block.signerNote !== undefined ? block.signerNote : (block.rightNote !== undefined ? block.rightNote : "(Ký, ghi rõ họ tên)");
  const signerName = block.signerName || block.rightName || block.fullName || block.name || "";

  rightParagraphs.push(new Paragraph({
    alignment: AlignmentType.CENTER,
    indent: ZERO_INDENT,
    spacing: { before: 0, after: 40 },
    children: [new TextRun({ text: String(signerTitle).trim(), bold: true, font: fontName, size: fontSize, color: "000000" })]
  }));

  if (signerNote && String(signerNote).trim()) {
    rightParagraphs.push(new Paragraph({
      alignment: AlignmentType.CENTER,
      indent: ZERO_INDENT,
      spacing: { before: 0, after: 120 },
      children: [new TextRun({ text: String(signerNote).trim(), italics: true, font: fontName, size: fontSize - 2, color: "000000" })]
    }));
  }

  // Khoảng trống ký tay (khoảng 3-4 dòng)
  rightParagraphs.push(new Paragraph({
    alignment: AlignmentType.CENTER,
    indent: ZERO_INDENT,
    spacing: { before: 720, after: 0 },
    children: [new TextRun("")]
  }));

  if (signerName && String(signerName).trim()) {
    rightParagraphs.push(new Paragraph({
      alignment: AlignmentType.CENTER,
      indent: ZERO_INDENT,
      spacing: { before: 80, after: 40 },
      children: [new TextRun({ text: String(signerName).trim(), bold: true, font: fontName, size: fontSize, color: "000000" })]
    }));
  }

  return new Table({
    width: { size: PRINTABLE_WIDTH, type: WidthType.DXA },
    columnWidths: [colLeftWidth, colRightWidth],
    borders: TABLE_NO_BORDERS,
    rows: [
      new TableRow({
        cantSplit: true,
        children: [
          new TableCell({
            width: { size: colLeftWidth, type: WidthType.DXA },
            borders: CELL_NO_BORDERS,
            children: leftParagraphs
          }),
          new TableCell({
            width: { size: colRightWidth, type: WidthType.DXA },
            borders: CELL_NO_BORDERS,
            children: rightParagraphs
          })
        ]
      })
    ]
  });
}

/**
 * Điều phối xây dựng tài liệu OpenXML hoàn chỉnh từ mảng semantic blocks
 */
function buildDocxDocument(blocks, options) {
  const fontSize = resolveBaseFontSize(options);
  const fontName = resolveFontName(options);
  const docChildren = [];
  const safeBlocks = Array.isArray(blocks) ? blocks : [];

  for (let i = 0; i < safeBlocks.length; i++) {
    const block = safeBlocks[i];
    if (!block || typeof block !== "object") continue;

    const type = String(block.type || "").toLowerCase().replace(/[-_\s]/g, "");

    switch (type) {
      case "headertable":
      case "header":
      case "quochieu":
        docChildren.push(renderHeaderTable(block, options));
        break;

      case "dateline":
      case "date":
      case "diadanh":
        docChildren.push(renderDateLine(block, options));
        break;

      case "title":
      case "documenttitle":
        docChildren.push(renderTitle(block, options));
        break;

      case "subtitle":
      case "trichyeu":
        docChildren.push(renderSubtitle(block, options));
        break;

      case "recipientlist":
      case "kinhgui":
        docChildren.push(...renderRecipientList(block, options));
        break;

      case "formfield":
      case "field":
      case "fillline":
        docChildren.push(...renderFormField(block, options));
        break;

      case "bodyparagraph":
      case "paragraph":
      case "body":
      case "text":
      case "legalbasis":
        docChildren.push(...renderBodyParagraph(block, options));
        break;

      case "signaturetable":
      case "signature":
      case "chuky":
        // Thêm khoảng trống nhẹ phía trên khối chữ ký để tách biệt với thân văn bản
        docChildren.push(new Paragraph({ spacing: { before: 120, after: 40 }, children: [new TextRun("")] }));
        docChildren.push(renderSignatureTable(block, options));
        break;

      default:
        if (block.text || block.content) {
          docChildren.push(...renderBodyParagraph(block, options));
        }
        break;
    }
  }

  if (docChildren.length === 0) {
    docChildren.push(new Paragraph({ children: [new TextRun({ text: "", font: fontName, size: fontSize })] }));
  }

  return new Document({
    styles: {
      default: {
        document: {
          run: {
            font: fontName,
            size: fontSize,
            color: "000000"
          },
          paragraph: {
            spacing: {
              line: DEFAULT_LINE_SPACING,
              lineRule: LineRuleType.AUTO,
              after: DEFAULT_PARA_AFTER
            }
          }
        }
      }
    },
    sections: [
      {
        properties: {
          page: {
            size: { width: A4_PAGE_WIDTH, height: A4_PAGE_HEIGHT },
            margin: {
              top: MARGIN_TOP,
              bottom: MARGIN_BOTTOM,
              left: MARGIN_LEFT,
              right: MARGIN_RIGHT
            }
          }
        },
        children: docChildren
      }
    ]
  });
}

/**
 * Xuất ra Buffer file .docx chuẩn OpenXML
 */
async function renderVietnameseAdministrativeDocx(blocks, options) {
  const doc = buildDocxDocument(blocks, options);
  return await docx.Packer.toBuffer(doc);
}

/**
 * Xuất ra chuỗi Base64 file .docx chuẩn OpenXML để chèn trực tiếp qua Office.js
 */
async function renderDocxBase64(blocks, options) {
  const buffer = await renderVietnameseAdministrativeDocx(blocks, options);
  return buffer.toString("base64");
}

/**
 * Trình phân tích dự phòng: Chuyển đổi văn bản hành chính thô thành mảng semantic blocks
 */
function parseTextToSemanticBlocks(text) {
  if (!text || typeof text !== "string") return [];
  const lines = text.split(/\r?\n/).map(l => l.trim()).filter(Boolean);
  const blocks = [];
  let i = 0;

  // 1. Dò Quốc hiệu & Tiêu ngữ ở đầu trang
  let quocHieuIdx = -1;
  let tieuNguIdx = -1;
  for (let j = 0; j < Math.min(10, lines.length); j++) {
    if (/CỘNG\s+HÒA\s+XÃ\s+HỘI\s+CHỦ\s+NGHĨA\s+VIỆT\s+NAM/i.test(lines[j])) quocHieuIdx = j;
    if (/Độc\s+lập\s+[–\-—]\s*Tự\s+do\s+[–\-—]\s*Hạnh\s+phúc/i.test(lines[j])) tieuNguIdx = j;
  }

  if (quocHieuIdx !== -1 && tieuNguIdx !== -1) {
    const leftLines = [];
    for (let k = 0; k < quocHieuIdx; k++) {
      if (!/^[\-\–\—\s]*o\s*0\s*o[\-\–\—\s]*$/i.test(lines[k])) leftLines.push(lines[k]);
    }
    blocks.push({
      type: "header_table",
      agency: leftLines.length > 0 ? leftLines : "",
      quocHieu: lines[quocHieuIdx],
      tieuNgu: lines[tieuNguIdx]
    });
    i = Math.max(quocHieuIdx, tieuNguIdx) + 1;
    if (i < lines.length && /^[\-\–\—\s_]*o\s*0\s*o[\-\–\—\s_]*$|^[\-\–\—─_]{4,}$/i.test(lines[i])) i++;
  }

  // 2. Duyệt các dòng còn lại
  while (i < lines.length) {
    const line = lines[i];

    // Địa danh, ngày tháng năm
    if (/(?:ngày\s+\d+|ngày\s+\.{2,})\s+tháng\s+(?:\d+|\.{2,})\s+năm\s+(?:\d+|\.{2,})/i.test(line) && line.length < 90) {
      blocks.push({ type: "date_line", text: line });
      i++;
      continue;
    }

    // Tiêu đề đơn/văn bản
    if (/^(ĐƠN\s+[A-ZÀ-Ỹ\s]+|TỜ\s+TRÌNH|QUYẾT\s+ĐỊNH|BÁO\s+CÁO|BIÊN\s+BẢN|GIẤY\s+[A-ZÀ-Ỹ\s]+|THÔNG\s+BÁO|BẢN\s+CAM\s+KẾT)\b/i.test(line) && line.length < 100) {
      blocks.push({ type: "title", text: line });
      i++;
      if (i < lines.length && /^\([^\)]+\)$/.test(lines[i])) {
        blocks.push({ type: "subtitle", text: lines[i] });
        i++;
      }
      continue;
    }

    // Kính gửi
    if (/^Kính\s+gửi\s*:?/i.test(line)) {
      const items = [];
      const headerPart = line.replace(/^Kính\s+gửi\s*:?\s*/i, "").trim();
      if (headerPart) items.push(headerPart);
      i++;
      while (i < lines.length && /^[-–—•\*\+]\s*/.test(lines[i])) {
        items.push(lines[i]);
        i++;
      }
      blocks.push({ type: "recipient_list", header: "Kính gửi:", items: items });
      continue;
    }

    // Khối chữ ký ở cuối văn bản
    if (/^(Người\s+làm\s+đơn|Người\s+khiếu\s+nại|Người\s+viết\s+đơn|Thủ\s+trưởng\s+đơn\s+vị|Giám\s+đốc|Hiệu\s+trưởng|Chủ\s+tịch)\b/i.test(line) && line.length < 70) {
      const sTitle = line;
      let sNote = "(Ký, ghi rõ họ tên)";
      let sName = "";
      i++;
      if (i < lines.length && /^\(Ký/i.test(lines[i])) {
        sNote = lines[i];
        i++;
      }
      while (i < lines.length) {
        if (!/^[\.\s_\-–—]+$/.test(lines[i])) {
          sName = lines[i];
        }
        i++;
      }
      blocks.push({
        type: "signature_table",
        signerTitle: sTitle,
        signerNote: sNote,
        signerName: sName
      });
      break;
    }

    // Dòng chấm điền thông tin (form_field)
    const isPureDotsLine = /^[\.\s_…]+$/.test(line);
    if (isPureDotsLine && blocks.length > 0 && blocks[blocks.length - 1].type === "form_field") {
      blocks[blocks.length - 1].extraLines = (blocks[blocks.length - 1].extraLines || 0) + 1;
      i++;
      continue;
    }

    const hasDotFill = /(?:\.{4,}|_{4,}|…{2,})/.test(line);
    const isFieldStart = /^(Tôi\s+là|Họ\s+và\s+tên|Sinh\s+ngày|CMND|CCCD|Địa\s+chỉ|Số\s+điện\s+thoại|Nơi\s+cấp|Ngày\s+cấp|Hiện\s+cư\s+trú)\b/i.test(line);

    if (isFieldStart || (hasDotFill && line.length < 180)) {
      const multiFields = parseMultiFieldText(line);
      if (multiFields) {
        blocks.push({ type: "form_field", fields: multiFields });
      } else {
        const cleanLabel = line.replace(/(?:\.{3,}|_{3,}|…+)/g, "").trim();
        blocks.push({ type: "form_field", label: cleanLabel });
      }
      i++;
      continue;
    }

    blocks.push({ type: "body_paragraph", text: line });
    i++;
  }

  return blocks;
}

module.exports = {
  A4_PAGE_WIDTH,
  A4_PAGE_HEIGHT,
  MARGIN_TOP,
  MARGIN_BOTTOM,
  MARGIN_LEFT,
  MARGIN_RIGHT,
  PRINTABLE_WIDTH,
  FIRST_LINE_INDENT,
  DEFAULT_FONT,
  DEFAULT_FONT_SIZE_HALF_PTS,
  buildDocxDocument,
  renderVietnameseAdministrativeDocx,
  renderDocxBase64,
  parseTextToSemanticBlocks
};
