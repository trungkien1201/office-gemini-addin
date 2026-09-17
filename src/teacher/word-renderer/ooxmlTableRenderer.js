"use strict";

const { escapeXml } = require("./ooxmlTextWriter");

const SIGNATURE_KEYWORDS = [
  "hiệu trưởng",
  "phó hiệu trưởng",
  "tổ trưởng",
  "tổ chuyên môn",
  "giáo viên soạn",
  "người soạn",
  "người duyệt",
  "ban giám hiệu",
  "ký tên",
  "chữ ký",
  "xác nhận của",
  "duyệt của"
];

/**
 * Checks if a row contains signature or approval text.
 * @param {string} rowXml 
 * @returns {boolean}
 */
function isSignatureRow(rowXml) {
  const norm = rowXml.toLowerCase();
  for (const kw of SIGNATURE_KEYWORDS) {
    if (norm.includes(kw)) {
      return true;
    }
  }
  return false;
}

/**
 * Extracts cell properties (<w:tcPr>...</w:tcPr>) and paragraph style/run properties if any.
 * @param {string} cellXml 
 * @returns {{tcPr: string, pPr: string, rPr: string}}
 */
function extractCellTemplates(cellXml) {
  let tcPr = "";
  const tcPrMatch = cellXml.match(/<w:tcPr(?:\s[^>]*)?>([\s\S]*?)<\/w:tcPr>/i);
  if (tcPrMatch) {
    tcPr = tcPrMatch[0];
  }

  let pPr = "";
  const pPrMatch = cellXml.match(/<w:pPr(?:\s[^>]*)?>([\s\S]*?)<\/w:pPr>/i);
  if (pPrMatch) {
    pPr = pPrMatch[0];
  }

  let rPr = "";
  const rPrMatch = cellXml.match(/<w:rPr(?:\s[^>]*)?>([\s\S]*?)<\/w:rPr>/i);
  if (rPrMatch) {
    rPr = rPrMatch[0];
  }

  return { tcPr, pPr, rPr };
}

/**
 * Creates OOXML paragraphs for a list of text blocks.
 * @param {Array<{text: string, bold?: boolean, italic?: boolean}>} items 
 * @param {string} defaultPPr 
 * @param {string} defaultRPr 
 * @returns {string}
 */
function createParagraphsXml(items, defaultPPr = "", defaultRPr = "") {
  if (!items || items.length === 0) {
    return `<w:p>${defaultPPr}</w:p>`;
  }

  return items.map(item => {
    const text = item.text || "";
    const isBold = item.bold;
    const isItalic = item.italic;

    // Merge run properties
    let rPr = defaultRPr;
    if (isBold && !rPr.includes("<w:b")) {
      rPr = rPr ? rPr.replace("</w:rPr>", "<w:b/></w:rPr>") : "<w:rPr><w:b/></w:rPr>";
    }
    if (isItalic && !rPr.includes("<w:i")) {
      rPr = rPr ? rPr.replace("</w:rPr>", "<w:i/></w:rPr>") : "<w:rPr><w:i/></w:rPr>";
    }

    const lines = text.split(/\r?\n/);
    const runsXml = lines.map((line, idx) => {
      const escaped = escapeXml(line);
      const br = idx > 0 ? "<w:br/>" : "";
      return `${br}<w:t xml:space="preserve">${escaped}</w:t>`;
    }).join("");

    return `<w:p>${defaultPPr}<w:r>${rPr}${runsXml}</w:r></w:p>`;
  }).join("");
}

/**
 * Parses cells in a row XML and associates each cell with its logical column range.
 * @param {string} rowXml 
 * @returns {Array<{rawXml: string, logicalStart: number, logicalEnd: number, gridSpan: number, templates: {tcPr: string, pPr: string, rPr: string}}>}
 */
function parseRowCells(rowXml) {
  const cells = [];
  const tcRegex = /<w:tc(?:\s[^>]*)?>([\s\S]*?)<\/w:tc>/g;
  let match;
  let currentLogicalCol = 0;

  while ((match = tcRegex.exec(rowXml)) !== null) {
    const rawXml = match[0];
    const cellInner = match[1];

    let gridSpan = 1;
    const gsMatch = cellInner.match(/<w:gridSpan\s+[^>]*w:val="(\d+)"/i);
    if (gsMatch) {
      gridSpan = parseInt(gsMatch[1], 10) || 1;
    }

    const logicalStart = currentLogicalCol;
    const logicalEnd = currentLogicalCol + gridSpan - 1;
    currentLogicalCol += gridSpan;

    cells.push({
      rawXml,
      cellInner,
      logicalStart,
      logicalEnd,
      gridSpan,
      templates: extractCellTemplates(cellInner)
    });
  }

  return cells;
}

/**
 * Builds a single activity row (or pair of subheader + body rows) cloned from prototype row.
 * @param {string} prototypeRowXml 
 * @param {object} activity 
 * @param {object} mapping 
 * @param {object} options 
 * @returns {string}
 */
function generateActivityRowXml(prototypeRowXml, activity, mapping, options = {}) {
  const trPrMatch = prototypeRowXml.match(/<w:trPr(?:\s[^>]*)?>([\s\S]*?)<\/w:trPr>/i);
  const trPr = trPrMatch ? trPrMatch[0] : "";

  const cells = parseRowCells(prototypeRowXml);
  if (cells.length === 0) return prototypeRowXml;

  const teacherCol = mapping.teacherColumn !== undefined ? mapping.teacherColumn : 0;
  const studentCol = mapping.studentColumn !== undefined ? mapping.studentColumn : 1;
  const phaseCol = mapping.phaseColumn !== undefined ? mapping.phaseColumn : null;
  const productCol = mapping.expectedProductColumn !== undefined ? mapping.expectedProductColumn : null;

  // Format activity texts
  const actNumber = activity.activityNumber || 1;
  const actTitle = activity.title || `Hoạt động ${actNumber}`;
  const phase = activity.phase ? `[${activity.phase}] ` : "";
  const duration = activity.durationMinutes ? ` (${activity.durationMinutes} phút)` : "";
  const headerText = `${phase}${actTitle}${duration}`.trim();

  // Prepare teacher column content
  const teacherBlocks = [];
  if (phaseCol === null) {
    // If no dedicated phase column, activity header goes to top of teacher column
    teacherBlocks.push({ text: headerText, bold: true });
  }
  if (activity.objectives) {
    teacherBlocks.push({ text: `- Mục tiêu: ${activity.objectives}`, italic: true });
  }
  if (activity.teacherActivity) {
    teacherBlocks.push({ text: `- Cách tiến hành:\n${activity.teacherActivity}` });
  }
  if (options.includeSourceReferences && activity.sourceReferences && activity.sourceReferences.length > 0) {
    const refs = activity.sourceReferences.map(r => {
      const book = r.textbook ? r.textbook + " " : "";
      const p = r.page ? `tr. ${r.page}` : "";
      return `${book}${p}`.trim();
    }).filter(Boolean).join("; ");
    if (refs) {
      teacherBlocks.push({ text: `(Nguồn SGK: ${refs})`, italic: true });
    }
  }

  // Prepare student column content
  const studentBlocks = [];
  if (activity.expectedProduct && productCol === null) {
    studentBlocks.push({ text: `- Sản phẩm dự kiến:\n${activity.expectedProduct}`, italic: true });
  }
  if (activity.studentActivity) {
    studentBlocks.push({ text: `- Hoạt động học tập:\n${activity.studentActivity}` });
  }

  // Generate row cells
  const renderedCells = cells.map(cell => {
    const tcPr = cell.templates.tcPr;
    const pPr = cell.templates.pPr;
    const rPr = cell.templates.rPr;

    // Check which role this cell covers
    if (cell.logicalStart <= teacherCol && cell.logicalEnd >= teacherCol) {
      const pXml = createParagraphsXml(teacherBlocks, pPr, rPr);
      return `<w:tc>${tcPr}${pXml}</w:tc>`;
    } else if (cell.logicalStart <= studentCol && cell.logicalEnd >= studentCol) {
      const pXml = createParagraphsXml(studentBlocks, pPr, rPr);
      return `<w:tc>${tcPr}${pXml}</w:tc>`;
    } else if (phaseCol !== null && cell.logicalStart <= phaseCol && cell.logicalEnd >= phaseCol) {
      const pXml = createParagraphsXml([{ text: headerText, bold: true }], pPr, rPr);
      return `<w:tc>${tcPr}${pXml}</w:tc>`;
    } else if (productCol !== null && cell.logicalStart <= productCol && cell.logicalEnd >= productCol) {
      const pXml = createParagraphsXml([{ text: activity.expectedProduct || "" }], pPr, rPr);
      return `<w:tc>${tcPr}${pXml}</w:tc>`;
    } else {
      // Empty or preserved placeholder cell
      return `<w:tc>${tcPr}<w:p>${pPr}</w:p></w:tc>`;
    }
  });

  return `<w:tr>${trPr}${renderedCells.join("")}</w:tr>`;
}

/**
 * Replaces sample activity rows in the detected activity table with actual lesson plan activities.
 * Preserves header rows (before prototype row) and trailing signature/note rows.
 * @param {string} documentXml 
 * @param {object} tableMapping 
 * @param {Array<object>} activities 
 * @param {object} options 
 * @returns {string}
 */
function renderActivityTableInDocumentXml(documentXml, tableMapping, activities, options = {}) {
  if (!tableMapping || tableMapping.tableIndex === undefined || tableMapping.tableIndex === null) {
    return documentXml;
  }
  if (!activities || activities.length === 0) {
    return documentXml;
  }

  const tableIndex = tableMapping.tableIndex;
  const tblRegex = /<w:tbl(?:\s[^>]*)?>([\s\S]*?)<\/w:tbl>/g;
  let match;
  let curIndex = 0;
  let targetMatch = null;

  while ((match = tblRegex.exec(documentXml)) !== null) {
    if (curIndex === tableIndex) {
      targetMatch = {
        fullXml: match[0],
        innerXml: match[1],
        startIndex: match.index,
        endIndex: tblRegex.lastIndex
      };
      break;
    }
    curIndex++;
  }

  if (!targetMatch) {
    return documentXml;
  }

  // Split table into rows
  const rowRegex = /<w:tr(?:\s[^>]*)?>([\s\S]*?)<\/w:tr>/g;
  const rows = [];
  let rMatch;
  while ((rMatch = rowRegex.exec(targetMatch.innerXml)) !== null) {
    rows.push({
      fullXml: rMatch[0],
      innerXml: rMatch[1],
      isSignature: isSignatureRow(rMatch[0])
    });
  }

  if (rows.length === 0) {
    return documentXml;
  }

  const headerRowIdx = tableMapping.headerRowIndex !== undefined && tableMapping.headerRowIndex >= 0
    ? tableMapping.headerRowIndex
    : 0;

  const protoRowIdx = tableMapping.prototypeRowIndex !== undefined && tableMapping.prototypeRowIndex !== null && tableMapping.prototypeRowIndex < rows.length
    ? tableMapping.prototypeRowIndex
    : (rows.length > headerRowIdx + 1 ? headerRowIdx + 1 : rows.length - 1);

  const prototypeRowXml = rows[protoRowIdx].fullXml;

  // Header rows to preserve
  const headerRowsXml = rows.slice(0, protoRowIdx).map(r => r.fullXml);

  // Identify trailing rows to preserve (signature rows or rows after last activity row)
  const trailingRows = [];
  let firstSignatureIdx = -1;
  for (let i = protoRowIdx + 1; i < rows.length; i++) {
    if (rows[i].isSignature) {
      firstSignatureIdx = i;
      break;
    }
  }

  if (firstSignatureIdx !== -1) {
    for (let i = firstSignatureIdx; i < rows.length; i++) {
      trailingRows.push(rows[i].fullXml);
    }
  }

  // Generate new activity rows
  const newActivityRowsXml = activities.map(act => {
    return generateActivityRowXml(prototypeRowXml, act, tableMapping, options);
  });

  // Extract table properties (<w:tblPr>...</w:tblPr> and <w:tblGrid>...</w:tblGrid>)
  let tblPrAndGrid = "";
  const firstTrIdx = targetMatch.innerXml.indexOf("<w:tr");
  if (firstTrIdx > 0) {
    tblPrAndGrid = targetMatch.innerXml.substring(0, firstTrIdx);
  }

  const updatedTableInnerXml = `${tblPrAndGrid}${headerRowsXml.join("")}${newActivityRowsXml.join("")}${trailingRows.join("")}`;
  const updatedTableXml = `<w:tbl>${updatedTableInnerXml}</w:tbl>`;

  return documentXml.substring(0, targetMatch.startIndex) + updatedTableXml + documentXml.substring(targetMatch.endIndex);
}

module.exports = {
  isSignatureRow,
  extractCellTemplates,
  createParagraphsXml,
  parseRowCells,
  generateActivityRowXml,
  renderActivityTableInDocumentXml
};
