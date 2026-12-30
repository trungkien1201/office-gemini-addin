"use strict";

const { normalizeLessonContentText } = require("../utils");
const {
  escapeXml,
  replacePlaceholdersInParagraph,
  normalizeParagraphAlignmentLeftXml,
  forEachOuterParagraphSafely,
  normalizeParagraphsInXml
} = require("./ooxmlTextWriter");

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
 * Splits text into concise key points/bullets for slot filling.
 * @param {string|Array<string>} text 
 * @returns {Array<string>}
 */
function splitIntoKeyPoints(text) {
  if (!text) return [];
  if (Array.isArray(text)) return text.map(t => String(t).trim()).filter(Boolean);
  const str = String(text).trim();
  const lines = str.split(/\r?\n/).map(l => l.replace(/^[-+*•\d.)\s]+/, "").trim()).filter(l => l.length > 3);
  if (lines.length > 1) return lines;
  const sentences = str.split(/(?<=[.!?])\s+/).map(s => s.replace(/^[-+*•\d.)\s]+/, "").trim()).filter(s => s.length > 5);
  return sentences.length > 0 ? sentences : [str];
}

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

  pPr = normalizeParagraphAlignmentLeftXml(pPr);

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
  const cleanPPr = normalizeParagraphAlignmentLeftXml(defaultPPr || "");
  if (!items || items.length === 0) {
    return `<w:p>${cleanPPr}</w:p>`;
  }

  const paragraphs = [];
  for (const item of items) {
    const rawText = item && item.text !== undefined && item.text !== null ? String(item.text) : "";
    const normalizedText = normalizeLessonContentText(rawText);
    if (!normalizedText) continue;

    const isBold = item.bold;
    const isItalic = item.italic;

    // Merge run properties
    let rPr = defaultRPr || "";
    if (isBold && !rPr.includes("<w:b")) {
      rPr = rPr ? rPr.replace("</w:rPr>", "<w:b/></w:rPr>") : "<w:rPr><w:b/></w:rPr>";
    }
    if (isItalic && !rPr.includes("<w:i")) {
      rPr = rPr ? rPr.replace("</w:rPr>", "<w:i/></w:rPr>") : "<w:rPr><w:i/></w:rPr>";
    }

    const lines = normalizedText.split("\n").filter(Boolean);
    for (const line of lines) {
      paragraphs.push(`<w:p>${cleanPPr}<w:r>${rPr}<w:t xml:space="preserve">${escapeXml(line)}</w:t></w:r></w:p>`);
    }
  }

  if (paragraphs.length === 0) {
    return `<w:p>${cleanPPr}</w:p>`;
  }

  return paragraphs.join("");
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

  const colMap = mapping.columnMapping || mapping;
  const teacherCol = mapping.teacherColumn !== undefined
    ? mapping.teacherColumn
    : (colMap.teacherActions !== undefined ? colMap.teacherActions : (colMap.teacherActivity !== undefined ? colMap.teacherActivity : 0));
  const studentCol = mapping.studentColumn !== undefined
    ? mapping.studentColumn
    : (colMap.studentActions !== undefined ? colMap.studentActions : (colMap.studentActivity !== undefined ? colMap.studentActivity : 1));
  const phaseCol = mapping.phaseColumn !== undefined
    ? mapping.phaseColumn
    : (colMap.phase !== undefined ? colMap.phase : (colMap.name !== undefined ? colMap.name : null));
  const productCol = mapping.expectedProductColumn !== undefined
    ? mapping.expectedProductColumn
    : (colMap.expectedProducts !== undefined ? colMap.expectedProducts : (colMap.product !== undefined ? colMap.product : null));

  // Format activity texts (without duration / minutes per user requirement)
  const actNumber = activity.activityNumber || 1;
  const rawTitle = activity.name || activity.title || `Hoạt động ${actNumber}`;
  const actTitle = rawTitle.replace(/\s*\(\s*(?:khoảng\s*)?\d+(?:[–\-]\d+)?\s*phút\s*\)/gi, "").replace(/\s*-\s*\d+\s*phút/gi, "").trim();
  const phase = activity.phase ? `[${activity.phase}] ` : "";
  const headerText = `${phase}${actTitle}`.trim();

  // Prepare teacher column content
  const teacherBlocks = [];
  if (phaseCol === null) {
    // If no dedicated phase column, activity header goes to top of teacher column
    teacherBlocks.push({ text: headerText, bold: true });
  }
  if (activity.objectives) {
    teacherBlocks.push({ text: `- Mục tiêu: ${activity.objectives}`, italic: true });
  }
  const teacherAct = activity.teacherActivity || activity.teacherActions || "";
  if (teacherAct) {
    teacherBlocks.push({ text: `- Cách tiến hành:\n${teacherAct}` });
  }
  if (activity.questions && Array.isArray(activity.questions) && activity.questions.length > 0) {
    const qText = activity.questions.map(q => `+ ${q}`).join("\n");
    teacherBlocks.push({ text: `- Câu hỏi / Gợi ý:\n${qText}` });
  }
  if (activity.assessment) {
    teacherBlocks.push({ text: `- Đánh giá:\n${activity.assessment}`, italic: true });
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
  const studentAct = activity.studentActivity || activity.studentActions || "";
  if (studentAct) {
    studentBlocks.push({ text: `- Hoạt động học tập:\n${studentAct}` });
  }

  // Generate row cells
  const renderedCells = cells.map(cell => {
    let tcPr = cell.templates.tcPr;
    // Normalize vMerge on cloned cells so they do not produce open/broken vertical merge chains
    if (tcPr) {
      tcPr = tcPr.replace(/<w:vMerge(?:\s+[^>]*)?\/>/gi, "")
                 .replace(/<w:vMerge(?:\s+[^>]*)?>[\s\S]*?<\/w:vMerge>/gi, "");
    }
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
 * Preserves header rows (before activityStartRow) and trailing signature/note rows (after activityEndRow).
 * @param {string} documentXml 
 * @param {object} tableMapping 
 * @param {Array<object>} activities 
 * @param {object} options 
 * @returns {string}
 */
function renderActivityTableInDocumentXml(documentXml, tableMapping, activities, options = {}) {
  let mapping = tableMapping;
  let acts = activities;

  if (Array.isArray(tableMapping) && activities && typeof activities === "object" && !Array.isArray(activities)) {
    acts = tableMapping;
    mapping = activities;
  }

  if (!mapping) {
    return documentXml;
  }

  const tableIndex = mapping.tableIndex !== undefined ? mapping.tableIndex : 0;
  if (!acts || acts.length === 0) {
    return documentXml;
  }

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

  // Check if table contains pre-structured fill-in placeholders
  const hasDetailedPlaceholders = /\[(?:Nội\s*dung\s*(?:GV|giáo\s*viên)|HS\s*(?:thực\s*hiện|trả\s*lời)|Nội\s*dung\s*câu\s*hỏi|Đáp\s*án\s*dự\s*kiến|Tên\s*hoạt\s*động|Nội\s*dung\s*bài\s*tập)[^\]]*\]/i.test(targetMatch.innerXml);

  if (hasDetailedPlaceholders) {
    const warmup = acts.find(a => /khởi\s*động/i.test(a.title || a.name)) || acts[0] || {};
    const wrapup = acts.find(a => /vận\s*dụng|củng\s*cố/i.test(a.title || a.name)) || acts[acts.length - 1] || {};
    let mainActs = acts.filter(a => a !== warmup && a !== wrapup);
    if (mainActs.length === 0) mainActs = [acts[1] || acts[0] || {}];

    const trRegex = /<w:tr(?:\s[^>]*)?>([\s\S]*?)<\/w:tr>/g;
    let currentPhase = "warmup";
    let mainIdx = 0;
    let qIdx = 0;
    let aIdx = 0;
    let exIdx = 0;

    let newTblInner = targetMatch.innerXml.replace(trRegex, (rowXml) => {
      const rowText = rowXml.replace(/<[^>]+>/g, " ");
      if (/khởi\s*động/i.test(rowText)) {
        currentPhase = "warmup";
        qIdx = 0; aIdx = 0;
      } else if (/khám\s*phá|luyện\s*tập|thực\s*hành/i.test(rowText)) {
        currentPhase = "main";
        qIdx = 0; aIdx = 0; exIdx = 0;
      } else if (/vận\s*dụng/i.test(rowText)) {
        currentPhase = "wrapup";
        qIdx = 0; aIdx = 0;
      }

      const currentAct = currentPhase === "warmup" ? warmup : (currentPhase === "wrapup" ? wrapup : (mainActs[mainIdx % mainActs.length] || {}));
      const rawTeacher = (currentAct.teacherActivity || currentAct.teacherActions || "Tổ chức cho học sinh thực hiện hoạt động.")
        .replace(/\s*\(\s*(?:khoảng\s*)?\d+(?:[–\-]\d+)?\s*phút\s*\)/gi, "")
        .replace(/\s*-\s*\d+\s*phút/gi, "");
      const rawStudent = (currentAct.studentActivity || currentAct.studentActions || "Học sinh chú ý lắng nghe và tích cực thực hiện.")
        .replace(/\s*\(\s*(?:khoảng\s*)?\d+(?:[–\-]\d+)?\s*phút\s*\)/gi, "")
        .replace(/\s*-\s*\d+\s*phút/gi, "");
      const teacherBullets = splitIntoKeyPoints(rawTeacher);
      const studentBullets = splitIntoKeyPoints(rawStudent);
      let tIdx = 0;
      let sIdx = 0;

      let processedRow = forEachOuterParagraphSafely(rowXml, (pXml) => {
        const pText = pXml.replace(/<[^>]+>/g, "");
        if (!/\[(?:Nội\s*dung\s*(?:GV|giáo\s*viên)|HS\s*(?:thực\s*hiện|trả\s*lời)|Nội\s*dung\s*câu\s*hỏi|Đáp\s*án\s*dự\s*kiến|Tên\s*hoạt\s*động|Nội\s*dung\s*bài\s*tập)[^\]]*\]/i.test(pText)) {
          return pXml;
        }

        let updatedP = pXml;
        if (/\[Nội\s*dung\s*(?:GV|giáo\s*viên)\s*thực\s*hiện\]/i.test(pText)) {
          if (tIdx < teacherBullets.length) {
            const val = normalizeLessonContentText(teacherBullets[tIdx++]);
            updatedP = replacePlaceholdersInParagraph(updatedP, { "[Nội dung GV thực hiện]": val, "[nội dung gv thực hiện]": val });
          } else {
            return ""; // Tránh lặp lại câu văn thừa trong mẫu
          }
        }
        if (/\[HS\s*thực\s*hiện(?:\/trả\s*lời)?\]/i.test(pText)) {
          if (sIdx < studentBullets.length) {
            const val = normalizeLessonContentText(studentBullets[sIdx++]);
            updatedP = replacePlaceholdersInParagraph(updatedP, { "[HS thực hiện/trả lời]": val, "[HS thực hiện]": val });
          } else {
            return ""; // Tránh lặp lại câu văn thừa trong mẫu
          }
        }
        if (/\[Nội\s*dung\s*câu\s*hỏi\]/i.test(pText)) {
          const questions = Array.isArray(currentAct.questions) ? currentAct.questions : [];
          if (qIdx < questions.length) {
            const qVal = normalizeLessonContentText(questions[qIdx++]);
            updatedP = replacePlaceholdersInParagraph(updatedP, { "[Nội dung câu hỏi]": qVal });
          } else {
            return "";
          }
        }
        if (/\[Đáp\s*án\s*dự\s*kiến\]/i.test(pText)) {
          const exp = currentAct.expectedProduct || currentAct.expectedProducts || "";
          const expLines = splitIntoKeyPoints(exp);
          if (aIdx < expLines.length) {
            const aVal = normalizeLessonContentText(expLines[aIdx++]);
            updatedP = replacePlaceholdersInParagraph(updatedP, { "[Đáp án dự kiến]": aVal });
          } else {
            return "";
          }
        }
        if (/\[Tên\s*hoạt\s*động\]/i.test(pText)) {
          const actName = normalizeLessonContentText((mainActs[mainIdx] && (mainActs[mainIdx].title || mainActs[mainIdx].name)) || currentAct.title || currentAct.name || "Hoạt động học tập");
          mainIdx++;
          updatedP = replacePlaceholdersInParagraph(updatedP, { "[Tên hoạt động]": actName });
        }
        if (/\[Nội\s*dung\s*bài\s*tập\]/i.test(pText)) {
          const exAct = mainActs[exIdx++] || currentAct;
          const exVal = normalizeLessonContentText(exAct.expectedProduct || exAct.expectedProducts || exAct.teacherActivity || exAct.teacherActions || "Hoàn thành bài tập theo hướng dẫn của SGK.");
          updatedP = replacePlaceholdersInParagraph(updatedP, { "[Nội dung bài tập]": exVal });
        }

        return updatedP;
      });

      // Loại bỏ hoàn toàn các khung ảnh giả lập [...] (<w:drawing> và <w:pict>) trong bảng hoạt động
      processedRow = processedRow.replace(/<w:drawing[\s\S]*?<\/w:drawing>/g, "");
      processedRow = processedRow.replace(/<w:pict[\s\S]*?<\/w:pict>/g, "");

      // Loại bỏ thời gian phút khỏi các văn bản trong ô bảng
      processedRow = processedRow.replace(/<w:t(\b[^>]*)>([\s\S]*?)<\/w:t>/gi, (m, attrs, text) => {
        const cleaned = text
          .replace(/\s*\(\s*(?:khoảng\s*)?\d+(?:[–\-]\d+)?\s*phút\s*\)/gi, "")
          .replace(/\s*-\s*\d+\s*phút/gi, "")
          .replace(/Thời\s*lượng\s*:\s*\d+\s*phút/gi, "");
        return cleaned !== text ? `<w:t${attrs}>${cleaned}</w:t>` : m;
      });

      // Đảm bảo mỗi ô <w:tc> đều chứa ít nhất 1 đoạn <w:p> hợp lệ theo chuẩn OpenXML
      processedRow = processedRow.replace(/<w:tc(?:\s[^>]*)?>([\s\S]*?)<\/w:tc>/g, (tcFull, tcInner) => {
        if (!/<w:p(?:\s[^>]*)?(?:\/>|>)/.test(tcInner)) {
          return tcFull.replace("</w:tc>", '<w:p><w:pPr><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/></w:rPr></w:pPr></w:p></w:tc>');
        }
        return tcFull;
      });

      // Chuẩn hóa tách soft break, căn lề trái và khoảng trắng/toán học cho mọi đoạn trong hàng
      processedRow = normalizeParagraphsInXml(processedRow);

      return processedRow;
    });

    // Xoá mọi khung ảnh giả lập [...] còn sót lại trong toàn bộ bảng
    newTblInner = newTblInner.replace(/<w:drawing[\s\S]*?<\/w:drawing>/g, "");
    newTblInner = newTblInner.replace(/<w:pict[\s\S]*?<\/w:pict>/g, "");

    const newTableXml = targetMatch.fullXml.replace(targetMatch.innerXml, newTblInner);
    return documentXml.substring(0, targetMatch.startIndex) + newTableXml + documentXml.substring(targetMatch.endIndex);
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

  // 1. Prototype row validation (Requirement 18)
  if (mapping.prototypeRowIndex === undefined || mapping.prototypeRowIndex === null) {
    const err = new Error("Mẫu Word thiếu cấu hình hàng mẫu hoạt động (prototypeRowIndex).");
    err.code = "ACTIVITY_PROTOTYPE_ROW_NOT_FOUND";
    throw err;
  }
  const protoRowIdx = Number(mapping.prototypeRowIndex);
  if (!Number.isInteger(protoRowIdx) || protoRowIdx < 0 || protoRowIdx >= rows.length) {
    const err = new Error(`Hàng mẫu prototypeRowIndex (${protoRowIdx}) không tồn tại trong bảng (tổng ${rows.length} hàng).`);
    err.code = "ACTIVITY_PROTOTYPE_ROW_NOT_FOUND";
    throw err;
  }

  // 2. Activity region validation (Requirement 16, 17)
  const startRowIdx = mapping.activityStartRow !== undefined && mapping.activityStartRow !== null
    ? Number(mapping.activityStartRow)
    : protoRowIdx;
  const endRowIdx = mapping.activityEndRow !== undefined && mapping.activityEndRow !== null
    ? Number(mapping.activityEndRow)
    : protoRowIdx;

  if (
    !Number.isInteger(startRowIdx) || !Number.isInteger(endRowIdx) ||
    startRowIdx < 0 ||
    startRowIdx > protoRowIdx ||
    protoRowIdx > endRowIdx ||
    endRowIdx >= rows.length
  ) {
    const err = new Error(`Phạm vi hàng hoạt động không hợp lệ: start=${startRowIdx}, proto=${protoRowIdx}, end=${endRowIdx}, tổng hàng=${rows.length}.`);
    err.code = "INVALID_ACTIVITY_REGION";
    throw err;
  }

  const prototypeRowXml = rows[protoRowIdx].fullXml;
  const protoCells = parseRowCells(prototypeRowXml);

  // 3. vMerge safety check (Requirement 21)
  for (const cell of protoCells) {
    const tcPr = cell.templates.tcPr || "";
    const vMergeMatch = tcPr.match(/<w:vMerge(?:\s[^>]*)?\/?>/i);
    if (vMergeMatch) {
      const vMergeTag = vMergeMatch[0];
      const isRestart = /w:val="restart"/i.test(vMergeTag);
      if (!isRestart) {
        const err = new Error("Hàng mẫu hoạt động chứa ô gộp dọc tiếp diễn (vMerge continuation), không thể nhân bản an toàn.");
        err.code = "UNSAFE_PROTOTYPE_MERGE";
        throw err;
      }
    }
  }

  // 4. Logical GridSpan check (Requirement 22)
  const colMapping = mapping.columnMapping || mapping;
  const teacherCol = mapping.teacherColumn !== undefined
    ? mapping.teacherColumn
    : (colMapping.teacherActions !== undefined ? colMapping.teacherActions : (colMapping.teacherActivity !== undefined ? colMapping.teacherActivity : 0));
  const studentCol = mapping.studentColumn !== undefined
    ? mapping.studentColumn
    : (colMapping.studentActions !== undefined ? colMapping.studentActions : (colMapping.studentActivity !== undefined ? colMapping.studentActivity : 1));

  const teacherCellIdx = protoCells.findIndex(c => c.logicalStart <= teacherCol && c.logicalEnd >= teacherCol);
  const studentCellIdx = protoCells.findIndex(c => c.logicalStart <= studentCol && c.logicalEnd >= studentCol);

  if (teacherCellIdx === -1 || studentCellIdx === -1 || teacherCellIdx === studentCellIdx) {
    const err = new Error(`Cột giáo viên (logical ${teacherCol}) và cột học sinh (logical ${studentCol}) ánh xạ vào cùng một ô hoặc không tồn tại.`);
    err.code = "AMBIGUOUS_ACTIVITY_COLUMN_MAPPING";
    throw err;
  }

  // 5. Header rows before activityStartRow to preserve (Requirement 19)
  const headerRowsXml = rows.slice(0, startRowIdx).map(r => r.fullXml);

  // 6. Trailing rows after activityEndRow to preserve (Requirement 20)
  const trailingRowsXml = rows.slice(endRowIdx + 1).map(r => r.fullXml);

  // 7. Generate new activity rows
  const newActivityRowsXml = acts.map(act => {
    return generateActivityRowXml(prototypeRowXml, act, mapping, options);
  });

  // Extract table properties (<w:tblPr>...</w:tblPr> and <w:tblGrid>...</w:tblGrid>)
  let tblPrAndGrid = "";
  const firstTrIdx = targetMatch.innerXml.indexOf("<w:tr");
  if (firstTrIdx > 0) {
    tblPrAndGrid = targetMatch.innerXml.substring(0, firstTrIdx);
  }

  const updatedTableInnerXml = `${tblPrAndGrid}${headerRowsXml.join("")}${newActivityRowsXml.join("")}${trailingRowsXml.join("")}`;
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
