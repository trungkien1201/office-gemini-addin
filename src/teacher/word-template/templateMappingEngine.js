"use strict";

const TEACHER_KEYWORDS = [
  "hoạt động của giáo viên",
  "hoạt động của gv",
  "hoạt động giáo viên",
  "nhiệm vụ của giáo viên",
  "nhiệm vụ giáo viên",
  "hoạt động gv",
  "giáo viên",
  "gv"
];

const STUDENT_KEYWORDS = [
  "hoạt động của học sinh",
  "hoạt động của hs",
  "hoạt động học sinh",
  "nhiệm vụ của học sinh",
  "nhiệm vụ học sinh",
  "hoạt động hs",
  "học sinh",
  "hs"
];

const PHASE_KEYWORDS = [
  "tiến trình",
  "các hoạt động",
  "hoạt động dạy học",
  "hoạt động",
  "thời gian",
  "thời lượng",
  "nội dung"
];

const PRODUCT_KEYWORDS = [
  "sản phẩm dự kiến",
  "sản phẩm",
  "yêu cầu cần đạt",
  "kết quả"
];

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
  "chữ ký"
];

const SCHOOL_INFO_KEYWORDS = [
  "trường tiểu học",
  "trường th",
  "phòng gd&đt",
  "phòng giáo dục",
  "năm học",
  "tuần:"
];

function normalizeText(str) {
  if (!str || typeof str !== "string") return "";
  return str.toLowerCase().replace(/\s+/g, " ").trim();
}

function matchKeywordList(text, keywords) {
  const norm = normalizeText(text);
  for (const kw of keywords) {
    if (norm === kw || norm.startsWith(kw + " ") || norm.endsWith(" " + kw) || norm.includes(` ${kw} `) || norm.includes(kw)) {
      return kw;
    }
  }
  return null;
}

const MAX_ACTIVITY_HEADER_SCAN_ROWS = 8;

/**
 * Evaluates each table in structure and scores candidate activity tables.
 * Header evidence dominates: signature rows appended inside large activity tables
 * do not disqualify the table if strong GV/HS headers exist.
 */
function scoreTables(tables) {
  const scored = [];

  for (const table of tables) {
    let score = 0;
    let isSignature = false;
    let isMetadata = false;
    let headerRowIdx = -1;
    let gvCol = -1;
    let hsCol = -1;
    let phaseCol = -1;
    let productCol = -1;

    // Scan up to MAX_ACTIVITY_HEADER_SCAN_ROWS rows for activity header
    for (let rIdx = 0; rIdx < Math.min(table.rows.length, MAX_ACTIVITY_HEADER_SCAN_ROWS); rIdx++) {
      const row = table.rows[rIdx];
      let rowGv = -1;
      let rowHs = -1;
      let rowPhase = -1;
      let rowProduct = -1;

      for (let cIdx = 0; cIdx < row.cells.length; cIdx++) {
        const cell = row.cells[cIdx];
        const cellText = cell.text;
        if (!cellText) continue;

        // Use logical column coordinates so gridSpan is accurately respected
        const colLogical = cell.logicalStartColumn !== undefined ? cell.logicalStartColumn : cIdx;

        if (rowGv === -1 && matchKeywordList(cellText, TEACHER_KEYWORDS)) {
          rowGv = colLogical;
        }
        if (rowHs === -1 && matchKeywordList(cellText, STUDENT_KEYWORDS)) {
          rowHs = colLogical;
        }
        if (rowPhase === -1 && matchKeywordList(cellText, PHASE_KEYWORDS)) {
          rowPhase = colLogical;
        }
        if (rowProduct === -1 && matchKeywordList(cellText, PRODUCT_KEYWORDS)) {
          rowProduct = colLogical;
        }
      }

      if (rowGv !== -1 && rowHs !== -1) {
        headerRowIdx = rIdx;
        gvCol = rowGv;
        hsCol = rowHs;
        phaseCol = rowPhase !== -1 && rowPhase !== rowGv && rowPhase !== rowHs ? rowPhase : null;
        productCol = rowProduct !== -1 && rowProduct !== rowGv && rowProduct !== rowHs && rowProduct !== rowPhase ? rowProduct : null;
        score += 120;
        break;
      } else if (rowGv !== -1 || rowHs !== -1) {
        if (headerRowIdx === -1) {
          headerRowIdx = rIdx;
          gvCol = rowGv;
          hsCol = rowHs;
          score += 40;
        }
      }
    }

    // Scan all table text for signature or school info markers
    const fullTableText = normalizeText(
      table.rows.map(r => r.cells.map(c => c.text).join(" ")).join(" ")
    );

    // Requirement 24: Header evidence dominates. If table has strong GV+HS header,
    // do not penalize it or mark isSignature just because later rows have "Tổ trưởng", etc.
    const hasStrongActivityHeader = (gvCol !== -1 && hsCol !== -1);

    for (const sigKw of SIGNATURE_KEYWORDS) {
      if (fullTableText.includes(sigKw)) {
        if (!hasStrongActivityHeader) {
          isSignature = true;
          score -= 100;
        }
        break;
      }
    }

    for (const metaKw of SCHOOL_INFO_KEYWORDS) {
      if (fullTableText.includes(metaKw)) {
        if (!hasStrongActivityHeader) {
          isMetadata = true;
          score -= 60;
        }
        break;
      }
    }

    if (table.rowCount >= 2) {
      score += 15;
    }
    if (table.logicalColumnCount >= 2) {
      score += 10;
    }

    scored.push({
      tableIndex: table.tableIndex,
      rowCount: table.rowCount,
      logicalColumnCount: table.logicalColumnCount,
      score,
      isSignature,
      isMetadata,
      headerRowIndex: headerRowIdx,
      teacherColumn: gvCol !== -1 ? gvCol : null,
      studentColumn: hsCol !== -1 ? hsCol : null,
      phaseColumn: phaseCol,
      expectedProductColumn: productCol
    });
  }

  return scored.sort((a, b) => b.score - a.score);
}

/**
 * Validates manual mapping overrides against the actual document structure.
 */
function validateManualOverrides(structure, manualOverrides) {
  const errors = [];
  if (!manualOverrides || typeof manualOverrides !== "object") {
    return { isValid: true, errors: [] };
  }

  const tables = structure.tables || [];
  const paragraphs = structure.paragraphs || [];

  if (manualOverrides.activityTable) {
    const mo = manualOverrides.activityTable;
    const tIdx = Number(mo.tableIndex);
    if (!Number.isInteger(tIdx) || tIdx < 0 || tIdx >= tables.length) {
      errors.push({
        code: "MAPPING_TABLE_OUT_OF_RANGE",
        message: `tableIndex (${mo.tableIndex}) không hợp lệ hoặc nằm ngoài số lượng bảng (${tables.length}).`
      });
    } else {
      const targetTable = tables[tIdx];
      const maxCol = targetTable.logicalColumnCount || 1;
      const maxRow = targetTable.rowCount || 0;

      if (mo.headerRowIndex !== undefined && mo.headerRowIndex !== null) {
        const hRow = Number(mo.headerRowIndex);
        if (!Number.isInteger(hRow) || hRow < 0 || hRow >= maxRow) {
          errors.push({
            code: "MAPPING_ROW_OUT_OF_RANGE",
            message: `headerRowIndex (${mo.headerRowIndex}) nằm ngoài phạm vi hàng của bảng (0..${maxRow - 1}).`
          });
        }
      }

      if (mo.prototypeRowIndex !== undefined && mo.prototypeRowIndex !== null) {
        const pRow = Number(mo.prototypeRowIndex);
        if (!Number.isInteger(pRow) || pRow < 0 || pRow >= maxRow) {
          errors.push({
            code: "MAPPING_ROW_OUT_OF_RANGE",
            message: `prototypeRowIndex (${mo.prototypeRowIndex}) nằm ngoài phạm vi hàng của bảng (0..${maxRow - 1}).`
          });
        }
      }

      if (mo.teacherColumn !== undefined && mo.teacherColumn !== null) {
        const gvCol = Number(mo.teacherColumn);
        if (!Number.isInteger(gvCol) || gvCol < 0 || gvCol >= maxCol) {
          errors.push({
            code: "MAPPING_COLUMN_OUT_OF_RANGE",
            message: `teacherColumn (${mo.teacherColumn}) nằm ngoài phạm vi cột logic của bảng (0..${maxCol - 1}).`
          });
        }
      }

      if (mo.studentColumn !== undefined && mo.studentColumn !== null) {
        const hsCol = Number(mo.studentColumn);
        if (!Number.isInteger(hsCol) || hsCol < 0 || hsCol >= maxCol) {
          errors.push({
            code: "MAPPING_COLUMN_OUT_OF_RANGE",
            message: `studentColumn (${mo.studentColumn}) nằm ngoài phạm vi cột logic của bảng (0..${maxCol - 1}).`
          });
        }
      }

      if (mo.teacherColumn !== undefined && mo.studentColumn !== undefined && Number(mo.teacherColumn) === Number(mo.studentColumn)) {
        errors.push({
          code: "INVALID_TEMPLATE_MAPPING",
          message: "Cột Giáo viên và cột Học sinh không được trùng nhau."
        });
      }

      if (mo.phaseColumn !== undefined && mo.phaseColumn !== null) {
        const phCol = Number(mo.phaseColumn);
        if (!Number.isInteger(phCol) || phCol < 0 || phCol >= maxCol) {
          errors.push({
            code: "MAPPING_COLUMN_OUT_OF_RANGE",
            message: `phaseColumn (${mo.phaseColumn}) nằm ngoài phạm vi cột logic của bảng (0..${maxCol - 1}).`
          });
        }
      }

      if (mo.expectedProductColumn !== undefined && mo.expectedProductColumn !== null) {
        const prodCol = Number(mo.expectedProductColumn);
        if (!Number.isInteger(prodCol) || prodCol < 0 || prodCol >= maxCol) {
          errors.push({
            code: "MAPPING_COLUMN_OUT_OF_RANGE",
            message: `expectedProductColumn (${mo.expectedProductColumn}) nằm ngoài phạm vi cột logic của bảng (0..${maxCol - 1}).`
          });
        }
      }
    }
  }

  // Section overrides validation
  for (const key of ["lessonTitle", "subject", "grade", "duration"]) {
    if (manualOverrides[key] && manualOverrides[key].paragraphIndex !== undefined && manualOverrides[key].paragraphIndex !== null) {
      const pIdx = Number(manualOverrides[key].paragraphIndex);
      if (!Number.isInteger(pIdx) || pIdx < 0 || pIdx >= paragraphs.length) {
        errors.push({
          code: "MAPPING_PARAGRAPH_OUT_OF_RANGE",
          message: `paragraphIndex (${manualOverrides[key].paragraphIndex}) của ${key} nằm ngoài phạm vi đoạn văn (0..${paragraphs.length - 1}).`
        });
      }
    }
  }

  for (const key of ["requirementsSection", "materialsSection", "adjustmentsSection"]) {
    if (manualOverrides[key]) {
      const s = manualOverrides[key];
      if (s.startParagraphIndex !== undefined && s.startParagraphIndex !== null) {
        const start = Number(s.startParagraphIndex);
        if (!Number.isInteger(start) || start < 0 || start >= paragraphs.length) {
          errors.push({
            code: "MAPPING_PARAGRAPH_OUT_OF_RANGE",
            message: `startParagraphIndex (${s.startParagraphIndex}) của ${key} nằm ngoài phạm vi đoạn văn.`
          });
        }
      }
      if (s.endParagraphIndex !== undefined && s.endParagraphIndex !== null) {
        const end = Number(s.endParagraphIndex);
        if (!Number.isInteger(end) || end < 0 || end >= paragraphs.length) {
          errors.push({
            code: "MAPPING_PARAGRAPH_OUT_OF_RANGE",
            message: `endParagraphIndex (${s.endParagraphIndex}) của ${key} nằm ngoài phạm vi đoạn văn.`
          });
        }
      }
      if (s.startParagraphIndex !== undefined && s.endParagraphIndex !== undefined) {
        if (Number(s.startParagraphIndex) > Number(s.endParagraphIndex)) {
          errors.push({
            code: "INVALID_TEMPLATE_MAPPING",
            message: `startParagraphIndex không được lớn hơn endParagraphIndex trong ${key}.`
          });
        }
      }
    }
  }

  return {
    isValid: errors.length === 0,
    errors
  };
}

/**
 * Builds semantic mappings from detected structure and optional manual overrides.
 */
function mapTemplateComponents(structure, manualOverrides = {}) {
  const { paragraphs, detectedTags, detectedSections, tables } = structure;
  const mappings = {
    lessonTitle: null,
    subject: null,
    grade: null,
    duration: null,
    requirementsSection: null,
    materialsSection: null,
    activityTable: null,
    adjustmentsSection: null
  };
  const confidence = {};

  // 1. Placeholder tag mapping (if template uses tags)
  for (const p of paragraphs) {
    for (const tag of p.tags || []) {
      const cleanTag = tag.replace(/^[#\/]/, "");
      if (cleanTag === "ten_bai" && !mappings.lessonTitle) {
        mappings.lessonTitle = {
          type: "tag",
          tag: "ten_bai",
          paragraphIndex: p.index,
          confidence: 1.0,
          evidence: p.text
        };
        confidence.lessonTitle = 1.0;
      } else if (cleanTag === "mon" && !mappings.subject) {
        mappings.subject = {
          type: "tag",
          tag: "mon",
          paragraphIndex: p.index,
          confidence: 1.0,
          evidence: p.text
        };
        confidence.subject = 1.0;
      } else if (cleanTag === "lop" && !mappings.grade) {
        mappings.grade = {
          type: "tag",
          tag: "lop",
          paragraphIndex: p.index,
          confidence: 1.0,
          evidence: p.text
        };
        confidence.grade = 1.0;
      } else if (cleanTag === "thoi_luong" && !mappings.duration) {
        mappings.duration = {
          type: "tag",
          tag: "thoi_luong",
          paragraphIndex: p.index,
          confidence: 1.0,
          evidence: p.text
        };
        confidence.duration = 1.0;
      }
    }
  }

  // 2. Semantic inference for normal DOCX without tags
  const firstHeadingIdx = structure.headings.length > 0 ? structure.headings[0].paragraphIndex : paragraphs.length;
  const headerParas = paragraphs.slice(0, firstHeadingIdx);

  if (!mappings.lessonTitle) {
    for (const p of headerParas) {
      const match = p.text.match(/(?:Tên\s*bài(?:\s*(?:học|dạy))?|Bài(?:\s*(?:học|dạy))?|BÀI\s*\[\.\.\.\]|LUYỆN\s*ĐỌC|LUYỆN\s*TẬP|LUYỆN\s*TỪ\s*VÀ\s*CÂU|VIẾT|NGHE\s*-\s*VIẾT|HĐTCĐ|SINH\s*HOẠT\s*LỚP)\s*[:：]\s*(.+)/i)
        || p.text.match(/\[(?:Tên\s*bài(?:\s*(?:dạy|học|\/chủ đề|\/nội dung))?|Chủ đề)\]/i);
      if (match && (match[1] ? match[1].trim() : true)) {
        mappings.lessonTitle = {
          type: "paragraph",
          strategy: "after-label",
          label: "Bài:",
          paragraphIndex: p.index,
          confidence: 0.92,
          evidence: p.text
        };
        confidence.lessonTitle = 0.92;
        break;
      }
    }
  }

  if (!mappings.subject) {
    for (const p of headerParas) {
      const match = p.text.match(/(?:Môn(?:\s*học)?)\s*[:：]\s*(.+)/i);
      if (match && match[1].trim()) {
        mappings.subject = {
          type: "paragraph",
          strategy: "after-label",
          label: "Môn:",
          paragraphIndex: p.index,
          confidence: 0.92,
          evidence: p.text
        };
        confidence.subject = 0.92;
        break;
      }
    }
  }

  if (!mappings.grade) {
    for (const p of headerParas) {
      const match = p.text.match(/(?:Lớp|Khối)\s*[:：]\s*(.+)/i);
      if (match && match[1].trim()) {
        mappings.grade = {
          type: "paragraph",
          strategy: "after-label",
          label: "Lớp:",
          paragraphIndex: p.index,
          confidence: 0.90,
          evidence: p.text
        };
        confidence.grade = 0.90;
        break;
      }
    }
  }

  if (!mappings.duration) {
    for (const p of headerParas) {
      const match = p.text.match(/(?:Thời\s*lượng|Số\s*tiết)\s*[:：]\s*(.+)/i);
      if (match && match[1].trim()) {
        mappings.duration = {
          type: "paragraph",
          strategy: "after-label",
          label: "Thời lượng:",
          paragraphIndex: p.index,
          confidence: 0.88,
          evidence: p.text
        };
        confidence.duration = 0.88;
        break;
      }
    }
  }

  // 3. Section mappings
  if (detectedSections.requirements) {
    mappings.requirementsSection = {
      startParagraphIndex: detectedSections.requirements.startParagraphIndex,
      endParagraphIndex: detectedSections.requirements.endParagraphIndex,
      headingText: detectedSections.requirements.headingText,
      confidence: 0.95
    };
    confidence.requirementsSection = 0.95;
  }
  if (detectedSections.materials) {
    mappings.materialsSection = {
      startParagraphIndex: detectedSections.materials.startParagraphIndex,
      endParagraphIndex: detectedSections.materials.endParagraphIndex,
      headingText: detectedSections.materials.headingText,
      confidence: 0.95
    };
    confidence.materialsSection = 0.95;
  }
  if (detectedSections.adjustments) {
    mappings.adjustmentsSection = {
      startParagraphIndex: detectedSections.adjustments.startParagraphIndex,
      endParagraphIndex: detectedSections.adjustments.endParagraphIndex,
      headingText: detectedSections.adjustments.headingText,
      confidence: 0.95
    };
    confidence.adjustmentsSection = 0.95;
  }

  // 4. Activity Table Mapping
  const scoredTables = scoreTables(tables);
  const bestTable = scoredTables.find(t => t.score >= 50 && !t.isSignature);
  if (bestTable && bestTable.teacherColumn !== null && bestTable.studentColumn !== null) {
    const tableObj = tables.find(t => t.tableIndex === bestTable.tableIndex);
    const headerRowIdx = bestTable.headerRowIndex >= 0 ? bestTable.headerRowIndex : 0;
    const hasBodyRow = tableObj && tableObj.rowCount > headerRowIdx + 1;
    let protoRowIdx = null;
    if (tableObj && tableObj.rows) {
      for (let r = headerRowIdx + 1; r < tableObj.rows.length; r++) {
        const row = tableObj.rows[r];
        if (!row || !Array.isArray(row.cells)) continue;
        const cellGV = row.cells.find(c => c.logicalStartColumn <= bestTable.teacherColumn && c.logicalEndColumn >= bestTable.teacherColumn);
        const cellHS = row.cells.find(c => c.logicalStartColumn <= bestTable.studentColumn && c.logicalEndColumn >= bestTable.studentColumn);
        if (cellGV && cellHS && cellGV !== cellHS && !cellGV.vMerge && !cellHS.vMerge) {
          protoRowIdx = r;
          break;
        }
      }
      if (protoRowIdx === null && hasBodyRow) {
        protoRowIdx = headerRowIdx + 1;
      }
    }

    let prototypeRow = null;
    if (protoRowIdx !== null && tableObj && tableObj.rows[protoRowIdx]) {
      const row = tableObj.rows[protoRowIdx];
      prototypeRow = {
        rowIndex: protoRowIdx,
        isHeader: row.isHeader,
        cantSplit: row.cantSplit,
        cells: row.cells.map(c => ({
          cellIndex: c.cellIndex,
          logicalStartColumn: c.logicalStartColumn,
          logicalEndColumn: c.logicalEndColumn,
          gridSpan: c.gridSpan,
          vMerge: c.vMerge,
          widthTwips: c.widthTwips,
          shading: c.shading
        }))
      };
    }

    const conf = bestTable.score >= 100 ? 0.95 : 0.80;
    mappings.activityTable = {
      tableIndex: bestTable.tableIndex,
      headerRowIndex: headerRowIdx,
      prototypeRowIndex: protoRowIdx,
      activityStartRow: protoRowIdx !== null ? protoRowIdx : null,
      activityEndRow: tableObj && protoRowIdx !== null ? tableObj.rowCount - 1 : null,
      teacherColumn: bestTable.teacherColumn,
      studentColumn: bestTable.studentColumn,
      phaseColumn: bestTable.phaseColumn,
      expectedProductColumn: bestTable.expectedProductColumn,
      prototypeRow,
      confidence: conf
    };
    confidence.activityTable = conf;
  } else if (bestTable) {
    mappings.activityTable = {
      tableIndex: bestTable.tableIndex,
      headerRowIndex: bestTable.headerRowIndex >= 0 ? bestTable.headerRowIndex : 0,
      prototypeRowIndex: null,
      activityStartRow: null,
      activityEndRow: null,
      teacherColumn: bestTable.teacherColumn,
      studentColumn: bestTable.studentColumn,
      phaseColumn: bestTable.phaseColumn,
      expectedProductColumn: bestTable.expectedProductColumn,
      prototypeRow: null,
      confidence: 0.60
    };
    confidence.activityTable = 0.60;
  }

  // 5. Apply Manual Overrides if provided (structurally validated)
  if (manualOverrides && typeof manualOverrides === "object" && Object.keys(manualOverrides).length > 0) {
    const validation = validateManualOverrides(structure, manualOverrides);
    if (!validation.isValid) {
      const firstErr = validation.errors[0];
      const err = new Error(firstErr.message);
      err.code = firstErr.code || "INVALID_TEMPLATE_MAPPING";
      err.validationErrors = validation.errors;
      throw err;
    }

    if (manualOverrides.activityTable) {
      const mo = manualOverrides.activityTable;
      const targetTableIndex = mo.tableIndex !== undefined ? Number(mo.tableIndex) : (mappings.activityTable ? mappings.activityTable.tableIndex : 0);
      const targetTable = tables.find(t => t.tableIndex === targetTableIndex);

      let customProtoRow = null;
      const pIdx = mo.prototypeRowIndex !== undefined ? mo.prototypeRowIndex : (mappings.activityTable ? mappings.activityTable.prototypeRowIndex : null);
      if (pIdx !== null && pIdx !== undefined && targetTable && targetTable.rows[pIdx]) {
        const row = targetTable.rows[pIdx];
        customProtoRow = {
          rowIndex: pIdx,
          isHeader: row.isHeader,
          cantSplit: row.cantSplit,
          cells: row.cells.map(c => ({
            cellIndex: c.cellIndex,
            logicalStartColumn: c.logicalStartColumn,
            logicalEndColumn: c.logicalEndColumn,
            gridSpan: c.gridSpan,
            vMerge: c.vMerge,
            widthTwips: c.widthTwips,
            shading: c.shading
          }))
        };
      }

      mappings.activityTable = {
        ...(mappings.activityTable || {}),
        ...mo,
        prototypeRow: customProtoRow || (mappings.activityTable ? mappings.activityTable.prototypeRow : null),
        isManualOverride: true,
        confidence: 1.0
      };
      confidence.activityTable = 1.0;
    }

    for (const key of ["lessonTitle", "subject", "grade", "duration", "requirementsSection", "materialsSection", "adjustmentsSection"]) {
      if (manualOverrides[key]) {
        mappings[key] = {
          ...(mappings[key] || {}),
          ...manualOverrides[key],
          isManualOverride: true,
          confidence: 1.0
        };
        confidence[key] = 1.0;
      }
    }
  }

  return {
    mappings,
    confidence,
    scoredTables
  };
}

module.exports = {
  MAX_ACTIVITY_HEADER_SCAN_ROWS,
  TEACHER_KEYWORDS,
  STUDENT_KEYWORDS,
  PHASE_KEYWORDS,
  PRODUCT_KEYWORDS,
  SIGNATURE_KEYWORDS,
  scoreTables,
  validateManualOverrides,
  mapTemplateComponents
};
