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

/**
 * Evaluates each table in structure and scores candidate activity tables.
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

    // Scan all table text for signature or school info markers
    const fullTableText = normalizeText(
      table.rows.map(r => r.cells.map(c => c.text).join(" ")).join(" ")
    );

    for (const sigKw of SIGNATURE_KEYWORDS) {
      if (fullTableText.includes(sigKw)) {
        isSignature = true;
        score -= 100;
        break;
      }
    }

    for (const metaKw of SCHOOL_INFO_KEYWORDS) {
      if (fullTableText.includes(metaKw)) {
        isMetadata = true;
        score -= 60;
        break;
      }
    }

    // Scan rows for activity header
    for (let rIdx = 0; rIdx < Math.min(table.rows.length, 3); rIdx++) {
      const row = table.rows[rIdx];
      let rowGv = -1;
      let rowHs = -1;
      let rowPhase = -1;
      let rowProduct = -1;

      for (let cIdx = 0; cIdx < row.cells.length; cIdx++) {
        const cellText = row.cells[cIdx].text;
        if (!cellText) continue;

        if (rowGv === -1 && matchKeywordList(cellText, TEACHER_KEYWORDS)) {
          rowGv = cIdx;
        }
        if (rowHs === -1 && matchKeywordList(cellText, STUDENT_KEYWORDS)) {
          rowHs = cIdx;
        }
        if (rowPhase === -1 && matchKeywordList(cellText, PHASE_KEYWORDS)) {
          rowPhase = cIdx;
        }
        if (rowProduct === -1 && matchKeywordList(cellText, PRODUCT_KEYWORDS)) {
          rowProduct = cIdx;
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
      const match = p.text.match(/(?:Tên\s*bài(?:\s*học)?|Bài(?:\s*học)?)\s*[:：]\s*(.+)/i);
      if (match && match[1].trim()) {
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
    const protoRowIdx = (tableObj && tableObj.rowCount > headerRowIdx + 1) ? headerRowIdx + 1 : headerRowIdx;

    let prototypeRow = null;
    if (tableObj && tableObj.rows[protoRowIdx]) {
      const row = tableObj.rows[protoRowIdx];
      prototypeRow = {
        rowIndex: protoRowIdx,
        isHeader: row.isHeader,
        cells: row.cells.map(c => ({
          cellIndex: c.cellIndex,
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
      activityStartRow: headerRowIdx + 1,
      activityEndRow: tableObj ? tableObj.rowCount - 1 : headerRowIdx + 1,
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
      prototypeRowIndex: 1,
      teacherColumn: bestTable.teacherColumn,
      studentColumn: bestTable.studentColumn,
      phaseColumn: bestTable.phaseColumn,
      expectedProductColumn: bestTable.expectedProductColumn,
      confidence: 0.60
    };
    confidence.activityTable = 0.60;
  }

  // 5. Apply Manual Overrides if provided
  if (manualOverrides && typeof manualOverrides === "object") {
    if (manualOverrides.activityTable) {
      const mo = manualOverrides.activityTable;
      mappings.activityTable = {
        ...(mappings.activityTable || {}),
        ...mo,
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
  TEACHER_KEYWORDS,
  STUDENT_KEYWORDS,
  PHASE_KEYWORDS,
  PRODUCT_KEYWORDS,
  SIGNATURE_KEYWORDS,
  scoreTables,
  mapTemplateComponents
};
