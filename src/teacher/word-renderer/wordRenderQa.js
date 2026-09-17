"use strict";

const crypto = require("crypto");
const JSZip = require("jszip");

function sha256(buf) {
  return crypto.createHash("sha256").update(buf).digest("hex");
}

/**
 * Validates a rendered DOCX package against the original template and ground truth plan.
 * Verifies byte-level preservation of untouched parts and correctness of modified document.xml.
 * 
 * @param {Buffer} renderedBuffer 
 * @param {Buffer} originalBuffer 
 * @param {object} analysis 
 * @param {object} plan 
 * @returns {Promise<{passed: boolean, errors: string[], warnings: string[], stats: object}>}
 */
async function validateRenderedDocx(renderedBuffer, originalBuffer, analysis = {}, plan = {}) {
  const errors = [];
  const warnings = [];
  const stats = {
    originalPartsCount: 0,
    renderedPartsCount: 0,
    untouchedPartsVerified: 0,
    activityCount: (plan.activities || []).length
  };

  if (!renderedBuffer || !Buffer.isBuffer(renderedBuffer) || renderedBuffer.length === 0) {
    return {
      passed: false,
      errors: ["RENDERED_BUFFER_EMPTY: Buffer giáo án Word rỗng."],
      warnings,
      stats
    };
  }

  if (!originalBuffer || !Buffer.isBuffer(originalBuffer) || originalBuffer.length === 0) {
    return {
      passed: false,
      errors: ["ORIGINAL_BUFFER_EMPTY: Buffer mẫu Word gốc rỗng."],
      warnings,
      stats
    };
  }

  let origZip;
  let rendZip;

  try {
    origZip = await JSZip.loadAsync(originalBuffer);
  } catch (err) {
    return {
      passed: false,
      errors: [`ORIGINAL_DOCX_INVALID: ${err.message}`],
      warnings,
      stats
    };
  }

  try {
    rendZip = await JSZip.loadAsync(renderedBuffer);
  } catch (err) {
    return {
      passed: false,
      errors: [`RENDERED_DOCX_INVALID: ${err.message}`],
      warnings,
      stats
    };
  }

  // 1. Verify word/document.xml exists in rendered docx
  const rendDocXmlFile = rendZip.file("word/document.xml");
  if (!rendDocXmlFile) {
    errors.push("DOCUMENT_XML_MISSING: Không tìm thấy word/document.xml trong file kết quả.");
    return { passed: false, errors, warnings, stats };
  }

  const rendDocXml = await rendDocXmlFile.async("string");
  if (!rendDocXml || rendDocXml.trim().length === 0) {
    errors.push("DOCUMENT_XML_EMPTY: word/document.xml rỗng trong file kết quả.");
    return { passed: false, errors, warnings, stats };
  }

  // 2. Validate XML tag balancing in word/document.xml
  const tagsToCheck = ["w:document", "w:body", "w:tbl", "w:tr", "w:tc", "w:p"];
  for (const tag of tagsToCheck) {
    const openCount = (rendDocXml.match(new RegExp(`<${tag}(?:\\s[^>]*)?>`, "g")) || []).length;
    const closeCount = (rendDocXml.match(new RegExp(`</${tag}>`, "g")) || []).length;
    if (openCount !== closeCount) {
      errors.push(`XML_TAG_MISMATCH: Thẻ <${tag}> không cân bằng (mở: ${openCount}, đóng: ${closeCount}).`);
    }
  }

  // 3. Verify untouched parts have exact matching SHA-256
  const origFiles = Object.keys(origZip.files).filter(k => !origZip.files[k].dir);
  const rendFiles = Object.keys(rendZip.files).filter(k => !rendZip.files[k].dir);

  stats.originalPartsCount = origFiles.length;
  stats.renderedPartsCount = rendFiles.length;

  for (const filePath of origFiles) {
    if (filePath === "word/document.xml") {
      continue; // Expected to be modified
    }

    const origEntry = origZip.file(filePath);
    const rendEntry = rendZip.file(filePath);

    if (!rendEntry) {
      errors.push(`UNTOUCHED_PART_MISSING: Phần gốc ${filePath} bị thiếu trong kết quả.`);
      continue;
    }

    const origBytes = await origEntry.async("nodebuffer");
    const rendBytes = await rendEntry.async("nodebuffer");

    const origHash = sha256(origBytes);
    const rendHash = sha256(rendBytes);

    if (origHash !== rendHash) {
      errors.push(`UNTOUCHED_PART_MODIFIED: Phần ${filePath} bị sửa đổi (SHA-256 không khớp với bản gốc).`);
    } else {
      stats.untouchedPartsVerified++;
    }
  }

  // 4. Placeholder clearance check
  const knownTags = [
    "ten_bai",
    "mon",
    "lop",
    "thoi_luong",
    "yeu_cau_can_dat",
    "do_dung_day_hoc",
    "dieu_chinh_sau_bai_day"
  ];
  for (const tag of knownTags) {
    if (rendDocXml.includes(`{${tag}}`) || rendDocXml.includes(`{{${tag}}}`)) {
      warnings.push(`UNRESOLVED_PLACEHOLDER: Vẫn còn tag chưa thay thế {${tag}} trong document.xml.`);
    }
  }

  // 5. Activity content presence check
  const activities = plan.activities || [];
  if (activities.length > 0) {
    let missingActivities = 0;
    for (let i = 0; i < activities.length; i++) {
      const act = activities[i];
      const actTitle = act.name || act.title || "";
      if (actTitle && !rendDocXml.includes(actTitle)) {
        missingActivities++;
      }
    }
    if (missingActivities === activities.length && activities.length > 0) {
      errors.push(`ACTIVITIES_MISSING: Không tìm thấy hoạt động nào của giáo án trong kết quả Word.`);
    } else if (missingActivities > 0) {
      warnings.push(`SOME_ACTIVITIES_MISSING: Có ${missingActivities}/${activities.length} hoạt động có thể chưa xuất hiện đầy đủ.`);
    }
  }

  const passed = errors.length === 0;

  return {
    passed,
    errors,
    warnings,
    stats
  };
}

module.exports = {
  validateRenderedDocx,
  sha256
};
