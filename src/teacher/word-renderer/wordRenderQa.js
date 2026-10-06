"use strict";

const crypto = require("crypto");
const path = require("path");
const JSZip = require("jszip");
const { escapeXml } = require("./ooxmlTextWriter");

function sha256(buf) {
  return crypto.createHash("sha256").update(buf).digest("hex");
}

/**
 * Resolves an OPC relationship target path relative to the source part's base directory.
 * Normalizes using POSIX paths and detects escaping package root.
 * 
 * @param {string} relFilePath e.g. "_rels/.rels" or "word/_rels/document.xml.rels"
 * @param {string} rawTarget e.g. "styles.xml" or "../customXml/item1.xml"
 * @param {boolean} isExternal TargetMode === "External"
 * @returns {{resolvedTarget: string, isExternal: boolean, isEscaped: boolean}}
 */
function resolveOpcRelationshipTarget(relFilePath, rawTarget, isExternal = false) {
  if (isExternal || /^(?:https?|mailto|ftp):/i.test(rawTarget)) {
    return { resolvedTarget: rawTarget, isExternal: true, isEscaped: false };
  }

  let unescapedTarget = rawTarget;
  try {
    unescapedTarget = decodeURI(rawTarget);
  } catch (_) {}

  let baseDir = "";
  if (relFilePath.startsWith("_rels/")) {
    baseDir = "";
  } else {
    const relsIdx = relFilePath.indexOf("_rels/");
    if (relsIdx > 0) {
      baseDir = relFilePath.substring(0, relsIdx).replace(/\/$/, "");
    }
  }

  let normalized;
  if (unescapedTarget.startsWith("/")) {
    normalized = path.posix.normalize(unescapedTarget.substring(1));
  } else {
    normalized = path.posix.normalize(path.posix.join(baseDir, unescapedTarget));
  }

  if (normalized.startsWith("..") || path.posix.isAbsolute(normalized)) {
    return { resolvedTarget: normalized, isExternal: false, isEscaped: true };
  }

  return { resolvedTarget: normalized, isExternal: false, isEscaped: false };
}

/**
 * Validates a rendered DOCX package against the original template and ground truth plan.
 * Verifies byte-level preservation of untouched parts and correctness of modified document.xml.
 * 
 * @param {Buffer} renderedBuffer 
 * @param {Buffer|object} originalBufferOrPlan 
 * @param {object} [analysisArg] 
 * @param {object} [planArg] 
 * @returns {Promise<{passed: boolean, errors: string[], warnings: string[], stats: object}>}
 */
async function validateRenderedDocx(renderedBuffer, originalBufferOrPlan, analysisArg = {}, planArg = {}) {
  let originalBuffer = originalBufferOrPlan;
  let analysis = analysisArg || {};
  let plan = planArg || {};

  if (originalBufferOrPlan && !Buffer.isBuffer(originalBufferOrPlan) && typeof originalBufferOrPlan === "object") {
    plan = originalBufferOrPlan;
    analysis = analysisArg || {};
    originalBuffer = null;
  }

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

  let origZip = null;
  let rendZip;

  if (originalBuffer && Buffer.isBuffer(originalBuffer) && originalBuffer.length > 0) {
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
  const rendFiles = Object.keys(rendZip.files).filter(k => !rendZip.files[k].dir);
  stats.renderedPartsCount = rendFiles.length;

  if (origZip) {
    const origFiles = Object.keys(origZip.files).filter(k => !origZip.files[k].dir);
    stats.originalPartsCount = origFiles.length;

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

    // 3b. Package extra entry check (Requirement 29)
    for (const filePath of rendFiles) {
      if (!origFiles.includes(filePath)) {
        errors.push(`UNEXPECTED_PACKAGE_ENTRY: Phát hiện phần ${filePath} không có trong mẫu gốc.`);
      }
    }
  }

  // 3c. Relationship Target QA (Requirements 16, 17, 18, 19)
  const relFiles = ["_rels/.rels", "word/_rels/document.xml.rels"];
  for (const relPath of relFiles) {
    const rFile = rendZip.file(relPath);
    if (rFile) {
      const rXml = await rFile.async("string");
      const relMatches = [...rXml.matchAll(/<Relationship\s+([^>]+)>/gi)];
      for (const m of relMatches) {
        const tag = m[1];
        const targetM = tag.match(/Target="([^"]+)"/i);
        const modeM = tag.match(/TargetMode="([^"]+)"/i);
        if (targetM) {
          const rawTarget = targetM[1];
          const isExternal = Boolean(modeM && modeM[1].toLowerCase() === "external");
          const targetRes = resolveOpcRelationshipTarget(relPath, rawTarget, isExternal);

          if (targetRes.isEscaped) {
            errors.push(`BROKEN_PACKAGE_RELATIONSHIP: Mục liên kết ${rawTarget} thoát ra ngoài gói tệp.`);
          } else if (!targetRes.isExternal) {
            const resolved = targetRes.resolvedTarget;
            if (!rendZip.file(resolved) && !rendZip.file(rawTarget.replace(/^\//, ""))) {
              errors.push(`BROKEN_PACKAGE_RELATIONSHIP: Mục liên kết ${resolved} không tồn tại trong gói tệp.`);
            }
          }
        }
      }
    }
  }

  // 4. Placeholder clearance check (Requirement 25)
  const requiredTags = ["ten_bai", "mon", "lop", "thoi_luong"];
  for (const tag of requiredTags) {
    if (rendDocXml.includes(`{${tag}}`) || rendDocXml.includes(`{{${tag}}}`)) {
      errors.push(`UNRESOLVED_REQUIRED_PLACEHOLDER: Tag bắt buộc {${tag}} chưa được thay thế trong document.xml.`);
    }
  }

  const optionalTags = [
    "yeu_cau_can_dat",
    "do_dung_day_hoc",
    "dieu_chinh_sau_bai_day",
    "bo_sach",
    "phan_bai",
    "tiet",
    "tuan",
    "ngay_day"
  ];
  for (const tag of optionalTags) {
    if (rendDocXml.includes(`{${tag}}`) || rendDocXml.includes(`{{${tag}}}`)) {
      warnings.push(`UNRESOLVED_PLACEHOLDER: Vẫn còn tag chưa thay thế {${tag}} trong document.xml.`);
    }
  }

  // 5. Activity coverage & content presence check (Requirements 26, 27)
  const activities = plan.activities || [];
  let foundActivitiesCount = 0;
  for (let i = 0; i < activities.length; i++) {
    const act = activities[i];
    const actTitle = act.name || act.title || `Hoạt động ${i + 1}`;
    if (actTitle && (rendDocXml.includes(actTitle) || rendDocXml.includes(escapeXml(actTitle)))) {
      foundActivitiesCount++;
    }
    if (!act.teacherActions || act.teacherActions.trim().length === 0) {
      errors.push(`ACTIVITY_CONTENT_MISSING: Hoạt động "${actTitle}" thiếu nội dung hoạt động của giáo viên.`);
    } else {
      const firstLineT = act.teacherActions.split(/\r?\n/).map(s => s.trim()).filter(Boolean)[0] || "";
      const sampleT = firstLineT.slice(0, 30).trim();
      if (sampleT && !rendDocXml.includes(sampleT) && !rendDocXml.includes(escapeXml(sampleT))) {
        errors.push(`ACTIVITY_CONTENT_MISSING: Hoạt động "${actTitle}" thiếu nội dung hoạt động của giáo viên.`);
      }
    }
    if (!act.studentActions || act.studentActions.trim().length === 0) {
      errors.push(`ACTIVITY_CONTENT_MISSING: Hoạt động "${actTitle}" thiếu nội dung hoạt động của học sinh.`);
    } else {
      const firstLineS = act.studentActions.split(/\r?\n/).map(s => s.trim()).filter(Boolean)[0] || "";
      const sampleS = firstLineS.slice(0, 30).trim();
      if (sampleS && !rendDocXml.includes(sampleS) && !rendDocXml.includes(escapeXml(sampleS))) {
        errors.push(`ACTIVITY_CONTENT_MISSING: Hoạt động "${actTitle}" thiếu nội dung hoạt động của học sinh.`);
      }
    }
  }

  if (activities.length > 0 && foundActivitiesCount !== activities.length) {
    errors.push(`ACTIVITY_ROW_COUNT_MISMATCH: Số lượng hoạt động được xuất (${foundActivitiesCount}) không khớp với giáo án (${activities.length}).`);
  }

  // 6. Requirements and Materials content check (Requirement 28)
  if (plan.requirements && plan.requirements.competencies && plan.requirements.competencies.length > 0) {
    const sampleComp = plan.requirements.competencies[0].description || "";
    const sampleTrimmed = sampleComp.slice(0, 30).trim();
    if (sampleTrimmed && !rendDocXml.includes(sampleTrimmed) && !rendDocXml.includes(escapeXml(sampleTrimmed))) {
      errors.push("SECTION_CONTENT_DROPPED: Nội dung yêu cầu cần đạt bị thiếu trong kết quả xuất.");
    }
  }

  if (plan.materials) {
    const tMats = Array.isArray(plan.materials.teacher) ? plan.materials.teacher : [];
    const sMats = Array.isArray(plan.materials.students) ? plan.materials.students : [];
    if (tMats.length === 0 && sMats.length === 0) {
      warnings.push("MATERIALS_EMPTY: Kế hoạch bài dạy không có thông tin đồ dùng dạy học.");
    } else {
      const sampleMat = (tMats[0] || sMats[0] || "");
      const sampleTrimmed = sampleMat.slice(0, 20).trim();
      if (sampleTrimmed && !rendDocXml.includes(sampleTrimmed) && !rendDocXml.includes(escapeXml(sampleTrimmed))) {
        errors.push("SECTION_CONTENT_DROPPED: Nội dung đồ dùng dạy học bị thiếu trong kết quả xuất.");
      }
    }
  }

  // 7. Homework presence check (Requirements 14 & 15)
  if (plan.homework) {
    let hwText = "";
    if (typeof plan.homework === "string") {
      hwText = plan.homework.trim();
    } else if (typeof plan.homework === "object") {
      if (Array.isArray(plan.homework)) {
        hwText = plan.homework.map(h => (typeof h === "string" ? h : (h.description || h.content || JSON.stringify(h)))).join("; ");
      } else {
        hwText = plan.homework.description || plan.homework.content || JSON.stringify(plan.homework);
      }
    }
    if (hwText) {
      const sample = hwText.slice(0, 25).trim();
      if (sample && !rendDocXml.includes(sample) && !rendDocXml.includes(escapeXml(sample)) && !rendDocXml.includes("Bài tập về nhà")) {
        warnings.push("HOMEWORK_NOT_RENDERED: Nội dung bài tập về nhà không xuất hiện trong tài liệu xuất.");
      }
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
  resolveOpcRelationshipTarget,
  sha256
};
