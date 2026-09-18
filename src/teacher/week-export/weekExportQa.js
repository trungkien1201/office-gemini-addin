"use strict";

const JSZip = require("jszip");

function canonicalize(val) {
  if (val === null || typeof val !== "object") {
    return val;
  }
  if (Array.isArray(val)) {
    return val.map(canonicalize);
  }
  const sortedKeys = Object.keys(val).sort();
  const res = {};
  for (const key of sortedKeys) {
    if (val[key] !== undefined) {
      res[key] = canonicalize(val[key]);
    }
  }
  return res;
}

function stableStringify(obj) {
  if (obj === undefined || obj === null) return "";
  return JSON.stringify(canonicalize(JSON.parse(JSON.stringify(obj))));
}

/**
 * Validates a generated Weekly Export ZIP package against strict safety and completeness criteria.
 * 
 * @param {Buffer} zipBuffer 
 * @param {object} expectedManifest 
 * @param {object} [options] 
 * @returns {Promise<{passed: boolean, errors: string[], warnings: string[], docxCount: number}>}
 */
async function validateWeekExportZip(zipBuffer, expectedManifest, options = {}) {
  const errors = [];
  const warnings = [];
  let docxCount = 0;

  if (!zipBuffer || !Buffer.isBuffer(zipBuffer) || zipBuffer.length === 0) {
    return {
      passed: false,
      errors: ["EMPTY_OR_INVALID_ZIP_BUFFER: Buffer tệp ZIP rỗng hoặc không hợp lệ."],
      warnings,
      docxCount: 0
    };
  }

  let zip;
  try {
    zip = await JSZip.loadAsync(zipBuffer);
  } catch (err) {
    return {
      passed: false,
      errors: [`CORRUPT_ZIP_PACKAGE: Không thể giải nén file ZIP: ${err.message}`],
      warnings,
      docxCount: 0
    };
  }

  const entries = Object.keys(zip.files).filter(k => !zip.files[k].dir);
  const seenEntries = new Set();
  const docxEntries = [];

  for (const entryName of entries) {
    // 1. Check entry safety (no traversal, no backslashes, no drive letters, no control characters)
    if (entryName.includes("..") || entryName.startsWith("/") || entryName.startsWith("\\") || /^[a-zA-Z]:/.test(entryName) || /[\x00-\x1f\x7f]/.test(entryName)) {
      errors.push(`UNSAFE_ZIP_ENTRY: Tên tệp trong ZIP không an toàn: ${entryName}`);
    }

    // 2. Check duplicates
    if (seenEntries.has(entryName)) {
      errors.push(`DUPLICATE_ZIP_ENTRY: Tên tệp bị trùng lặp trong ZIP: ${entryName}`);
    }
    seenEntries.add(entryName);

    // 3. Reject forbidden files (secrets, temp files, databases)
    const lower = entryName.toLowerCase();
    if (lower.includes(".env") || lower.includes(".git") || lower.includes("id_rsa") || lower.endsWith(".db") || lower.includes("_tmp_")) {
      errors.push(`FORBIDDEN_FILE_IN_ZIP: Phát hiện tệp không được phép trong ZIP: ${entryName}`);
    }

    if (entryName.endsWith(".docx")) {
      docxEntries.push(entryName);
    }
  }

  docxCount = docxEntries.length;

  // 4. Embedded MANIFEST.json validation (Requirement 10 & 15)
  const manifestEntry = zip.file("MANIFEST.json");
  if (!manifestEntry) {
    errors.push("MANIFEST_MISSING: Tệp MANIFEST.json bị thiếu trong gói ZIP.");
  } else {
    let parsedManifest = null;
    try {
      const manifestText = await manifestEntry.async("text");
      parsedManifest = JSON.parse(manifestText);
    } catch (err) {
      errors.push(`MANIFEST_INVALID: MANIFEST.json trong ZIP không hợp lệ: ${err.message}`);
    }

    if (parsedManifest && expectedManifest) {
      const parsedCanonical = stableStringify(parsedManifest);
      const expectedCanonical = stableStringify(expectedManifest);
      if (parsedCanonical !== expectedCanonical) {
        errors.push("MANIFEST_MISMATCH: Nội dung MANIFEST.json không khớp với dữ liệu xuất dự kiến.");
      }
    }
  }

  // 5. Unexpected files rejection & manifest alignment (Requirement 11)
  if (expectedManifest) {
    const expectedItems = expectedManifest.items || [];
    const expectedEntrySet = new Set(["MANIFEST.json", ...expectedItems.map(it => it.zipEntryName)]);

    for (const entryName of entries) {
      if (!expectedEntrySet.has(entryName)) {
        errors.push(`UNEXPECTED_ZIP_ENTRY: Tệp không mong muốn trong ZIP: ${entryName}`);
      }
    }

    // Strict count check: expected items count must match exactly
    if (docxCount !== expectedItems.length) {
      errors.push(`EXPORT_COUNT_MISMATCH: Số lượng tệp Word trong ZIP (${docxCount}) không khớp với danh sách dự kiến (${expectedItems.length}).`);
    }

    // Verify all expected entry names are present in ZIP
    for (const item of expectedItems) {
      const entry = zip.file(item.zipEntryName);
      if (!entry) {
        errors.push(`MISSING_ZIP_ENTRY: Không tìm thấy tệp đã lên danh mục trong ZIP: ${item.zipEntryName}`);
      }
    }
  }

  // 5. Deep validation of each DOCX file inside the ZIP
  for (const docxName of docxEntries) {
    try {
      const docxBytes = await zip.file(docxName).async("nodebuffer");
      const docxZip = await JSZip.loadAsync(docxBytes);

      const hasContentTypes = Boolean(docxZip.file("[Content_Types].xml"));
      const hasDocumentXml = Boolean(docxZip.file("word/document.xml"));

      if (!hasContentTypes || !hasDocumentXml) {
        errors.push(`CORRUPT_DOCX_ENTRY: Tệp ${docxName} trong ZIP không phải là file DOCX OpenXML hợp lệ.`);
      }
    } catch (err) {
      errors.push(`UNREADABLE_DOCX_ENTRY: Không thể đọc file ${docxName} trong ZIP: ${err.message}`);
    }
  }

  const passed = errors.length === 0;

  return {
    passed,
    errors,
    warnings,
    docxCount
  };
}

module.exports = {
  validateWeekExportZip
};
