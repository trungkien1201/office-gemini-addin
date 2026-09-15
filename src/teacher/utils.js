"use strict";

const path = require("path");

/**
 * Normalizes period labels such as "T1", "(T1)", "Tiết 1", "Tiết1", "T 1" -> "T1".
 * Returns empty string if no period indicator found.
 */
function normalizePeriodLabel(value) {
  if (!value || typeof value !== "string") return "";
  const cleaned = value.trim();
  const match = cleaned.match(/(?:(?:tiết|tiet|t)\s*|^)(\d+)(?:\s*\))?$/i) ||
                cleaned.match(/\(\s*(?:tiết|tiet|t)?\s*(\d+)\s*\)/i);
  if (match && match[1]) {
    return "T" + parseInt(match[1], 10);
  }
  return "";
}

/**
 * Normalizes lesson titles for canonical matching while preserving original for display.
 * - Converts to lowercase
 * - Trims whitespace
 * - Unicode NFC normalization
 * - Collapses repeated whitespace
 * - Normalizes punctuation
 * - Strips leading "Bài X:", "Bài 0X -", etc.
 */
function normalizeLessonTitle(title) {
  if (!title || typeof title !== "string") return "";
  let norm = title.normalize("NFC").toLowerCase().trim();
  // Remove redundant punctuation and whitespace
  norm = norm.replace(/[\s\-_:]+/g, " ");
  // Strip leading "bài 1", "bai 01", etc.
  norm = norm.replace(/^bài\s*\d+\s*[:\-.]?\s*/i, "");
  norm = norm.replace(/^bai\s*\d+\s*[:\-.]?\s*/i, "");
  return norm.trim();
}

/**
 * Determines whether a template's grade scope matches a given target grade.
 * Supported gradeScope values:
 * - "all" or "" -> matches any grade
 * - "Tiểu học" or "tieu-hoc" -> matches grades 1 to 5
 * - "THCS" -> matches grades 6 to 9
 * - "THPT" -> matches grades 10 to 12
 * - Exact numbers: "3"
 * - Ranges: "1-5", "1-3"
 */
function templateAppliesToGrade(gradeScope, targetGrade) {
  if (!gradeScope || gradeScope === "all" || gradeScope === "*") return true;
  const grade = Number(targetGrade);
  if (isNaN(grade)) return false;

  const scope = String(gradeScope).trim().toLowerCase();
  if (scope === "tiểu học" || scope === "tieu hoc" || scope === "primary") {
    return grade >= 1 && grade <= 5;
  }
  if (scope === "thcs" || scope === "secondary") {
    return grade >= 6 && grade <= 9;
  }
  if (scope === "thpt" || scope === "high") {
    return grade >= 10 && grade <= 12;
  }

  // Exact number
  if (/^\d+$/.test(scope)) {
    return Number(scope) === grade;
  }

  // Range: "1-5" or "1..5"
  const rangeMatch = scope.match(/^(\d+)\s*[-..]\s*(\d+)$/);
  if (rangeMatch) {
    const min = Number(rangeMatch[1]);
    const max = Number(rangeMatch[2]);
    return grade >= min && grade <= max;
  }

  return false;
}

/**
 * Generates a deterministic, URL/filesystem-safe slug from Vietnamese text.
 * E.g. "Tiếng Việt" -> "tieng-viet"
 *      "Tự nhiên và Xã hội" -> "tu-nhien-va-xa-hoi"
 */
function slugifyVietnamese(text) {
  if (!text || typeof text !== "string") return "general";
  let str = text.normalize("NFD").replace(/[\u0300-\u036f]/g, "");
  str = str.replace(/[đĐ]/g, "d");
  str = str.toLowerCase().trim();
  str = str.replace(/[^a-z0-9]+/g, "-");
  str = str.replace(/^-+|-+$/g, "");
  return str || "general";
}

/**
 * Sanitizes upload filenames to prevent directory traversal and illegal characters.
 * - Extracts basename only
 * - Strips ../, ..\, null bytes, and control characters
 * - Normalizes unicode
 * - Validates expected extension
 */
function sanitizeUploadFilename(filename, allowedExtensions = []) {
  if (!filename || typeof filename !== "string") {
    throw new Error("Tên tệp không hợp lệ.");
  }
  // Strip null bytes and control chars
  let clean = filename.replace(/[\x00-\x1f\x7f]/g, "");
  // Take basename only (stripping directory traversal attempts)
  clean = path.basename(clean.replace(/\\/g, "/"));
  // Remove leading dots or redundant dots
  clean = clean.replace(/^\.+/, "");
  // Normalize unicode
  clean = clean.normalize("NFC");

  if (!clean || clean.length === 0) {
    throw new Error("Tên tệp rỗng sau khi chuẩn hóa.");
  }

  // Limit filename length (max 120 chars)
  if (clean.length > 120) {
    const ext = path.extname(clean);
    clean = clean.slice(0, 120 - ext.length) + ext;
  }

  // Validate extension if specified
  if (allowedExtensions && allowedExtensions.length > 0) {
    const ext = path.extname(clean).toLowerCase();
    const valid = allowedExtensions.some(e => (e.startsWith(".") ? e.toLowerCase() : "." + e.toLowerCase()) === ext);
    if (!valid) {
      throw new Error(`Định dạng tệp không được phép (${ext}). Chỉ chấp nhận: ${allowedExtensions.join(", ")}`);
    }
  }

  return clean;
}

/**
 * Validates file header / magic bytes for PDF and DOCX.
 */
function validateFileSignature(buffer, expectedType) {
  if (!Buffer.isBuffer(buffer) || buffer.length < 4) {
    return false;
  }
  if (expectedType === "pdf") {
    // PDF magic bytes: %PDF
    return buffer.slice(0, 4).toString("ascii") === "%PDF";
  }
  if (expectedType === "docx" || expectedType === "zip") {
    // PK\x03\x04
    return buffer[0] === 0x50 && buffer[1] === 0x4b && buffer[2] === 0x03 && buffer[3] === 0x04;
  }
  return true;
}

/**
 * Returns human-readable label and CSS badge class for textbook indexing status.
 * Never maps unknown to success!
 */
function getTextbookStatusPresentation(status) {
  switch (status) {
    case "pending":
      return { label: "⏳ Chờ xử lý", className: "badge-status badge-pending", isIndexed: false };
    case "uploaded":
      return { label: "📥 Đã tải, chưa index", className: "badge-status badge-uploaded", isIndexed: false };
    case "indexing":
      return { label: "🔄 Đang index", className: "badge-status badge-warning", isIndexed: false };
    case "indexed":
      return { label: "✅ Đã index", className: "badge-status badge-success", isIndexed: true };
    case "error":
      return { label: "❌ Lỗi", className: "badge-status badge-danger", isIndexed: false };
    default:
      return { label: "⚠ Không xác định", className: "badge-status badge-unknown", isIndexed: false };
  }
}

/**
 * Escapes characters for safe inclusion in HTML body text.
 */
function escapeHtml(str) {
  if (str === null || str === undefined) return "";
  return String(str)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;");
}

/**
 * Escapes characters for safe inclusion in HTML attribute values.
 */
function escapeAttribute(str) {
  if (str === null || str === undefined) return "";
  return String(str)
    .replace(/&/g, "&amp;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#39;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;");
}

module.exports = {
  normalizePeriodLabel,
  normalizeLessonTitle,
  templateAppliesToGrade,
  slugifyVietnamese,
  sanitizeUploadFilename,
  validateFileSignature,
  getTextbookStatusPresentation,
  escapeHtml,
  escapeAttribute
};
