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
  // Strip markdown formatting symbols
  norm = norm.replace(/[*#`_~]/g, " ");
  // Remove redundant punctuation and whitespace
  norm = norm.replace(/[\s\-_:,.]+/g, " ");
  // Strip leading "bài 1", "bai 01", etc.
  norm = norm.replace(/^bài\s*\d+\s*[:\-.]?\s*/i, "");
  norm = norm.replace(/^bai\s*\d+\s*[:\-.]?\s*/i, "");
  // Collapse intra-digit spacing (e.g. "1 000" -> "1000")
  norm = norm.replace(/(\d)\s+(\d)/g, "$1$2");
  return norm.trim();
}

/**
 * Extracts lesson part (e.g. T1, T2, Tiết 1) and base title from a combined schedule string.
 * Example: "Bài 1: Ngày gặp lại (T2)" -> { title: "Bài 1: Ngày gặp lại", lessonPart: "T2" }
 */
function extractLessonPartAndTitle(rawTitle) {
  if (!rawTitle || typeof rawTitle !== "string") {
    return { title: "", lessonPart: "" };
  }
  let str = rawTitle.trim();
  let lessonPart = "";

  // Check trailing parenthesized period: (T1), (Tiết 1), (T 2)
  const parenMatch = str.match(/\(\s*(?:tiết|tiet|t)?\s*(\d+)\s*\)\s*$/i);
  if (parenMatch) {
    lessonPart = "T" + parseInt(parenMatch[1], 10);
    str = str.slice(0, parenMatch.index).trim();
  } else {
    // Check trailing dash/period: - T1, - Tiết 1, : T2
    const dashMatch = str.match(/[\-–—:]\s*(?:tiết|tiet|t)\s*(\d+)\s*$/i);
    if (dashMatch) {
      lessonPart = "T" + parseInt(dashMatch[1], 10);
      str = str.slice(0, dashMatch.index).trim();
    }
  }

  // Remove trailing colon or dash if left over
  str = str.replace(/[\-–—:]\s*$/, "").trim();

  return {
    title: str,
    cleanTitle: str,
    lessonPart: lessonPart || null
  };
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

  // Exact number or "Lớp 3"
  const exactMatch = scope.match(/^(?:lớp|lop|khối|khoi)?\s*(\d+)$/);
  if (exactMatch) {
    return Number(exactMatch[1]) === grade;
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
 * Calculates grade specificity score for template ranking:
 * 4: Exact grade match (e.g. grade_scope = "3" hoặc "Lớp 3")
 * 3: Explicit numeric range (e.g. "1-5", "1-3")
 * 2: Educational level (e.g. "Tiểu học", "THCS")
 * 1: All / global / empty (e.g. "all", "*", "")
 * 0: Does not apply to target grade
 */
function getTemplateGradeSpecificity(gradeScope, targetGrade) {
  if (!templateAppliesToGrade(gradeScope, targetGrade)) return 0;
  if (!gradeScope || gradeScope === "all" || gradeScope === "*") return 1;

  const scope = String(gradeScope).trim().toLowerCase();
  if (/^(?:lớp|lop|khối|khoi)?\s*\d+$/.test(scope)) {
    return 4; // Exact single grade match
  }
  if (/^\d+\s*[-..]\s*\d+$/.test(scope)) {
    return 3; // Explicit range
  }
  if (scope === "tiểu học" || scope === "tieu hoc" || scope === "primary" ||
      scope === "thcs" || scope === "secondary" || scope === "thpt" || scope === "high") {
    return 2; // Educational level
  }
  return 1;
}

/**
 * Returns human-readable resolution type for template matching
 */
function getTemplateResolutionType(specificity, template) {
  if (!template) return "none";
  const isGeneral = Boolean(
    (template.subject && (template.subject.toLowerCase().includes("chung") || template.subject === "general")) ||
    (template.name && template.name.toLowerCase().includes("chung"))
  );
  if (isGeneral) return "general";
  if (specificity === 4) return "exact-grade";
  if (specificity === 3) return "range";
  if (specificity === 2) return "education-level";
  if (specificity === 1) return "all";
  return "none";
}

/**
 * Validates a slug against ^[a-z0-9]+(?:-[a-z0-9]+)*$
 */
function isValidSlug(slug) {
  if (!slug || typeof slug !== "string") return false;
  return /^[a-z0-9]+(?:-[a-z0-9]+)*$/.test(slug);
}

/**
 * Normalizes subject names across various schedule notation aliases to canonical names.
 */
function normalizeSubjectName(rawSubject) {
  if (!rawSubject || typeof rawSubject !== "string") return "";
  const s = rawSubject.trim().replace(/\s+/g, " ");

  // Tiếng Việt family (bao gồm Tiếng Việt( TC), T.Việt-TC, T.Việt -TC, Tăng cường Tiếng Việt, Tiếng Việt tăng cường, etc.)
  if (/^(?:(?:tiếng việt|t\.?\s*việt|tieng viet)(?:\s*\(.*?\)|[\s\-–—]+(?:tc|tăng cường).*?|[\s\-–—].*?)?|(?:tc|tăng cường|tang cuong)\s*(?:tiếng việt|t\.?\s*việt|tieng viet).*?)$/i.test(s) || /^(?:luyện từ và câu|tập đọc|chính tả|kể chuyện)$/i.test(s)) {
    return "Tiếng Việt";
  }
  // Toán family (bao gồm Toán (TC-AI), Toán(TC), Toán - TC, Tăng cường Toán, Toán tăng cường, etc.)
  if (/^(?:(?:toán|toan)(?:\s*\(.*?\)|[\s\-–—]+(?:tc|tăng cường|ai).*?|[\s\-–—].*?)?|(?:tc|tăng cường|tang cuong)\s*(?:toán|toan).*?)$/i.test(s)) {
    return "Toán";
  }
  // Tự nhiên và Xã hội family (bao gồm TNXH, Tự nhiên và Xã hội, Tự nhiên & Xã hội, Tự nhiên xã hội, etc.)
  if (/^(?:tnxh|tự nhiên\s*(?:và|&)?\s*xã hội|tu nhien\s*(?:va|&)?\s*xa hoi)(?:\s*\(.*?\)|[\s\-–—].*?)?$/i.test(s)) {
    return "Tự nhiên và Xã hội";
  }
  // Hoạt động trải nghiệm family
  if (/^(?:hđtn|hdtn|hoạt động trải nghiệm|hoat dong trai nghiem)(?:\s*\(.*?\)|[\s\-–—].*?)?$/i.test(s)) {
    return "Hoạt động trải nghiệm";
  }
  // Đạo đức
  if (/^(?:đạo đức|dao duc)(?:\s*\(.*?\)|[\s\-–—].*?)?$/i.test(s)) {
    return "Đạo đức";
  }
  // Công nghệ
  if (/^(?:công nghệ|cong nghe)$/i.test(s)) {
    return "Công nghệ";
  }
  // Tin học
  if (/^(?:tin học|tin hoc)$/i.test(s)) {
    return "Tin học";
  }
  // Mĩ thuật
  if (/^(?:mĩ thuật|mỹ thuật|mi thuat|my thuat)$/i.test(s)) {
    return "Mĩ thuật";
  }
  // Âm nhạc
  if (/^(?:âm nhạc|am nhac)$/i.test(s)) {
    return "Âm nhạc";
  }
  // Giáo dục thể chất
  if (/^(?:gdtc\*?|giáo dục thể chất|giao duc the chat)$/i.test(s)) {
    return "Giáo dục thể chất";
  }
  // Tiếng Anh
  if (/^(?:tiếng anh|tieng anh|english)$/i.test(s)) {
    return "Tiếng Anh";
  }
  // Lịch sử và Địa lí
  if (/^(?:ls&đl|ls&dl|lịch sử và địa lí|lịch sử & địa lí|lich su va dia li)$/i.test(s)) {
    return "Lịch sử và Địa lí";
  }
  // Khoa học
  if (/^(?:khoa học|khoa hoc)$/i.test(s)) {
    return "Khoa học";
  }

  return s;
}
/**
 * Determines whether a subject or template label represents a reinforcement (tăng cường) subject.
 * Distinguishes core subjects from reinforcement variants like "Toán (TC)", "T.Việt-TC",
 * "Tăng cường Toán", "Mẫu giáo án tiếng việt tăng cường".
 * Safely excludes GDTC (Giáo dục thể chất).
 *
 * @param {string} subject 
 * @returns {boolean}
 */
function isReinforcementSubject(subject) {
  if (!subject || typeof subject !== "string") return false;
  const s = subject.trim().toLowerCase();
  if (!s) return false;

  // Exclude GDTC (Giáo dục thể chất)
  if (/^gdtc\*?$/i.test(s) || s === "giáo dục thể chất" || s === "giao duc the chat") {
    return false;
  }

  return (
    /\btc\b/i.test(s) ||
    /tăng\s*cường/i.test(s) ||
    /tang\s*cuong/i.test(s) ||
    /\(tc\b/i.test(s) ||
    /-tc\b/i.test(s) ||
    /_tc\b/i.test(s)
  );
}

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

/**
 * Safe text normalization for textbook pages.
 * - Unicode NFC normalization
 * - Replaces non-breaking spaces (\u00a0) with regular spaces
 * - Normalizes line endings (\r\n -> \n)
 * - Collapses excessive horizontal whitespace
 * - Trims leading and trailing whitespace
 */
function normalizeTextbookPageText(text) {
  if (!text || typeof text !== "string") return "";
  let norm = text.normalize("NFC");
  // Replace non-breaking space and other unicode space variants
  norm = norm.replace(/[\u00a0\u1680\u2000-\u200a\u202f\u205f\u3000]/g, " ");
  // Normalize line endings
  norm = norm.replace(/\r\n/g, "\n").replace(/\r/g, "\n");
  // Collapse excessive horizontal spaces on each line
  norm = norm.split("\n").map(line => line.replace(/[ \t]+/g, " ").trim()).join("\n");
  // Collapse more than 2 consecutive newlines to 2
  norm = norm.replace(/\n{3,}/g, "\n\n");
  return norm.trim();
}

/**
 * Safely formats FTS search snippet for UI display, preventing XSS.
 * 1. Escapes HTML from the snippet (including any malicious injected tags in PDF).
 * 2. Replaces safe match markers [[H]] and [[/H]] with <mark> and </mark>.
 */
function formatSafeSearchSnippet(snippet) {
  if (!snippet || typeof snippet !== "string") return "";
  const escaped = escapeHtml(snippet);
  return escaped
    .replace(/\[\[H\]\]/g, "<mark>")
    .replace(/\[\[\/H\]\]/g, "</mark>");
}

/**
 * Verifies that candidatePath is strictly inside parentDir (or identical to parentDir).
 * Prevents path prefix confusion (e.g. /app/storage-evil vs /app/storage)
 * and directory traversal attacks.
 */
function isPathInside(parentDir, candidatePath) {
  if (!parentDir || !candidatePath) return false;
  const absParent = path.resolve(parentDir);
  const absCandidate = path.resolve(candidatePath);
  const rel = path.relative(absParent, absCandidate);
  if (rel === "") return true;
  return !rel.startsWith("..") && !path.isAbsolute(rel);
}

/**
 * Normalizes spacing around arithmetic operators (+, =, ×, ÷, and -, −, x in equations
 * or one-sided spaced expressions) without altering dates, ranges, labels, decimals,
 * phone prefixes (+84), or IDs (OBJ-1, ACT-1).
 */
function normalizeMathOperatorSpacing(text) {
  if (!text || typeof text !== "string") return text || "";
  const dates = [];
  let marker = "__DATE_TOKEN_";
  while (text.includes(marker)) {
    marker += "_";
  }
  const masked = text.replace(
    /(?<![\d-])(?:\d{4}-(?:0[1-9]|1[0-2])-(?:0[1-9]|[12]\d|3[01])|(?:0[1-9]|[12]\d|3[01])-(?:0[1-9]|1[0-2])-\d{4})(?![\d-])/g,
    (match) => {
      const idx = dates.length;
      dates.push(match);
      return `${marker}${idx}__`;
    }
  );
  const normalized = masked
    .replace(/(\d|\))\s*([+=×÷])\s*(?=\d|\()/g, "$1 $2 ")
    .replace(/(\d|\))\s*([-−x])\s*(?=(?:\(\s*)*\d+(?:\s*\))*(?:\s*[+\-−×÷x]\s*(?:\(\s*)*\d+(?:\s*\))*)*\s*=)/g, "$1 $2 ")
    .replace(/(\d)\s+([-−x])(?=\d)/g, "$1 $2 ")
    .replace(/(\d)([-−])\s+(?=\d)/g, "$1 $2 ");
  if (dates.length === 0) return normalized;
  return normalized.replace(new RegExp(`${marker}(\\d+)__`, "g"), (_, idx) => dates[Number(idx)]);
}

/**
 * Normalizes lesson plan text content:
 * - Unicode NFC normalization
 * - Replaces Unicode whitespace variants with regular spaces
 * - Normalizes line endings (\r\n, \r -> \n)
 * - Trims each line, removes blank lines, preserves dot lines (>= 10 dots)
 * - Collapses repeated horizontal spaces/tabs and normalizes math operator spacing
 */
function normalizeLessonContentText(text) {
  if (!text || typeof text !== "string") return "";
  let norm = text.normalize("NFC");
  norm = norm.replace(/[\u00a0\u1680\u2000-\u200a\u202f\u205f\u3000]/g, " ");
  norm = norm.replace(/\r\n/g, "\n").replace(/\r/g, "\n");
  const lines = norm
    .split("\n")
    .map(line => {
      const trimmed = line.trim();
      if (!trimmed) return "";
      if (/^\.{10,}$/.test(trimmed)) return trimmed;
      return normalizeMathOperatorSpacing(trimmed.replace(/[ \t]{2,}/g, " "));
    })
    .filter(Boolean);
  return lines.join("\n");
}

module.exports = {
  normalizePeriodLabel,
  normalizeLessonTitle,
  extractLessonPartAndTitle,
  templateAppliesToGrade,
  getTemplateGradeSpecificity,
  getTemplateResolutionType,
  slugifyVietnamese,
  isValidSlug,
  normalizeSubjectName,
  isReinforcementSubject,
  sanitizeUploadFilename,
  validateFileSignature,
  getTextbookStatusPresentation,
  normalizeTextbookPageText,
  normalizeMathOperatorSpacing,
  normalizeLessonContentText,
  escapeHtml,
  escapeAttribute,
  formatSafeSearchSnippet,
  isPathInside
};
