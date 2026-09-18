"use strict";

const crypto = require("crypto");
const path = require("path");
const { slugifyVietnamese } = require("../utils");
const { WEEK_WORD_EXPORT_VERSION } = require("./constants");

function sha256(buf) {
  return crypto.createHash("sha256").update(buf).digest("hex");
}

function mapDaySlug(dayOfWeek) {
  if (!dayOfWeek) return "Ngay";
  const s = String(dayOfWeek).toLowerCase().trim();
  if (s.includes("2") || s.includes("hai")) return "ThuHai";
  if (s.includes("3") || s.includes("ba")) return "ThuBa";
  if (s.includes("4") || s.includes("tư") || s.includes("tu")) return "ThuTu";
  if (s.includes("5") || s.includes("năm") || s.includes("nam")) return "ThuNam";
  if (s.includes("6") || s.includes("sáu") || s.includes("sau")) return "ThuSau";
  if (s.includes("7") || s.includes("bảy") || s.includes("bay")) return "ThuBay";
  if (s.includes("nhật") || s.includes("nhat")) return "ChuNhat";
  return slugifyVietnamese(dayOfWeek).replace(/[^a-zA-Z0-9]/g, "");
}

/**
 * Sanitizes a ZIP entry name to strictly prevent directory traversal attacks.
 * Rejects/removes .. , leading slashes, drive letters, and backslashes.
 */
function sanitizeZipEntryName(entryPath) {
  let cleaned = String(entryPath || "")
    .replace(/\\/g, "/")
    .replace(/^[a-zA-Z]:/, "") // remove drive letter e.g. C:
    .replace(/^\/+/, "");     // remove leading slashes

  // Split and normalize segments, removing any '..' or '.'
  const segments = cleaned.split("/").filter(s => s && s !== "." && s !== "..");
  return segments.join("/");
}

/**
 * Generates human-readable, deterministic, collision-free DOCX entry names.
 * 
 * @param {Array<object>} items 
 * @param {number|string} weekNumber 
 * @returns {Map<string, string>} scheduleItemId -> zipEntryName
 */
function generateZipEntryNames(items, weekNumber) {
  let rootFolder;
  if (weekNumber !== undefined && weekNumber !== null && String(weekNumber).trim() !== "") {
    rootFolder = `Giao_an_Tuan_${String(weekNumber).padStart(2, "0")}`;
  } else {
    rootFolder = "Giao_an_Tuan_Chua-xac-dinh";
  }
  const nameMap = new Map();
  const seenNames = new Set();

  let seq = 1;
  for (const item of items) {
    const seqStr = String(seq).padStart(2, "0");
    const dayStr = mapDaySlug(item.dayOfWeek);
    const periodStr = `Tiet${item.periodNumber || 1}`;
    const subStr = slugifyVietnamese(item.subject || "MonHoc").replace(/[^a-zA-Z0-9]/g, "");
    const titleStr = slugifyVietnamese(item.lessonTitle || "BaiHoc").slice(0, 30).replace(/[^a-zA-Z0-9-]/g, "");
    const partStr = item.lessonPart ? `_${slugifyVietnamese(item.lessonPart).replace(/[^a-zA-Z0-9]/g, "")}` : "";

    let fileName = `${seqStr}_${dayStr}_${periodStr}_${subStr}_${titleStr}${partStr}.docx`;
    let fullEntry = sanitizeZipEntryName(`${rootFolder}/${fileName}`);

    // Collision avoidance: if duplicate filename exists, append short item ID
    if (seenNames.has(fullEntry)) {
      const shortId = (item.scheduleItemId || String(seq)).slice(-6).replace(/[^a-zA-Z0-9]/g, "");
      fileName = `${seqStr}_${dayStr}_${periodStr}_${subStr}_${titleStr}${partStr}_${shortId}.docx`;
      fullEntry = sanitizeZipEntryName(`${rootFolder}/${fileName}`);
    }

    seenNames.add(fullEntry);
    nameMap.set(item.scheduleItemId, fullEntry);
    seq++;
  }

  return nameMap;
}

/**
 * Builds the canonical public export manifest without server physical paths.
 * 
 * @param {object} params
 * @param {object} params.schedule
 * @param {Array<object>} params.exportedItems
 * @param {Array<object>} [params.skippedItems]
 * @param {Array<object>} [params.blockedItems]
 * @param {boolean} [params.isPartial=false]
 * @param {string} [params.readinessSnapshotHash=null]
 * @param {Array<object>} [params.readinessSnapshot=null]
 * @returns {object}
 */
function buildWeekExportManifest({
  schedule,
  exportedItems,
  skippedItems = [],
  blockedItems = [],
  isPartial = false,
  readinessSnapshotHash = null,
  readinessSnapshot = null
}) {
  const rawWeek = schedule.week_number !== undefined ? schedule.week_number : schedule.weekNumber;
  const weekNum = (rawWeek !== undefined && rawWeek !== null && String(rawWeek).trim() !== "") ? Number(rawWeek) : null;
  const createdAt = new Date().toISOString();

  const manifest = {
    schemaVersion: "week-word-export-v1",
    exportVersion: WEEK_WORD_EXPORT_VERSION,
    scheduleId: schedule.id,
    weekNumber: weekNum,
    startDate: schedule.start_date || schedule.startDate || null,
    endDate: schedule.end_date || schedule.endDate || null,
    createdAt,
    isPartial: Boolean(isPartial),
    readinessSnapshotHash: readinessSnapshotHash || null,
    readinessSnapshot: readinessSnapshot || null,
    summary: {
      totalItems: exportedItems.length + skippedItems.length + blockedItems.length,
      exportedCount: exportedItems.length,
      skippedCount: skippedItems.length,
      blockedCount: blockedItems.length
    },
    items: exportedItems.map(item => ({
      scheduleItemId: item.scheduleItemId,
      subject: item.subject,
      lessonTitle: item.lessonTitle,
      lessonPart: item.lessonPart || null,
      date: item.date || null,
      periodNumber: item.periodNumber || 1,
      dayOfWeek: item.dayOfWeek || null,
      generatedPlanId: item.generatedPlanId,
      planHash: item.planHash,
      renderedWordHash: item.renderedWordHash,
      rendererVersion: item.rendererVersion || "1.1.0",
      templateId: item.templateId,
      templateFileHash: item.templateFileHash,
      zipEntryName: item.zipEntryName
    }))
  };

  if (isPartial) {
    manifest.skipped = skippedItems.map(s => ({
      scheduleItemId: s.scheduleItemId,
      subject: s.subject,
      lessonTitle: s.lessonTitle,
      status: s.status || "SKIPPED_SPECIALIST"
    }));
    manifest.blocked = blockedItems.map(b => ({
      scheduleItemId: b.scheduleItemId,
      subject: b.subject,
      lessonTitle: b.lessonTitle,
      status: b.status,
      blockers: b.blockers
    }));
  }

  return manifest;
}

module.exports = {
  sha256,
  mapDaySlug,
  sanitizeZipEntryName,
  generateZipEntryNames,
  buildWeekExportManifest
};
