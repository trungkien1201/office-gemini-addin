"use strict";

const {
  WEEK_WORD_EXPORT_VERSION,
  ITEM_STATES,
  ITEM_STATUS_LABELS,
  getVietnameseDayOrder
} = require("./constants");

const {
  buildWeekExportReadiness
} = require("./weekExportReadiness");

const {
  sha256,
  mapDaySlug,
  sanitizeZipEntryName,
  generateZipEntryNames,
  buildWeekExportManifest
} = require("./weekExportManifest");

const {
  validateWeekExportZip
} = require("./weekExportQa");

const {
  computeScheduleSnapshotHash,
  checkWeekExportFreshness
} = require("./weekExportFreshness");

const {
  renderMissingScheduleDocx,
  exportWeekWordZip
} = require("./weekWordExporter");

const {
  WEEK_EXPORT_V2_VERSION,
  createBuiltinLessonPlanDocxV2,
  renderWeekRunItemDocx,
  buildWeekSummaryDocx,
  buildInspectionReportHtml,
  packageWeekRunZip
} = require("./weekExporterV2");

module.exports = {
  WEEK_WORD_EXPORT_VERSION,
  ITEM_STATES,
  ITEM_STATUS_LABELS,
  getVietnameseDayOrder,
  buildWeekExportReadiness,
  sha256,
  mapDaySlug,
  sanitizeZipEntryName,
  generateZipEntryNames,
  buildWeekExportManifest,
  validateWeekExportZip,
  computeScheduleSnapshotHash,
  checkWeekExportFreshness,
  renderMissingScheduleDocx,
  exportWeekWordZip,
  WEEK_EXPORT_V2_VERSION,
  createBuiltinLessonPlanDocxV2,
  renderWeekRunItemDocx,
  buildWeekSummaryDocx,
  buildInspectionReportHtml,
  packageWeekRunZip
};

