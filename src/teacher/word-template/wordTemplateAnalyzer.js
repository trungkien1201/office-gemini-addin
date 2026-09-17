"use strict";

const { readDocxPackage, computeBufferHash, inventoryDocxPackage } = require("./docxPackageReader");
const { detectTemplateStructure } = require("./templateStructureDetector");
const { mapTemplateComponents, scoreTables } = require("./templateMappingEngine");
const { validateTemplateAnalysis } = require("./templateAnalyzerQa");

const WORD_TEMPLATE_ANALYZER_VERSION = "1.1.0";
const WORD_TEMPLATE_ANALYSIS_SCHEMA_VERSION = "word-template-analysis-v1";

/**
 * Checks if an existing analysis is stale against a new/current DOCX buffer.
 * Section 17 & 18.
 */
function isTemplateAnalysisStale(existingAnalysis, currentBuffer, options = {}) {
  if (!existingAnalysis || !existingAnalysis.template || !existingAnalysis.template.fileHash) {
    return { isStale: true, reason: "TEMPLATE_ANALYSIS_MISSING" };
  }
  if (options.fileMissing || currentBuffer === null) {
    return { isStale: true, reason: "TEMPLATE_FILE_MISSING" };
  }
  if (!currentBuffer || !Buffer.isBuffer(currentBuffer)) {
    return { isStale: true, reason: "CURRENT_BUFFER_INVALID" };
  }
  const currentHash = computeBufferHash(currentBuffer);
  if (existingAnalysis.template.fileHash !== currentHash) {
    return {
      isStale: true,
      reason: "TEMPLATE_ANALYSIS_STALE",
      existingFileHash: existingAnalysis.template.fileHash,
      currentFileHash: currentHash
    };
  }
  if (existingAnalysis.analyzerVersion !== WORD_TEMPLATE_ANALYZER_VERSION) {
    return {
      isStale: true,
      reason: "ANALYZER_VERSION_CHANGED",
      analysisVersion: existingAnalysis.analyzerVersion,
      currentVersion: WORD_TEMPLATE_ANALYZER_VERSION
    };
  }
  return { isStale: false, reason: null };
}

/**
 * Analyzes a Word DOCX template buffer and returns a canonical WordTemplateAnalysisV1 model.
 * Guarantees original buffer immutability.
 */
async function analyzeWordTemplate(buffer, options = {}) {
  if (!buffer || !Buffer.isBuffer(buffer)) {
    const error = new Error("Tệp Word (.docx) không hợp lệ hoặc không có dữ liệu buffer.");
    error.code = "INVALID_DOCX";
    throw error;
  }

  // Pre-analysis hash for immutability verification
  const preHash = computeBufferHash(buffer);

  // 1. Read package
  const pkg = await readDocxPackage(buffer, options);

  // 2. Detect structure
  const structure = detectTemplateStructure(pkg);

  // 3. Map components
  const mapped = mapTemplateComponents(structure, options.manualOverrides);

  // 4. QA Validation
  const qa = validateTemplateAnalysis({
    paragraphs: structure.paragraphs,
    tables: structure.tables,
    mappings: mapped.mappings,
    scoredTables: mapped.scoredTables
  });

  // Post-analysis hash check
  const postHash = computeBufferHash(buffer);
  if (preHash !== postHash) {
    const err = new Error("Lỗi vi phạm bất biến hệ thống: buffer tệp gốc đã bị chỉnh sửa trong quá trình phân tích.");
    err.code = "BUFFER_MUTATION_ERROR";
    throw err;
  }

  const analysis = {
    schemaVersion: WORD_TEMPLATE_ANALYSIS_SCHEMA_VERSION,
    analyzerVersion: WORD_TEMPLATE_ANALYZER_VERSION,
    template: {
      templateId: options.templateId || null,
      filename: options.filename || null,
      fileHash: pkg.fileHash,
      fileSizeBytes: pkg.fileSizeBytes
    },
    document: structure.document,
    headers: structure.detailedHeaders || pkg.headers.map(h => ({ name: h.name })),
    footers: structure.detailedFooters || pkg.footers.map(f => ({ name: f.name })),
    themes: pkg.themes.map(t => ({ name: t.name })),
    media: pkg.media,
    headings: structure.headings,
    paragraphs: structure.paragraphs,
    tables: structure.tables,
    detectedSections: structure.detectedSections,
    detectedTags: structure.detectedTags,
    mappings: mapped.mappings,
    confidence: mapped.confidence,
    scoredTables: mapped.scoredTables,
    warnings: qa.warnings,
    fatalErrors: qa.fatalErrors,
    needsReview: qa.needsReview,
    analyzedAt: new Date().toISOString()
  };

  return analysis;
}

module.exports = {
  WORD_TEMPLATE_ANALYZER_VERSION,
  WORD_TEMPLATE_ANALYSIS_SCHEMA_VERSION,
  isTemplateAnalysisStale,
  analyzeWordTemplate,
  inventoryDocxPackage,
  computeBufferHash
};
