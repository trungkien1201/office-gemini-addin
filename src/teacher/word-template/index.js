"use strict";

const {
  readDocxPackage,
  inventoryDocxPackage,
  computeBufferHash,
  validateZipMagic,
  MAX_DOCX_BUFFER_SIZE,
  MAX_DOCUMENT_XML_SIZE,
  MAX_XML_PART_SIZE,
  MAX_TOTAL_XML_UNCOMPRESSED_BYTES,
  MAX_ZIP_ENTRIES
} = require("./docxPackageReader");

const {
  decodeXmlText,
  extractAttr,
  detectTemplateStructure
} = require("./templateStructureDetector");

const {
  MAX_ACTIVITY_HEADER_SCAN_ROWS,
  TEACHER_KEYWORDS,
  STUDENT_KEYWORDS,
  PHASE_KEYWORDS,
  PRODUCT_KEYWORDS,
  SIGNATURE_KEYWORDS,
  scoreTables,
  validateManualOverrides,
  mapTemplateComponents
} = require("./templateMappingEngine");

const {
  validateTemplateAnalysis
} = require("./templateAnalyzerQa");

const {
  WORD_TEMPLATE_ANALYZER_VERSION,
  WORD_TEMPLATE_ANALYSIS_SCHEMA_VERSION,
  analyzeWordTemplate,
  isTemplateAnalysisStale
} = require("./wordTemplateAnalyzer");

module.exports = {
  // Constants
  WORD_TEMPLATE_ANALYZER_VERSION,
  WORD_TEMPLATE_ANALYSIS_SCHEMA_VERSION,
  MAX_DOCX_BUFFER_SIZE,
  MAX_DOCUMENT_XML_SIZE,
  MAX_XML_PART_SIZE,
  MAX_TOTAL_XML_UNCOMPRESSED_BYTES,
  MAX_ZIP_ENTRIES,
  MAX_ACTIVITY_HEADER_SCAN_ROWS,
  TEACHER_KEYWORDS,
  STUDENT_KEYWORDS,
  PHASE_KEYWORDS,
  PRODUCT_KEYWORDS,
  SIGNATURE_KEYWORDS,

  // Package & IO
  readDocxPackage,
  inventoryDocxPackage,
  computeBufferHash,
  validateZipMagic,

  // Structure & Detection
  decodeXmlText,
  extractAttr,
  detectTemplateStructure,

  // Mapping Engine
  scoreTables,
  validateManualOverrides,
  mapTemplateComponents,

  // QA & Orchestrator
  validateTemplateAnalysis,
  analyzeWordTemplate,
  isTemplateAnalysisStale
};
