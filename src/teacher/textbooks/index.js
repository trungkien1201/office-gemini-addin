"use strict";

const { TextbookIndexStatus, VALID_STATUSES, VALID_TRANSITIONS } = require("./status");
const { validatePdf, extractPageText, destroyPdfDoc } = require("./textbookPdfExtractor");
const { shouldUseOcr, ocrPage, setOcrProvider, getOcrProvider, hasOcrProvider } = require("./textbookOcr");
const { renderPageToImage } = require("./textbookPageRenderer");
const { TextbookIndexQA, DEFAULT_QA_THRESHOLDS } = require("./textbookIndexQa");
const { TextbookIndexer, INDEXER_VERSION, activeIndexingLocks } = require("./textbookIndexer");
const { GeminiVisionOcrProvider, getProductionTextbookOcrProvider } = require("./providers/geminiVisionOcrProvider");

module.exports = {
  TextbookIndexStatus,
  VALID_STATUSES,
  VALID_TRANSITIONS,
  validatePdf,
  extractPageText,
  destroyPdfDoc,
  shouldUseOcr,
  ocrPage,
  setOcrProvider,
  getOcrProvider,
  hasOcrProvider,
  renderPageToImage,
  TextbookIndexQA,
  DEFAULT_QA_THRESHOLDS,
  TextbookIndexer,
  INDEXER_VERSION,
  activeIndexingLocks,
  GeminiVisionOcrProvider,
  getProductionTextbookOcrProvider
};
