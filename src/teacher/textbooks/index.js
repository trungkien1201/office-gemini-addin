"use strict";

const { TextbookIndexStatus, VALID_STATUSES, VALID_TRANSITIONS } = require("./status");
const { validatePdf, extractPageText } = require("./textbookPdfExtractor");
const { shouldUseOcr, ocrPage, setOcrProvider, getOcrProvider } = require("./textbookOcr");
const { renderPageToImage } = require("./textbookPageRenderer");
const { TextbookIndexQA } = require("./textbookIndexQa");
const { TextbookIndexer, INDEXER_VERSION, activeIndexingLocks } = require("./textbookIndexer");

module.exports = {
  TextbookIndexStatus,
  VALID_STATUSES,
  VALID_TRANSITIONS,
  validatePdf,
  extractPageText,
  shouldUseOcr,
  ocrPage,
  setOcrProvider,
  getOcrProvider,
  renderPageToImage,
  TextbookIndexQA,
  TextbookIndexer,
  INDEXER_VERSION,
  activeIndexingLocks
};
