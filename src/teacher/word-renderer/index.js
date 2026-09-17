"use strict";

const {
  escapeXml,
  unescapeXml,
  formatTextForOoxmlRun,
  extractRunsFromParagraph,
  replacePlaceholdersInParagraph,
  replaceSemanticLabelsInParagraph
} = require("./ooxmlTextWriter");

const {
  isSignatureRow,
  extractCellTemplates,
  createParagraphsXml,
  parseRowCells,
  generateActivityRowXml,
  renderActivityTableInDocumentXml
} = require("./ooxmlTableRenderer");

const {
  formatRequirementsText,
  formatMaterialsText,
  buildPlaceholderDictionary,
  normalizeActivities,
  editDocumentXml
} = require("./ooxmlDocumentEditor");

const {
  validateRenderedDocx,
  sha256
} = require("./wordRenderQa");

const {
  checkRenderedDocxFreshness
} = require("./wordRenderFreshness");

const {
  WORD_RENDERER_VERSION
} = require("./constants");

const {
  renderGeneratedLessonPlanDocx
} = require("./wordTemplateRenderer");

module.exports = {
  WORD_RENDERER_VERSION,
  renderGeneratedLessonPlanDocx,
  validateRenderedDocx,
  checkRenderedDocxFreshness,
  editDocumentXml,
  renderActivityTableInDocumentXml,
  replacePlaceholdersInParagraph,
  replaceSemanticLabelsInParagraph,
  escapeXml,
  unescapeXml,
  formatTextForOoxmlRun,
  extractRunsFromParagraph,
  isSignatureRow,
  extractCellTemplates,
  createParagraphsXml,
  parseRowCells,
  generateActivityRowXml,
  formatRequirementsText,
  formatMaterialsText,
  buildPlaceholderDictionary,
  normalizeActivities,
  sha256
};
