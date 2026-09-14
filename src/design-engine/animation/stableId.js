"use strict";

/**
 * Stable ID Generator for PowerPoint Morph transitions (Section XX)
 * Shapes with matching names beginning with "!!" automatically Morph across consecutive slides.
 */
function getStableId({ semanticRole, conceptId, objectKey } = {}) {
  const role = String(semanticRole || "obj").toLowerCase().replace(/[^a-z0-9]/g, "");
  const concept = conceptId ? String(conceptId).toLowerCase().trim().replace(/[^a-z0-9]/g, "") : "";
  const key = objectKey ? String(objectKey).toLowerCase().trim().replace(/[^a-z0-9]/g, "") : "";

  const parts = [role];
  if (concept) parts.push(concept);
  if (key && key !== concept) parts.push(key);

  const identifier = parts.join("-");
  return `!!${identifier}`;
}

module.exports = {
  getStableId
};
