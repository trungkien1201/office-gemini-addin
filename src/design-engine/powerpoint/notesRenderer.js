"use strict";

function formatPresenterNotes(notes, metadata = {}) {
  let clean = String(notes || "").trim();
  const parts = [];

  if (metadata.sourcePage) {
    parts.push(`[SGK Trang ${metadata.sourcePage}]`);
  }

  if (clean) {
    parts.push(clean);
  }

  return parts.join("\n\n");
}

module.exports = {
  formatPresenterNotes
};
