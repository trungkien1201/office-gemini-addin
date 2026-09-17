"use strict";

/**
 * Escapes special XML characters to prevent malformed OOXML.
 * @param {any} val 
 * @returns {string}
 */
function escapeXml(val) {
  if (val === null || val === undefined) return "";
  const str = String(val);
  return str
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&apos;");
}

/**
 * Unescapes basic XML entities.
 * @param {string} str 
 * @returns {string}
 */
function unescapeXml(str) {
  if (!str) return "";
  return str
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&gt;/g, ">")
    .replace(/&lt;/g, "<")
    .replace(/&amp;/g, "&");
}

/**
 * Converts newlines in text to OOXML <w:br/> within <w:t>.
 * @param {string} text 
 * @returns {string}
 */
function formatTextForOoxmlRun(text) {
  const escaped = escapeXml(text);
  const parts = escaped.split(/\r?\n/);
  if (parts.length <= 1) {
    return escaped;
  }
  return parts.join('</w:t><w:br/><w:t xml:space="preserve">');
}

/**
 * Parses all <w:t> elements within a paragraph XML string.
 * @param {string} pXml 
 * @returns {Array<{fullMatch: string, attrs: string, text: string, startIndex: number, endIndex: number}>}
 */
function extractRunsFromParagraph(pXml) {
  const runs = [];
  const regex = /<w:t(\b[^>]*)?>([\s\S]*?)<\/w:t>/gi;
  let match;
  while ((match = regex.exec(pXml)) !== null) {
    runs.push({
      fullMatch: match[0],
      attrs: match[1] || "",
      text: unescapeXml(match[2] || ""),
      rawInner: match[2] || "",
      startIndex: match.index,
      endIndex: regex.lastIndex
    });
  }
  return runs;
}

/**
 * Replaces placeholders in a paragraph XML string, handling split runs across multiple <w:t>.
 * @param {string} pXml 
 * @param {Record<string, string>} placeholderMap 
 * @returns {string}
 */
function replacePlaceholdersInParagraph(pXml, placeholderMap) {
  if (!pXml || !placeholderMap || Object.keys(placeholderMap).length === 0) {
    return pXml;
  }

  let modifiedXml = pXml;
  let hasMatch = true;
  let safetyLoop = 0;

  while (hasMatch && safetyLoop < 50) {
    safetyLoop++;
    hasMatch = false;

    const runs = extractRunsFromParagraph(modifiedXml);
    if (runs.length === 0) break;

    const fullText = runs.map(r => r.text).join("");

    for (const [rawKey, rawVal] of Object.entries(placeholderMap)) {
      if (rawVal === undefined || rawVal === null) continue;
      const valStr = String(rawVal);

      const cleanKey = rawKey.replace(/^\{+|\}+$/g, "");
      const keyVariants = [
        `{{${cleanKey}}}`,
        `{${cleanKey}}`
      ];

      for (const variant of keyVariants) {
        const foundIdx = fullText.indexOf(variant);
        if (foundIdx === -1) continue;

        hasMatch = true;
        const targetLen = variant.length;
        const targetEnd = foundIdx + targetLen;

        let charCounter = 0;
        let startRunIdx = -1;
        let startOffsetInRun = 0;
        let endRunIdx = -1;
        let endOffsetInRun = 0;

        for (let i = 0; i < runs.length; i++) {
          const runLen = runs[i].text.length;
          const runStartChar = charCounter;
          const runEndChar = charCounter + runLen;

          if (startRunIdx === -1 && foundIdx >= runStartChar && foundIdx < runEndChar) {
            startRunIdx = i;
            startOffsetInRun = foundIdx - runStartChar;
          }
          if (targetEnd > runStartChar && targetEnd <= runEndChar) {
            endRunIdx = i;
            endOffsetInRun = targetEnd - runStartChar;
            break;
          }
          charCounter += runLen;
        }

        if (startRunIdx !== -1 && endRunIdx !== -1) {
          const formattedVal = formatTextForOoxmlRun(valStr);

          if (startRunIdx === endRunIdx) {
            const r = runs[startRunIdx];
            const before = escapeXml(r.text.substring(0, startOffsetInRun));
            const after = escapeXml(r.text.substring(endOffsetInRun));
            const newContent = `${before}${formattedVal}${after}`;
            const newTag = `<w:t xml:space="preserve">${newContent}</w:t>`;

            modifiedXml = modifiedXml.substring(0, r.startIndex) + newTag + modifiedXml.substring(r.endIndex);
          } else {
            const lastRun = runs[endRunIdx];
            const afterEnd = escapeXml(lastRun.text.substring(endOffsetInRun));
            const newLastTag = `<w:t xml:space="preserve">${afterEnd}</w:t>`;
            modifiedXml = modifiedXml.substring(0, lastRun.startIndex) + newLastTag + modifiedXml.substring(lastRun.endIndex);

            for (let k = endRunIdx - 1; k > startRunIdx; k--) {
              const midRun = runs[k];
              const emptyTag = `<w:t></w:t>`;
              modifiedXml = modifiedXml.substring(0, midRun.startIndex) + emptyTag + modifiedXml.substring(midRun.endIndex);
            }

            const firstRun = runs[startRunIdx];
            const beforeStart = escapeXml(firstRun.text.substring(0, startOffsetInRun));
            const newFirstContent = `${beforeStart}${formattedVal}`;
            const newFirstTag = `<w:t xml:space="preserve">${newFirstContent}</w:t>`;
            modifiedXml = modifiedXml.substring(0, firstRun.startIndex) + newFirstTag + modifiedXml.substring(firstRun.endIndex);
          }

          break;
        }
      }

      if (hasMatch) break;
    }
  }

  return modifiedXml;
}

/**
 * Replaces content after semantic labels (e.g. "Tên bài dạy: ...", "Môn: ...")
 * when explicit placeholder tags are absent.
 * @param {string} pXml 
 * @param {Array<{patterns: RegExp[], value: string}>} labelReplacements 
 * @returns {string}
 */
function replaceSemanticLabelsInParagraph(pXml, labelReplacements) {
  if (!pXml || !labelReplacements || labelReplacements.length === 0) {
    return pXml;
  }

  let modifiedXml = pXml;

  for (const { patterns, value } of labelReplacements) {
    if (value === undefined || value === null || value === "") continue;

    const runs = extractRunsFromParagraph(modifiedXml);
    if (runs.length === 0) continue;

    const fullText = runs.map(r => r.text).join("");

    for (const pattern of patterns) {
      const match = pattern.exec(fullText);
      if (!match) continue;

      const prefixEndIdx = match.index + match[0].length;
      
      const afterText = fullText.substring(prefixEndIdx);
      const nextFieldMatch = /(\t{1,}|\s{3,})(?=[A-ZĐÀÁẢÃẠĂẮẰẲẴẶÂẤẦẨẪẬÊẾỀỂỄỆÔỐỒỔỖỘƠỚỜỞỠỢƯỨỪỬỮỰ][a-zàáảãạăắằẳẵặâấầẩẫậêếềểễệôốồổỗộơớờởỡợưứừửữự]+\s*:)/i.exec(afterText);
      
      const valEndIdx = nextFieldMatch ? prefixEndIdx + nextFieldMatch.index : fullText.length;

      let charCounter = 0;
      let startRunIdx = -1;
      let startOffsetInRun = 0;
      let endRunIdx = -1;
      let endOffsetInRun = 0;

      for (let i = 0; i < runs.length; i++) {
        const runLen = runs[i].text.length;
        const runStartChar = charCounter;
        const runEndChar = charCounter + runLen;

        if (startRunIdx === -1 && prefixEndIdx >= runStartChar && prefixEndIdx <= runEndChar) {
          startRunIdx = i;
          startOffsetInRun = prefixEndIdx - runStartChar;
        }
        if (valEndIdx >= runStartChar && valEndIdx <= runEndChar) {
          endRunIdx = i;
          endOffsetInRun = valEndIdx - runStartChar;
          break;
        }
        charCounter += runLen;
      }

      if (startRunIdx !== -1 && endRunIdx !== -1) {
        const beforeRaw = runs[startRunIdx].text.substring(0, startOffsetInRun);
        const needsLeadingSpace = beforeRaw.length > 0 && !beforeRaw.endsWith(" ") && !beforeRaw.endsWith("\t");
        const formattedVal = formatTextForOoxmlRun((needsLeadingSpace ? " " : "") + String(value).trim());

        if (startRunIdx === endRunIdx) {
          const r = runs[startRunIdx];
          const before = escapeXml(r.text.substring(0, startOffsetInRun));
          const after = escapeXml(r.text.substring(endOffsetInRun));
          const newContent = `${before}${formattedVal}${after}`;
          const newTag = `<w:t xml:space="preserve">${newContent}</w:t>`;
          modifiedXml = modifiedXml.substring(0, r.startIndex) + newTag + modifiedXml.substring(r.endIndex);
        } else {
          const lastRun = runs[endRunIdx];
          const afterEnd = escapeXml(lastRun.text.substring(endOffsetInRun));
          const newLastTag = `<w:t xml:space="preserve">${afterEnd}</w:t>`;
          modifiedXml = modifiedXml.substring(0, lastRun.startIndex) + newLastTag + modifiedXml.substring(lastRun.endIndex);

          for (let k = endRunIdx - 1; k > startRunIdx; k--) {
            const midRun = runs[k];
            const emptyTag = `<w:t></w:t>`;
            modifiedXml = modifiedXml.substring(0, midRun.startIndex) + emptyTag + modifiedXml.substring(midRun.endIndex);
          }

          const firstRun = runs[startRunIdx];
          const beforeStart = escapeXml(firstRun.text.substring(0, startOffsetInRun));
          const newFirstContent = `${beforeStart}${formattedVal}`;
          const newFirstTag = `<w:t xml:space="preserve">${newFirstContent}</w:t>`;
          modifiedXml = modifiedXml.substring(0, firstRun.startIndex) + newFirstTag + modifiedXml.substring(firstRun.endIndex);
        }
        break;
      }
    }
  }

  return modifiedXml;
}

module.exports = {
  escapeXml,
  unescapeXml,
  formatTextForOoxmlRun,
  extractRunsFromParagraph,
  replacePlaceholdersInParagraph,
  replaceSemanticLabelsInParagraph
};
