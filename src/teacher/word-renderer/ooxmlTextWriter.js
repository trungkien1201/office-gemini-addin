"use strict";

const { normalizeLessonContentText, normalizeMathOperatorSpacing } = require("../utils");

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
  const regex = /<w:t(?=[>\s])(\s(?:[^>"'/]|"[^"]*"|'[^']*'|\/(?!>))*)?>([\s\S]*?)<\/w:t\s*>/gi;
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

    const sortedEntries = Object.entries(placeholderMap).sort((a, b) => b[0].length - a[0].length);
    for (const [rawKey, rawVal] of sortedEntries) {
      if (rawVal === undefined || rawVal === null) continue;
      let valStr = String(rawVal);

      let keyVariants = [];
      if (rawKey.includes("[") || rawKey.includes("]")) {
        keyVariants = [rawKey, rawKey.toLowerCase(), rawKey.toUpperCase()];
      } else {
        const cleanKey = rawKey.replace(/^\{+|\}+$/g, "");
        keyVariants = [
          `{{${cleanKey}}}`,
          `{${cleanKey}}`
        ];
        if (cleanKey === "ten_bai") {
          keyVariants.push(
            "[Tên bài/chủ đề]", "[Tên bài dạy]", "[Tên bài học]", "[Tên bài]",
            "[tên bài/chủ đề]", "[tên bài dạy]", "[tên bài học]", "[tên bài]",
            "[TÊN BÀI/CHỦ ĐỀ]", "[TÊN BÀI DẠY]", "[TÊN BÀI HỌC]", "[TÊN BÀI]",
            "[Chủ đề]", "[chủ đề]", "[CHỦ ĐỀ]",
            "[Tên chủ đề]", "[tên chủ đề]", "[TÊN CHỦ ĐỀ]",
            "[Tên chủ điểm/chủ đề]", "[tên chủ điểm/chủ đề]", "[TÊN CHỦ ĐIỂM/CHỦ ĐỀ]",
            "[Tên chủ điểm]", "[tên chủ điểm]", "[TÊN CHỦ ĐIỂM]",
            "[Tên bài luyện tập]", "[tên bài luyện tập]", "[TÊN BÀI LUYỆN TẬP]",
            "[Nội dung bài dạy]", "[nội dung bài dạy]", "[NỘI DUNG BÀI DẠY]"
          );
        } else if (cleanKey === "mon") {
          keyVariants.push("[Môn]", "[môn]", "[Môn học]", "[môn học]", "[MÔN]", "[MÔN HỌC]");
        } else if (cleanKey === "lop") {
          keyVariants.push("[Lớp]", "[lớp]", "[Khối]", "[khối]", "[LỚP]", "[KHỐI]");
        } else if (cleanKey === "thoi_luong") {
          keyVariants.push("[Thời lượng]", "[thời lượng]", "[THỜI LƯỢNG]");
        } else if (cleanKey === "ngay_day") {
          keyVariants.push("[Ngày dạy]", "[ngày dạy]", "[NGÀY DẠY]");
        }
      }
      keyVariants = Array.from(new Set(keyVariants));

      for (const variant of keyVariants) {
        let foundIdx = fullText.indexOf(variant);
        let targetLen = variant.length;

        // Flexible whitespace match if exact match not found
        if (foundIdx === -1 && variant.startsWith("[") && variant.endsWith("]")) {
          const innerEsc = variant.slice(1, -1).replace(/[.*+?^${}()|[\]\\]/g, "\\$&").replace(/\s+/g, "\\s*");
          const flexRegex = new RegExp("\\[\\s*" + innerEsc + "\\s*\\]", "i");
          const flexMatch = flexRegex.exec(fullText);
          if (flexMatch) {
            foundIdx = flexMatch.index;
            targetLen = flexMatch[0].length;
          }
        }

        if (foundIdx === -1) continue;

        hasMatch = true;
        const targetEnd = foundIdx + targetLen;

        // If preceding text has a prefix like "LUYỆN ĐỌC:", "HĐTCĐ:", "BÀI:", avoid repeating it
        let effectiveVal = valStr;
        const textBefore = fullText.substring(0, foundIdx);
        const prefixMatch = textBefore.match(/(?:LUYỆN\s*ĐỌC|LUYỆN\s*TẬP|LUYỆN\s*TỪ\s*VÀ\s*CÂU|VIẾT|NGHE\s*-\s*VIẾT|HĐTCĐ|SINH\s*HOẠT\s*LỚP|BÀI(?:\s*HỌC|\s*DẠY)?)\s*[:：]\s*$/i);
        if (prefixMatch) {
          effectiveVal = effectiveVal.replace(/^(?:Luyện\s*đọc|Luyện\s*tập|Luyện\s*từ\s*và\s*câu|Viết|Nghe\s*-\s*viết|HĐTCĐ|Sinh\s*hoạt\s*lớp|Bài(?:\s*học|\s*dạy)?)\s*[:：\-]?\s*/i, "").trim();
        }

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
          const formattedVal = formatTextForOoxmlRun(effectiveVal);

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

const OPEN_TAG_ATTRS = '(?:\\s(?:[^>"\'/]|"[^"]*"|\'[^\']*\'|\\/(?!>))*)?';

/**
 * Helper to find byte ranges for enclosing XML blocks (e.g. w:tbl or w:sdt)
 */
function findEnclosingRanges(documentXml, openTag, closeTag) {
  if (!documentXml || typeof documentXml !== "string" || !openTag || !closeTag) {
    return [];
  }
  const ranges = [];
  const escapedOpen = openTag.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
  const escapedClose = closeTag.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
  const openRegex = new RegExp(`<${escapedOpen}${OPEN_TAG_ATTRS}>`, "g");
  const closeRegex = new RegExp(`</${escapedClose}\\s*>`, "g");

  const events = [];
  let m;
  while ((m = openRegex.exec(documentXml)) !== null) {
    events.push({ pos: m.index, endPos: m.index + m[0].length, type: "open" });
  }
  while ((m = closeRegex.exec(documentXml)) !== null) {
    events.push({ pos: m.index, endPos: m.index + m[0].length, type: "close" });
  }
  events.sort((a, b) => a.pos - b.pos);

  const stack = [];
  let rootIndex = 0;
  for (const ev of events) {
    if (ev.type === "open") {
      stack.push(ev);
    } else if (ev.type === "close" && stack.length > 0) {
      const openEv = stack.pop();
      if (stack.length === 0) {
        ranges.push({
          index: rootIndex++,
          start: openEv.pos,
          end: ev.endPos
        });
      }
    }
  }
  return ranges;
}

/**
 * Parses all <w:p> elements across document.xml using the exact same counting model as TemplateStructureDetector,
 * enhanced with structural classification (insideTable, tableIndex, insideContentControl, directBodyParagraph).
 * @param {string} documentXml 
 * @returns {Array<{index: number, startIndex: number, endIndex: number, rawXml: string, innerXml: string, text: string, insideTable: boolean, tableIndex: number|null, insideContentControl: boolean, directBodyParagraph: boolean}>}
 */
function parseDocumentParagraphs(documentXml) {
  if (!documentXml) return [];
  const tblRanges = findEnclosingRanges(documentXml, "w:tbl", "w:tbl");
  const sdtRanges = findEnclosingRanges(documentXml, "w:sdt", "w:sdt");

  const paragraphs = [];
  const openParagraphs = extractOpenParagraphsSafely(documentXml);
  for (const p of openParagraphs) {
    const rawXml = p.rawXml;
    const innerXml = p.innerXml;
    const textSource = /<(?:w:txbxContent|w:drawing|w:pict|w:object|mc:AlternateContent)(?=[/>\s])/i.test(innerXml)
      ? maskOpaqueContainers(innerXml).masked
      : innerXml;

    let text = "";
    const tRegex = /<w:t(?:\s(?:[^>"'/]|"[^"]*"|'[^']*'|\/(?!>))*)?>([^<]*)<\/w:t\s*>/g;
    let tMatch;
    while ((tMatch = tRegex.exec(textSource)) !== null) {
      text += unescapeXml(tMatch[1]);
    }

    const pStart = p.startIndex;
    const pEnd = p.endIndex;

    const matchedTbl = tblRanges.find(r => pStart >= r.start && pEnd <= r.end);
    const insideTable = Boolean(matchedTbl);
    const tableIndex = matchedTbl ? matchedTbl.index : null;

    const insideContentControl = Boolean(sdtRanges.find(r => pStart >= r.start && pEnd <= r.end));
    const directBodyParagraph = (!insideTable && !insideContentControl);

    paragraphs.push({
      index: p.index,
      startIndex: pStart,
      endIndex: pEnd,
      rawXml,
      innerXml,
      text: text.trim(),
      insideTable,
      tableIndex,
      insideContentControl,
      directBodyParagraph
    });
  }
  return paragraphs;
}

/**
 * Locates a paragraph in document.xml by its 0-indexed position as counted by TemplateStructureDetector.
 * @param {string} documentXml 
 * @param {number} targetIndex 
 * @returns {{index: number, startIndex: number, endIndex: number, rawXml: string, innerXml: string, text: string}|null}
 */
function locateDocumentParagraphByAnalysisIndex(documentXml, targetIndex) {
  if (targetIndex === undefined || targetIndex === null || targetIndex < 0) return null;
  const paras = parseDocumentParagraphs(documentXml);
  return paras[targetIndex] || null;
}

/**
 * Contextually replaces bracket placeholders like Tiết [...], (T[...]), and BÀI [...]
 * in a paragraph using schedule item and placeholder metadata.
 */
function replaceContextualPlaceholdersInParagraph(pXml, scheduleItem = {}, placeholders = {}) {
  if (!pXml) return pXml;
  let modifiedXml = pXml;

  // 1. Check for Tiết [...]
  const period = scheduleItem.period_number || scheduleItem.periodNumber || scheduleItem.schedule_period || scheduleItem.schedulePeriod || placeholders.tiet || "";
  if (period) {
    const periodMap = {
      "Tiết [...]": `TIẾT ${period}:`,
      "tiết [...]": `TIẾT ${period}:`,
      "TIẾT [...]": `TIẾT ${period}:`,
      "Tiết: [...]": `TIẾT ${period}:`,
      "tiết: [...]": `TIẾT ${period}:`,
      "TIẾT: [...]": `TIẾT ${period}:`,
      "Tiết [...]:": `TIẾT ${period}:`,
      "tiết [...]:": `tiết ${period}:`,
      "TIẾT [...]:": `TIẾT ${period}:`,
      "Tiết [...] .": `TIẾT ${period}:`,
      "Tiết [...].": `TIẾT ${period}:`,
      "Tiết: [...].": `TIẾT ${period}:`,
      "Tiết: [...] :": `TIẾT ${period}:`,
      "Tiết [...]-": `TIẾT ${period}:`,
      "TIẾT [...]-": `TIẾT ${period}:`
    };
    modifiedXml = replacePlaceholdersInParagraph(modifiedXml, periodMap);
    modifiedXml = modifiedXml.replace(/TIẾT\s*(\d+|\[\.\.\.\])::/g, 'TIẾT $1:');
  }

  // 2. Check for (T[...])
  const part = scheduleItem.lesson_part || scheduleItem.lessonPart || placeholders.phan_bai || "";
  let partNum = "";
  if (part) {
    const m = String(part).match(/\d+/);
    if (m) partNum = m[0];
  }
  if (partNum) {
    const partMap = {
      "(T[...])": `(T${partNum})`,
      "(t[...])": `(T${partNum})`,
      "T[...]": `T${partNum}`,
      "t[...]": `T${partNum}`
    };
    modifiedXml = replacePlaceholdersInParagraph(modifiedXml, partMap);
  }

  // 3. Check for BÀI [...]
  let lessonNum = scheduleItem.lesson_number || scheduleItem.lessonNumber || "";
  if (!lessonNum) {
    const title = scheduleItem.lesson_title || scheduleItem.lessonTitle || placeholders.ten_bai || "";
    const m = String(title).match(/bài\s*(\d+)/i);
    if (m) lessonNum = m[1];
  }
  if (lessonNum) {
    const lessonMap = {
      "BÀI [...]": `BÀI ${lessonNum}`,
      "Bài [...]": `BÀI ${lessonNum}`,
      "bài [...]": `BÀI ${lessonNum}`,
      "BÀI [..]": `BÀI ${lessonNum}`,
      "Bài [..]": `BÀI ${lessonNum}`
    };
    modifiedXml = replacePlaceholdersInParagraph(modifiedXml, lessonMap);
  }

  // 4. Check for CHỦ ĐỀ [...] / CHỦ ĐIỂM [...]
  const topicMatch = String(scheduleItem.lesson_title || scheduleItem.lessonTitle || placeholders.ten_bai || "").match(/chủ\s*(?:đề|điểm)\s*(\d+)/i);
  if (topicMatch) {
    const topicNum = topicMatch[1];
    const topicMap = {
      "CHỦ ĐỀ [...]": `CHỦ ĐỀ ${topicNum}`,
      "Chủ đề [...]": `CHỦ ĐỀ ${topicNum}`,
      "CHỦ ĐIỂM [...]": `CHỦ ĐIỂM ${topicNum}`,
      "Chủ điểm [...]": `CHỦ ĐIỂM ${topicNum}`
    };
    modifiedXml = replacePlaceholdersInParagraph(modifiedXml, topicMap);
  }

  return modifiedXml;
}

const WS_CHAR_CLASS = "[ \\t\\u00a0\\u1680\\u2000-\\u200a\\u202f\\u205f\\u3000]";
const LEADING_WS_REGEX = new RegExp(`^${WS_CHAR_CLASS}+`);
const TRAILING_WS_REGEX = new RegExp(`${WS_CHAR_CLASS}+$`);
const MULTI_WS_REGEX = new RegExp(`${WS_CHAR_CLASS}{2,}`, "g");
const DOTTED_LINE_REGEX = /^\s*\.{10,}\s*$/;
const OPAQUE_CONTAINER_TAGS = [
  "mc:AlternateContent",
  "w:drawing",
  "w:pict",
  "w:object",
  "w:txbxContent"
];
const BR_TAG_REGEX = /<w:br(?=[/>\s])(?:\s(?:[^>"'/]|"[^"]*"|'[^']*'|\/(?!>))*)?(?:\/>|>\s*<\/w:br\s*>)/gi;

/**
 * Finds outermost balanced XML elements for a tag name using depth counting,
 * skipping self-closing tags and respecting quoted attributes.
 * @param {string} xml
 * @param {string} tagName
 * @returns {Array<{index: number, startIndex: number, endIndex: number, openTag: string, attrs: string, closeTag: string, innerXml: string, fullMatch: string, rawXml: string}>}
 */
function findOuterBalancedElements(xml, tagName) {
  if (!xml || typeof xml !== "string" || !tagName) return [];
  const escapedTag = tagName.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
  const tagRegex = new RegExp(
    `<(\\/?)(${escapedTag})(?=[/>\\s])((?:\\s(?:[^>"'/]|"[^"]*"|'[^']*'|\\/(?!>))*)?)(\\/?)>`,
    "gi"
  );

  const elements = [];
  const stack = [];
  let m;
  let index = 0;

  while ((m = tagRegex.exec(xml)) !== null) {
    const isClosing = m[1] === "/";
    const attrs = m[3] || "";
    const isSelfClosing = !isClosing && m[4] === "/";

    if (isSelfClosing) {
      continue;
    }

    if (!isClosing) {
      stack.push({
        startIndex: m.index,
        openTagEnd: tagRegex.lastIndex,
        openTag: m[0],
        attrs
      });
    } else if (stack.length > 0) {
      const openInfo = stack.pop();
      if (stack.length === 0) {
        const endIndex = tagRegex.lastIndex;
        const innerXml = xml.slice(openInfo.openTagEnd, m.index);
        const fullMatch = xml.slice(openInfo.startIndex, endIndex);
        elements.push({
          index: index++,
          startIndex: openInfo.startIndex,
          endIndex,
          openTag: openInfo.openTag,
          attrs: openInfo.attrs,
          closeTag: m[0],
          innerXml,
          fullMatch,
          rawXml: fullMatch
        });
      }
    }
  }

  return elements;
}

/**
 * Replaces outermost balanced XML elements for a given tag name.
 * @param {string} xml
 * @param {string} tagName
 * @param {(fullMatch: string, info: object) => string|undefined} replacer
 * @returns {string}
 */
function replaceOuterBalancedElements(xml, tagName, replacer) {
  if (!xml || typeof xml !== "string" || typeof replacer !== "function") {
    return xml || "";
  }
  const elements = findOuterBalancedElements(xml, tagName);
  if (elements.length === 0) return xml;

  let out = "";
  let cursor = 0;
  for (const el of elements) {
    out += xml.slice(cursor, el.startIndex);
    const replacement = replacer(el.fullMatch, el);
    out += replacement === undefined ? el.fullMatch : String(replacement);
    cursor = el.endIndex;
  }
  out += xml.slice(cursor);
  return out;
}

/**
 * Extracts outermost open/close <w:p>...</w:p> elements using depth counting,
 * ignoring self-closing <w:p .../> tags and nested <w:p> elements inside textboxes.
 * @param {string} xml
 * @returns {Array<{index: number, startIndex: number, endIndex: number, openTag: string, attrs: string, closeTag: string, innerXml: string, fullMatch: string, rawXml: string}>}
 */
function extractOpenParagraphsSafely(xml) {
  return findOuterBalancedElements(xml, "w:p");
}

/**
 * Iterates and optionally transforms each outermost <w:p>...</w:p> safely using depth counting.
 * Skips self-closing <w:p .../> and preserves nested <w:p> inside <w:txbxContent>.
 * @param {string} xml
 * @param {(pXml: string, info: object) => string|undefined} callback
 * @returns {string}
 */
function forEachOuterParagraphSafely(xml, callback) {
  return replaceOuterBalancedElements(xml, "w:p", callback);
}

/**
 * Temporarily masks opaque nested-paragraph containers (<w:drawing>, <w:pict>, <w:txbxContent>, etc.)
 * so outer paragraph/run operations never inspect or corrupt inner textbox XML.
 * @param {string} xml
 * @returns {{masked: string, blocks: Array<{token: string, content: string}>}}
 */
function maskOpaqueContainers(xml) {
  if (!xml || typeof xml !== "string") {
    return { masked: xml || "", blocks: [] };
  }
  const tagPattern = OPAQUE_CONTAINER_TAGS
    .map(t => t.replace(/[.*+?^${}()|[\]\\]/g, "\\$&"))
    .join("|");
  const regex = new RegExp(
    `<(\\/?)(${tagPattern})(?=[/>\\s])((?:\\s(?:[^>"'/]|"[^"]*"|'[^']*'|\\/(?!>))*)?)(\\/?)>`,
    "gi"
  );

  const ranges = [];
  const stack = [];
  let m;
  while ((m = regex.exec(xml)) !== null) {
    const isClosing = m[1] === "/";
    const tagName = m[2].toLowerCase();
    const isSelfClosing = !isClosing && m[4] === "/";
    if (isSelfClosing) continue;

    if (!isClosing) {
      stack.push({ tagName, startIndex: m.index });
    } else if (stack.length > 0) {
      let matchIdx = -1;
      for (let i = stack.length - 1; i >= 0; i--) {
        if (stack[i].tagName === tagName) {
          matchIdx = i;
          break;
        }
      }
      if (matchIdx !== -1) {
        const opened = stack[matchIdx];
        stack.length = matchIdx;
        if (stack.length === 0) {
          ranges.push({ start: opened.startIndex, end: regex.lastIndex });
        }
      }
    }
  }

  if (ranges.length === 0) {
    return { masked: xml, blocks: [] };
  }

  let prefix = "__ooxml_opaque_";
  while (xml.includes(prefix)) {
    prefix += "x_";
  }

  const blocks = [];
  let masked = "";
  let cursor = 0;
  for (let i = 0; i < ranges.length; i++) {
    const r = ranges[i];
    masked += xml.slice(cursor, r.start);
    const token = `<${prefix}${i}/>`;
    blocks.push({ token, content: xml.slice(r.start, r.end) });
    masked += token;
    cursor = r.end;
  }
  masked += xml.slice(cursor);
  return { masked, blocks };
}

/**
 * Restores opaque container placeholders back to their original XML blocks.
 * @param {string} xml
 * @param {Array<{token: string, content: string}>} blocks
 * @returns {string}
 */
function unmaskOpaqueContainers(xml, blocks) {
  if (!xml || !blocks || blocks.length === 0) return xml || "";
  let out = xml;
  for (const b of blocks) {
    out = out.split(b.token).join(b.content);
  }
  return out;
}

/**
 * Normalizes justified/distributed paragraph alignment (`both`, `distribute`) to `left`
 * while preserving `center`, `right`, and other alignments.
 * @param {string} pXml
 * @returns {string}
 */
function normalizeParagraphAlignmentLeftXml(pXml) {
  if (!pXml || typeof pXml !== "string") return pXml || "";
  const { masked, blocks } = maskOpaqueContainers(pXml);
  const updated = masked
    .replace(/<w:jc\s+(?:[^>"'/]|"[^"]*"|'[^']*'|\/(?!>))*?w:val=["'](?:both|distribute)["'](?:[^>"'/]|"[^"]*"|'[^']*'|\/(?!>))*?>\s*<\/w:jc\s*>/gi, '<w:jc w:val="left"/>')
    .replace(/<w:jc\s+(?:[^>"'/]|"[^"]*"|'[^']*'|\/(?!>))*?w:val=["'](?:both|distribute)["'](?:[^>"'/]|"[^"]*"|'[^']*'|\/(?!>))*?\/?>/gi, '<w:jc w:val="left"/>');
  return unmaskOpaqueContainers(updated, blocks);
}

/**
 * Checks whether a <w:br ...> tag represents a soft line break (not page/column break).
 * @param {string} brTag
 * @returns {boolean}
 */
function isSoftBreakTag(brTag) {
  const typeMatch = brTag.match(/\bw:type\s*=\s*["']([^"']*)["']/i);
  if (!typeMatch) return true;
  return typeMatch[1].toLowerCase() === "textwrapping";
}

/**
 * Splits a single <w:r>...</w:r> element across soft <w:br> breaks while preserving <w:rPr>.
 * @param {string} runXml
 * @returns {Array<Array<string>>}
 */
function splitSingleRunOnSoftBreaks(runXml) {
  const { masked, blocks } = maskOpaqueContainers(runXml);
  const rMatch = masked.match(
    /^<w:r((?:\s(?:[^>"'/]|"[^"]*"|'[^']*'|\/(?!>))*)?)>([\s\S]*)<\/w:r\s*>$/i
  );
  if (!rMatch) return [[runXml]];

  const rAttrs = rMatch[1] || "";
  const rInner = rMatch[2] || "";

  const rPrMatch = rInner.match(
    /^\s*(<w:rPr(?=[/>\s])(?:\s(?:[^>"'/]|"[^"]*"|'[^']*'|\/(?!>))*)?(?:\/>|>[\s\S]*?<\/w:rPr\s*>))/i
  );
  const rPr = rPrMatch ? rPrMatch[1] : "";
  const rContent = rPrMatch ? rInner.slice(rPrMatch[0].length) : rInner;

  const brRegex = new RegExp(BR_TAG_REGEX.source, "gi");
  const breakRanges = [];
  let m;
  while ((m = brRegex.exec(rContent)) !== null) {
    if (isSoftBreakTag(m[0])) {
      breakRanges.push({ start: m.index, end: brRegex.lastIndex });
    }
  }

  if (breakRanges.length === 0) {
    return [[runXml]];
  }

  const lines = [];
  let cursor = 0;
  for (const br of breakRanges) {
    const seg = rContent.slice(cursor, br.start);
    lines.push(
      seg.trim()
        ? [unmaskOpaqueContainers(`<w:r${rAttrs}>${rPr}${seg}</w:r>`, blocks)]
        : []
    );
    cursor = br.end;
  }
  const tail = rContent.slice(cursor);
  lines.push(
    tail.trim()
      ? [unmaskOpaqueContainers(`<w:r${rAttrs}>${rPr}${tail}</w:r>`, blocks)]
      : []
  );
  return lines;
}

/**
 * Splits paragraph inner body XML (after <w:pPr>) into line chunk arrays on soft breaks,
 * using depth-aware scanning and ignoring self-closing <w:r/>, <w:hyperlink/>, <w:ins/>.
 * @param {string} xml
 * @returns {Array<Array<string>>}
 */
function splitBodyOnSoftBreaks(xml) {
  if (!xml) return [[]];

  const { masked, blocks } = maskOpaqueContainers(xml);
  const lines = [[]];
  const tokenRegex = /<(\/?)(w:r|w:hyperlink|w:ins|w:br)(?=[/>\s])((?:\s(?:[^>"'/]|"[^"]*"|'[^']*'|\/(?!>))*)?)(\/?)>/gi;
  const stack = [];
  let cursor = 0;
  let m;

  while ((m = tokenRegex.exec(masked)) !== null) {
    const isClosing = m[1] === "/";
    const tagName = m[2].toLowerCase();
    const isSelfClosing = !isClosing && m[4] === "/";

    if (stack.length === 0) {
      if (isClosing) {
        continue;
      }

      if (tagName === "w:br" && isSelfClosing) {
        if (m.index > cursor) {
          const gap = masked.slice(cursor, m.index);
          if (gap) lines[lines.length - 1].push(gap);
        }
        if (isSoftBreakTag(m[0])) {
          lines.push([]);
        } else {
          lines[lines.length - 1].push(m[0]);
        }
        cursor = tokenRegex.lastIndex;
        continue;
      }

      if (isSelfClosing) {
        // Self-closing <w:r .../>, <w:hyperlink .../>, <w:ins .../> stay verbatim in gap
        continue;
      }

      if (m.index > cursor) {
        const gap = masked.slice(cursor, m.index);
        if (gap) lines[lines.length - 1].push(gap);
      }
      stack.push({ tagName, startIndex: m.index });
      cursor = m.index;
    } else {
      if (isSelfClosing) {
        continue;
      }
      if (!isClosing) {
        stack.push({ tagName, startIndex: m.index });
      } else {
        let matchIdx = -1;
        for (let i = stack.length - 1; i >= 0; i--) {
          if (stack[i].tagName === tagName) {
            matchIdx = i;
            break;
          }
        }
        if (matchIdx !== -1) {
          const opened = stack[matchIdx];
          stack.length = matchIdx;

          if (stack.length === 0) {
            const token = masked.slice(opened.startIndex, tokenRegex.lastIndex);
            if (opened.tagName === "w:r") {
              const runLines = splitSingleRunOnSoftBreaks(token);
              lines[lines.length - 1].push(...runLines[0]);
              for (let i = 1; i < runLines.length; i++) {
                lines.push([...runLines[i]]);
              }
            } else if (opened.tagName === "w:hyperlink" || opened.tagName === "w:ins") {
              const wrapMatch = token.match(
                /^<w:(hyperlink|ins)((?:\s(?:[^>"'/]|"[^"]*"|'[^']*'|\/(?!>))*)?)>([\s\S]*)<\/w:\1\s*>$/i
              );
              if (wrapMatch) {
                const origTagName = wrapMatch[1];
                const wrapAttrs = wrapMatch[2] || "";
                const wrapInner = wrapMatch[3] || "";
                const innerLines = splitBodyOnSoftBreaks(wrapInner);
                if (innerLines.length === 1) {
                  lines[lines.length - 1].push(token);
                } else {
                  const firstContent = innerLines[0].join("");
                  if (firstContent.trim()) {
                    lines[lines.length - 1].push(`<w:${origTagName}${wrapAttrs}>${firstContent}</w:${origTagName}>`);
                  }
                  for (let i = 1; i < innerLines.length; i++) {
                    const partContent = innerLines[i].join("");
                    lines.push(
                      partContent.trim()
                        ? [`<w:${origTagName}${wrapAttrs}>${partContent}</w:${origTagName}>`]
                        : []
                    );
                  }
                }
              } else {
                lines[lines.length - 1].push(token);
              }
            } else if (opened.tagName === "w:br") {
              if (isSoftBreakTag(token)) {
                lines.push([]);
              } else {
                lines[lines.length - 1].push(token);
              }
            }
            cursor = tokenRegex.lastIndex;
          }
        }
      }
    }
  }

  if (cursor < masked.length) {
    const tail = masked.slice(cursor);
    if (tail) {
      lines[lines.length - 1].push(tail);
    }
  }

  if (blocks.length === 0) {
    return lines;
  }
  return lines.map(chunks => chunks.map(chunk => unmaskOpaqueContainers(chunk, blocks)));
}

/**
 * Sets or updates xml:space="preserve" on a <w:t> attribute string.
 * @param {string} attrs
 * @returns {string}
 */
function ensureXmlSpacePreserveAttr(attrs) {
  const base = attrs || "";
  if (/xml:space\s*=\s*["'][^"']*["']/i.test(base)) {
    return base.replace(/xml:space\s*=\s*["'][^"']*["']/i, 'xml:space="preserve"');
  }
  return `${base} xml:space="preserve"`;
}

/**
 * Formats a <w:t> element after its text content changed.
 * @param {object} run
 * @param {string} newText
 * @returns {string}
 */
function formatModifiedTextRunTag(run, newText) {
  if (newText.length === 0) {
    const extraAttrs = (run.attrs || "").replace(/\s*xml:space\s*=\s*["'][^"']*["']/gi, "");
    return `<w:t${extraAttrs}></w:t>`;
  }
  const newAttrs = /^\s|\s$/.test(newText)
    ? ensureXmlSpacePreserveAttr(run.attrs)
    : (run.attrs || "");
  return `<w:t${newAttrs}>${escapeXml(newText)}</w:t>`;
}

/**
 * Trims leading horizontal whitespace from the first <w:t> with visible text in a paragraph body,
 * unless preceded by <w:tab> or formatted as a dotted fill line.
 * @param {string} bodyXml
 * @returns {string}
 */
function trimLeadingWhitespaceInParagraphBody(bodyXml) {
  if (!bodyXml) return bodyXml;
  const runs = extractRunsFromParagraph(bodyXml);
  if (runs.length === 0) return bodyXml;

  const plainText = runs.map(r => r.text).join("");
  if (DOTTED_LINE_REGEX.test(plainText)) {
    return bodyXml;
  }

  let result = "";
  let cursor = 0;

  for (const run of runs) {
    const sliceBeforeRun = bodyXml.slice(0, run.startIndex);
    if (/<w:tab(?:\s|\/|>)/i.test(sliceBeforeRun)) {
      result += bodyXml.slice(cursor);
      cursor = bodyXml.length;
      break;
    }

    const trimmed = run.text.replace(LEADING_WS_REGEX, "");
    result += bodyXml.slice(cursor, run.startIndex);

    if (trimmed.length === 0) {
      result += trimmed !== run.text ? formatModifiedTextRunTag(run, "") : run.fullMatch;
      cursor = run.endIndex;
      continue;
    }

    result += trimmed !== run.text ? formatModifiedTextRunTag(run, trimmed) : run.fullMatch;
    cursor = run.endIndex;
    result += bodyXml.slice(cursor);
    cursor = bodyXml.length;
    break;
  }

  if (cursor < bodyXml.length) {
    result += bodyXml.slice(cursor);
  }
  return result;
}

/**
 * Trims trailing horizontal whitespace from the last <w:t> with visible text in a paragraph body,
 * preserving trailing spaces on earlier runs when another non-empty run follows,
 * and skipping dotted fill lines.
 * @param {string} bodyXml
 * @returns {string}
 */
function trimTrailingWhitespaceInParagraphBody(bodyXml) {
  if (!bodyXml) return bodyXml;
  const runs = extractRunsFromParagraph(bodyXml);
  if (runs.length === 0) return bodyXml;

  const plainText = runs.map(r => r.text).join("");
  if (DOTTED_LINE_REGEX.test(plainText)) {
    return bodyXml;
  }

  const replacements = new Map();
  for (let i = runs.length - 1; i >= 0; i--) {
    const run = runs[i];
    const trimmed = run.text.replace(TRAILING_WS_REGEX, "");
    if (trimmed !== run.text) {
      replacements.set(i, formatModifiedTextRunTag(run, trimmed));
    }
    if (trimmed.length > 0) {
      break;
    }
  }

  if (replacements.size === 0) return bodyXml;

  let result = "";
  let cursor = 0;
  for (let i = 0; i < runs.length; i++) {
    const run = runs[i];
    result += bodyXml.slice(cursor, run.startIndex);
    result += replacements.has(i) ? replacements.get(i) : run.fullMatch;
    cursor = run.endIndex;
  }
  result += bodyXml.slice(cursor);
  return result;
}

/**
 * Checks whether a split paragraph body contains visible text or non-empty visual/break elements.
 * @param {string} bodyXml
 * @returns {boolean}
 */
function hasVisibleParagraphContent(bodyXml) {
  if (!bodyXml) return false;
  const runs = extractRunsFromParagraph(bodyXml);
  if (runs.some(r => r.text.trim().length > 0)) return true;
  if (/<(?:w:drawing|w:pict|w:sym|w:object|w:br|w:tab|w:cr|w:fldChar|w:instrText|w:txbxContent|mc:AlternateContent)\b/i.test(bodyXml)) {
    return true;
  }
  return false;
}

/**
 * Splits soft line breaks (<w:br/>, <w:br></w:br>, <w:br w:type="textWrapping"/>) in a paragraph
 * into separate <w:p> elements while preserving <w:pPr>, <w:rPr>, textboxes, and page/column breaks.
 * @param {string} pXml
 * @returns {string}
 */
function splitSoftBreaksInParagraphXml(pXml) {
  if (!pXml || typeof pXml !== "string") return pXml || "";

  const { masked, blocks } = maskOpaqueContainers(pXml);

  const brRegex = new RegExp(BR_TAG_REGEX.source, "gi");
  let hasSoftBreak = false;
  let brCheck;
  while ((brCheck = brRegex.exec(masked)) !== null) {
    if (isSoftBreakTag(brCheck[0])) {
      hasSoftBreak = true;
      break;
    }
  }

  if (!hasSoftBreak) {
    return normalizeParagraphAlignmentLeftXml(pXml);
  }

  const pMatch = masked.match(
    /^(\s*<w:p(?=[>\s])(?:\s(?:[^>"'/]|"[^"]*"|'[^']*'|\/(?!>))*)?>)([\s\S]*)(<\/w:p\s*>\s*)$/i
  );
  if (!pMatch) {
    return normalizeParagraphAlignmentLeftXml(pXml);
  }

  const pOpen = pMatch[1].trimStart();
  const pInner = pMatch[2];
  const pClose = pMatch[3].trimEnd();

  let rawPPr = "";
  let bodyXml = pInner;
  const pPrMatch = pInner.match(
    /^\s*(<w:pPr(?=[/>\s])(?:\s(?:[^>"'/]|"[^"]*"|'[^']*'|\/(?!>))*)?(?:\/>|>[\s\S]*?<\/w:pPr\s*>))/i
  );
  if (pPrMatch) {
    rawPPr = pPrMatch[1];
    bodyXml = pInner.slice(pPrMatch[0].length);
  }
  const cleanPPr = normalizeParagraphAlignmentLeftXml(rawPPr);

  const lineChunksList = splitBodyOnSoftBreaks(bodyXml);
  const nonEmptyParagraphs = [];

  for (const chunks of lineChunksList) {
    const rawLineBody = chunks.join("");
    const leadingTrimmed = trimLeadingWhitespaceInParagraphBody(rawLineBody);
    const cleanedMaskedBody = trimTrailingWhitespaceInParagraphBody(leadingTrimmed);
    const cleanedLineBody = unmaskOpaqueContainers(cleanedMaskedBody, blocks);
    if (hasVisibleParagraphContent(cleanedLineBody)) {
      nonEmptyParagraphs.push(`${pOpen}${cleanPPr}${cleanedLineBody}${pClose}`);
    }
  }

  if (nonEmptyParagraphs.length === 0) {
    return `${pOpen}${cleanPPr}${pClose}`;
  }

  return nonEmptyParagraphs.join("");
}

/**
 * Normalizes leading whitespace, trailing whitespace, consecutive spaces (including adjacent <w:t> boundaries),
 * and math operator spacing inside a paragraph XML while preserving dotted lines and <w:tab> layouts.
 * @param {string} pXml
 * @returns {string}
 */
function normalizeWhitespaceAndMathInParagraphXml(pXml) {
  if (!pXml || typeof pXml !== "string") return pXml || "";

  const { masked, blocks } = maskOpaqueContainers(pXml);
  const runs = extractRunsFromParagraph(masked);
  if (runs.length === 0) return pXml;

  const plainText = runs.map(r => r.text).join("");
  if (DOTTED_LINE_REGEX.test(plainText)) {
    return pXml;
  }

  const pPrMatch = masked.match(
    /<w:pPr(?=[/>\s])(?:\s(?:[^>"'/]|"[^"]*"|'[^']*'|\/(?!>))*)?(?:\/>|>[\s\S]*?<\/w:pPr\s*>)/i
  );
  const contentStartIdx = pPrMatch ? pPrMatch.index + pPrMatch[0].length : 0;

  const processedTexts = new Array(runs.length);
  const segStarts = [0];
  let segmentContentStartIdx = contentStartIdx;
  let foundFirstTextInSegment = false;
  let prevEndedWithSpace = false;

  for (let i = 0; i < runs.length; i++) {
    const run = runs[i];
    let text = run.text;

    const betweenPrev = i === 0
      ? masked.slice(contentStartIdx, run.startIndex)
      : masked.slice(runs[i - 1].endIndex, run.startIndex);
    const brMatches = [...betweenPrev.matchAll(new RegExp(BR_TAG_REGEX.source, "gi"))];
    const hasBrBefore = brMatches.length > 0;

    if (hasBrBefore) {
      const baseIdx = i === 0 ? contentStartIdx : runs[i - 1].endIndex;
      const lastBr = brMatches[brMatches.length - 1];
      segmentContentStartIdx = baseIdx + lastBr.index + lastBr[0].length;
      if (i > 0) {
        segStarts.push(i);
      }
      foundFirstTextInSegment = false;
      prevEndedWithSpace = false;
    }

    const sliceSinceSegmentOrPrev = masked.slice(
      hasBrBefore || i === 0 ? segmentContentStartIdx : runs[i - 1].endIndex,
      run.startIndex
    );
    const hasTabBefore = /<w:tab(?:\s|\/|>)/i.test(sliceSinceSegmentOrPrev);
    if (hasTabBefore) {
      prevEndedWithSpace = false;
    }

    if (!foundFirstTextInSegment) {
      const contentBeforeRunInSeg = masked.slice(segmentContentStartIdx, run.startIndex);
      if (!/<w:tab(?:\s|\/|>)/i.test(contentBeforeRunInSeg)) {
        text = text.replace(LEADING_WS_REGEX, "");
      }
    } else if (!hasTabBefore && prevEndedWithSpace) {
      text = text.replace(LEADING_WS_REGEX, "");
    }

    text = text.replace(MULTI_WS_REGEX, " ");
    text = normalizeMathOperatorSpacing(text);

    if (text.length > 0) {
      foundFirstTextInSegment = true;
      prevEndedWithSpace = TRAILING_WS_REGEX.test(text);
    }

    processedTexts[i] = text;
  }

  for (let s = 0; s < segStarts.length; s++) {
    const segStart = segStarts[s];
    const segEnd = (s + 1 < segStarts.length ? segStarts[s + 1] : runs.length) - 1;
    for (let i = segEnd; i >= segStart; i--) {
      const trimmed = processedTexts[i].replace(TRAILING_WS_REGEX, "");
      processedTexts[i] = trimmed;
      if (trimmed.length > 0) {
        break;
      }
    }
  }

  let result = "";
  let cursor = 0;
  for (let i = 0; i < runs.length; i++) {
    const run = runs[i];
    const originalText = run.text;
    const text = processedTexts[i];

    result += masked.slice(cursor, run.startIndex);
    if (text !== originalText) {
      result += formatModifiedTextRunTag(run, text);
    } else {
      result += run.fullMatch;
    }
    cursor = run.endIndex;
  }

  result += masked.slice(cursor);
  return unmaskOpaqueContainers(result, blocks);
}

/**
 * Normalizes all paragraphs in an OOXML fragment or document:
 * 1. Recursively normalizes <w:p> inside any <w:txbxContent>...</w:txbxContent> first.
 * 2. Safely scans outer <w:p>...</w:p> elements via depth counting (skipping self-closing <w:p/>),
 *    splits soft breaks, normalizes both/distribute alignment to left, and cleans whitespace & math spacing
 *    without touching inner textbox properties or paragraphs.
 * @param {string} xml
 * @returns {string}
 */
function normalizeParagraphsInXml(xml) {
  if (!xml || typeof xml !== "string") return xml || "";

  let normalizedXml = replaceOuterBalancedElements(xml, "w:txbxContent", (_fullMatch, el) => {
    const innerNormalized = normalizeParagraphsInXml(el.innerXml);
    return `${el.openTag}${innerNormalized}${el.closeTag}`;
  });

  normalizedXml = forEachOuterParagraphSafely(normalizedXml, (pXml) => {
    const splitXml = splitSoftBreaksInParagraphXml(pXml);
    return forEachOuterParagraphSafely(splitXml, (subP) => {
      return normalizeWhitespaceAndMathInParagraphXml(normalizeParagraphAlignmentLeftXml(subP));
    });
  });

  return normalizedXml;
}

const DEFAULT_14PT_RFONTS = '<w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/>';
const DEFAULT_14PT_SZ = '<w:sz w:val="28"/><w:szCs w:val="28"/>';
const DEFAULT_14PT_RPR_CHILDREN = `${DEFAULT_14PT_RFONTS}${DEFAULT_14PT_SZ}`;
const SZ_ATTR_CHARS_LAZY = '(?:[^>"\'/]|"[^"]*"|\'[^\']*\'|\\/(?!>))*?';
const SZ_TAG_REGEX = new RegExp(
  `<w:sz\\s+${SZ_ATTR_CHARS_LAZY}\\bw:val=["'][^"']*["']${SZ_ATTR_CHARS_LAZY}(?:\\/>|>\\s*<\\/w:sz\\s*>|>)`,
  "gi"
);
const SZ_CS_TAG_REGEX = new RegExp(
  `<w:szCs\\s+${SZ_ATTR_CHARS_LAZY}\\bw:val=["'][^"']*["']${SZ_ATTR_CHARS_LAZY}(?:\\/>|>\\s*<\\/w:szCs\\s*>|>)`,
  "gi"
);

/**
 * Recursively standardizes <w:r>...</w:r> elements (including nested runs inside textboxes)
 * so each open run carries direct 14pt (<w:sz w:val="28"/>, <w:szCs w:val="28"/>) and Times New Roman defaults.
 * @param {string} xml
 * @returns {string}
 */
function standardizeRuns14ptRecursive(xml) {
  return replaceOuterBalancedElements(xml, "w:r", (_fullMatch, el) => {
    const processedInner = el.innerXml ? standardizeRuns14ptRecursive(el.innerXml) : "";

    const selfClosingRPrMatch = processedInner.match(
      /^(\s*)<w:rPr((?:\s(?:[^>"'/]|"[^"]*"|'[^']*'|\/(?!>))*)?)\/>/i
    );
    if (selfClosingRPrMatch) {
      const leadingWs = selfClosingRPrMatch[1] || "";
      const attrs = (selfClosingRPrMatch[2] || "").trimEnd();
      const rest = processedInner.slice(selfClosingRPrMatch[0].length);
      return `${el.openTag}${leadingWs}<w:rPr${attrs}>${DEFAULT_14PT_RPR_CHILDREN}</w:rPr>${rest}${el.closeTag}`;
    }

    const openRPrMatch = processedInner.match(
      /^(\s*)<w:rPr(?=[>\s])(?:\s(?:[^>"'/]|"[^"]*"|'[^']*'|\/(?!>))*)?>/i
    );
    if (openRPrMatch) {
      const rPrEls = findOuterBalancedElements(processedInner, "w:rPr");
      const rPrEl = rPrEls[0];
      if (rPrEl && rPrEl.startIndex === (openRPrMatch[1] || "").length) {
        const activeRPrInner = rPrEl.innerXml.replace(
          /<w:rPrChange(?=[/>\s])(?:\s(?:[^>"'/]|"[^"]*"|'[^']*'|\/(?!>))*)?(?:\/>|>[\s\S]*?<\/w:rPrChange\s*>)/gi,
          ""
        );
        let insertXml = "";
        if (!/<w:rFonts(?=[/>\s])/i.test(activeRPrInner)) {
          insertXml += DEFAULT_14PT_RFONTS;
        }
        if (!/<w:sz(?=[/>\s])/i.test(activeRPrInner)) {
          insertXml += '<w:sz w:val="28"/>';
        }
        if (!/<w:szCs(?=[/>\s])/i.test(activeRPrInner)) {
          insertXml += '<w:szCs w:val="28"/>';
        }
        if (!insertXml) {
          return `${el.openTag}${processedInner}${el.closeTag}`;
        }

        const beforeRPr = processedInner.slice(0, rPrEl.startIndex);
        const afterRPr = processedInner.slice(rPrEl.endIndex);
        return `${el.openTag}${beforeRPr}${rPrEl.openTag}${insertXml}${rPrEl.innerXml}${rPrEl.closeTag}${afterRPr}${el.closeTag}`;
      }
    }

    return `${el.openTag}<w:rPr>${DEFAULT_14PT_RPR_CHILDREN}</w:rPr>${processedInner}${el.closeTag}`;
  });
}

/**
 * Standardizes all font sizes across an OOXML string to 14pt (w:val="28" in half-points),
 * skipping self-closing <w:r .../> and safely handling empty runs, self-closing <w:rPr .../>,
 * and nested runs inside <w:drawing><w:txbxContent>.
 * @param {string} xml
 * @returns {string}
 */
function standardizeRuns14ptInXml(xml) {
  if (!xml || typeof xml !== "string") return xml || "";
  const szNormalized = xml
    .replace(SZ_TAG_REGEX, '<w:sz w:val="28"/>')
    .replace(SZ_CS_TAG_REGEX, '<w:szCs w:val="28"/>');
  return standardizeRuns14ptRecursive(szNormalized);
}

module.exports = {
  escapeXml,
  unescapeXml,
  formatTextForOoxmlRun,
  extractRunsFromParagraph,
  replacePlaceholdersInParagraph,
  replaceContextualPlaceholdersInParagraph,
  replaceSemanticLabelsInParagraph,
  parseDocumentParagraphs,
  locateDocumentParagraphByAnalysisIndex,
  extractOpenParagraphsSafely,
  forEachOuterParagraphSafely,
  normalizeParagraphAlignmentLeftXml,
  splitSoftBreaksInParagraphXml,
  normalizeWhitespaceAndMathInParagraphXml,
  normalizeParagraphsInXml,
  standardizeRuns14ptInXml
};
