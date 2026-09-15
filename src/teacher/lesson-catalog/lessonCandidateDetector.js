"use strict";

const { parseLessonHeading, romanToInt } = require("./lessonHeadingParser");
const { normalizeLessonTitle } = require("../utils");

const TOC_TRIGGER_REGEX = /^(?:mục lục|table of contents|danh mục bài học)\b/i;
const TOC_ENTRY_REGEX = /^(?:bài|chủ đề|tiết)\s+([0-9]+|[ivxlcdm]+)[^.·…\n]*?[.·…\s]{2,}\s*(\d+)$/i;

/**
 * Detects Table of Contents (Mục lục) and extracts printed page references.
 */
function detectTableOfContents(pages = []) {
  const tocPages = new Set();
  const tocEntries = [];

  for (const page of pages) {
    const pNum = page.page_number || page.pageNumber;
    const text = page.searchable_text || page.searchableText || page.text_content || page.textContent || "";
    const lines = text.split(/\r?\n/).map(l => l.trim()).filter(Boolean);

    const hasTocHeader = lines.slice(0, 5).some(l => TOC_TRIGGER_REGEX.test(l));
    if (hasTocHeader) {
      tocPages.add(pNum);

      for (const line of lines) {
        if (TOC_TRIGGER_REGEX.test(line)) continue;
        const entryMatch = line.match(/^((?:bài|bai|chủ đề|chu de)\s+([0-9]+|[ivxlcdm]+)[^.·…\n]*?)[.·…\s]{2,}\s*(\d+)$/i);
        if (entryMatch) {
          const rawNum = entryMatch[2];
          let num = parseInt(rawNum, 10);
          if (isNaN(num)) num = romanToInt(rawNum);
          const rawFullTitle = entryMatch[1].trim();
          const parsedHeading = parseLessonHeading(rawFullTitle);
          const printedPage = parseInt(entryMatch[3], 10);

          tocEntries.push({
            lessonNumber: num,
            rawNumber: rawNum,
            title: parsedHeading ? parsedHeading.title : rawFullTitle,
            normalizedTitle: parsedHeading ? parsedHeading.normalizedTitle : normalizeLessonTitle(rawFullTitle),
            printedPage,
            tocPageNumber: pNum
          });
        }
      }
    }
  }

  return { tocPages, tocEntries };
}

/**
 * Detects lesson candidates across textbook pages and deduces page boundaries.
 */
function detectLessonCandidates(pages = [], totalPageCount = 0) {
  if (!pages || pages.length === 0) return [];
  const pageCount = totalPageCount || pages.length;

  const { tocPages, tocEntries } = detectTableOfContents(pages);

  const rawCandidates = [];
  let currentUnitTitle = null;

  for (let i = 0; i < pages.length; i++) {
    const page = pages[i];
    const pNum = page.page_number || page.pageNumber;

    // Do not detect content lessons on TOC pages
    if (tocPages.has(pNum)) continue;

    const text = page.searchable_text || page.searchableText || page.text_content || page.textContent || "";
    const lines = text.split(/\r?\n/).map(l => l.trim()).filter(Boolean);

    for (let lineIdx = 0; lineIdx < lines.length; lineIdx++) {
      const line = lines[lineIdx];
      const nextLine = lines[lineIdx + 1] || "";
      const parsed = parseLessonHeading(line, nextLine);

      if (!parsed) continue;

      if (parsed.headingType === "unit") {
        currentUnitTitle = parsed.title;
        continue;
      }

      if (parsed.headingType === "lesson") {
        // Corroborate with TOC
        let corroboratedByToc = false;
        if (tocEntries.length > 0) {
          corroboratedByToc = tocEntries.some(e => {
            if (parsed.lessonNumber != null && e.lessonNumber != null) {
              return parsed.lessonNumber === e.lessonNumber;
            }
            return e.normalizedTitle && parsed.normalizedTitle &&
                   (e.normalizedTitle.includes(parsed.normalizedTitle) || parsed.normalizedTitle.includes(e.normalizedTitle));
          });
        }

        const confidence = corroboratedByToc ? 0.95 : 0.85;

        rawCandidates.push({
          lessonNumber: parsed.lessonNumber,
          rawNumber: parsed.rawNumber,
          title: parsed.title,
          normalizedTitle: parsed.normalizedTitle,
          unitTitle: currentUnitTitle,
          startPage: pNum,
          evidence: {
            pageNumber: pNum,
            headingLine: parsed.rawHeading,
            corroboratedByToc
          },
          corroboratedByToc,
          confidence,
          detectionMethod: corroboratedByToc ? "heading_toc" : "heading"
        });
      }
    }
  }

  // Deduplicate candidates (same lessonNumber on consecutive pages)
  const deduplicated = [];
  for (const cand of rawCandidates) {
    const existing = deduplicated.find(d => 
      cand.lessonNumber != null && d.lessonNumber != null 
        ? d.lessonNumber === cand.lessonNumber && Math.abs(d.startPage - cand.startPage) <= 2
        : d.normalizedTitle === cand.normalizedTitle && Math.abs(d.startPage - cand.startPage) <= 2
    );

    if (existing) {
      if (cand.corroboratedByToc && !existing.corroboratedByToc) {
        existing.confidence = cand.confidence;
        existing.corroboratedByToc = true;
        existing.detectionMethod = cand.detectionMethod;
      }
    } else {
      deduplicated.push(cand);
    }
  }

  // Sort by startPage ascending
  deduplicated.sort((a, b) => a.startPage - b.startPage);

  // Boundary deduction
  for (let i = 0; i < deduplicated.length; i++) {
    const cur = deduplicated[i];
    const next = deduplicated[i + 1];

    if (next) {
      cur.endPage = Math.max(cur.startPage, next.startPage - 1);
    } else {
      cur.endPage = pageCount;
    }

    if (cur.endPage < cur.startPage) {
      cur.endPage = cur.startPage;
    }
    if (cur.endPage > pageCount) {
      cur.endPage = pageCount;
    }
  }

  return deduplicated;
}

module.exports = {
  detectTableOfContents,
  detectLessonCandidates
};
