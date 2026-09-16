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

function checkTocTitleMatch(norm1, norm2) {
  if (!norm1 || !norm2) return false;
  if (norm1 === norm2) return true;
  if (norm1.includes(norm2) || norm2.includes(norm1)) return true;
  const set1 = new Set(norm1.split(/\s+/).filter(Boolean));
  const set2 = new Set(norm2.split(/\s+/).filter(Boolean));
  let inter = 0;
  for (const w of set1) {
    if (set2.has(w)) inter++;
  }
  const union = new Set([...set1, ...set2]).size;
  return union > 0 ? (inter / union) >= 0.40 : false;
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
        // Corroborate with TOC (Requirement 18 & 19)
        let corroboratedByToc = false;
        let numberOnlyToc = false;

        if (tocEntries.length > 0) {
          for (const e of tocEntries) {
            const bothHaveNumber = (parsed.lessonNumber != null && e.lessonNumber != null);
            const hasSameNumber = bothHaveNumber && (parsed.lessonNumber === e.lessonNumber);
            const hasDiffNumber = bothHaveNumber && (parsed.lessonNumber !== e.lessonNumber);
            const hasMatchingTitle = checkTocTitleMatch(parsed.normalizedTitle, e.normalizedTitle);

            if (hasDiffNumber) {
              // DIFFERENT number -> NEVER strong corroboration dù title giống
              continue;
            } else if (hasSameNumber && hasMatchingTitle) {
              corroboratedByToc = true;
              break;
            } else if (hasSameNumber && !hasMatchingTitle) {
              numberOnlyToc = true;
            } else if (!bothHaveNumber && hasMatchingTitle) {
              corroboratedByToc = true;
              break;
            }
          }
        }

        let confidence = 0.85;
        let detectionMethod = "heading";
        if (corroboratedByToc) {
          confidence = 0.95;
          detectionMethod = "heading_toc";
        } else if (numberOnlyToc) {
          confidence = 0.88;
          detectionMethod = "heading";
        }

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
          detectionMethod
        });
      }
    }
  }

  // Deduplicate candidates (same lessonNumber or title)
  const deduplicated = [];
  for (const cand of rawCandidates) {
    const existingIdx = deduplicated.findIndex(d => 
      cand.lessonNumber != null && d.lessonNumber != null 
        ? d.lessonNumber === cand.lessonNumber
        : d.normalizedTitle === cand.normalizedTitle
    );

    if (existingIdx >= 0) {
      const existing = deduplicated[existingIdx];
      if (Math.abs(existing.startPage - cand.startPage) <= 2) {
        if (cand.confidence > existing.confidence) {
          deduplicated[existingIdx] = cand;
        }
      } else {
        // Requirement 20: If distant pages share same lessonNumber, actual TOC-corroborated candidate wins over false heading
        if (cand.corroboratedByToc && !existing.corroboratedByToc) {
          deduplicated[existingIdx] = cand;
        } else if (!cand.corroboratedByToc && existing.corroboratedByToc) {
          // keep existing
        } else if (cand.confidence > existing.confidence) {
          deduplicated[existingIdx] = cand;
        } else if (existing.confidence > cand.confidence) {
          // keep existing
        } else {
          deduplicated.push(cand);
        }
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
