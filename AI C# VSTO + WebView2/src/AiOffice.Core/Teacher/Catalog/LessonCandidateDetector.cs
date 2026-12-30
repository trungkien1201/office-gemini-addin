using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text.RegularExpressions;
using AiOffice.Core.Teacher.Db;

namespace AiOffice.Core.Teacher.Catalog
{
    /// <summary>
    /// Detects Table of Contents pages and lesson boundaries across indexed textbook pages.
    /// </summary>
    public static class LessonCandidateDetector
    {
        private static readonly Regex TocTriggerRegex = new Regex(
            @"^(?:mục lục|table of contents|danh mục bài học)\b",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex TocEntryRegex = new Regex(
            @"^((?:bài|bai|chủ đề|chu de|chủ điểm|chu diem)\s+([0-9]+|[ivxlcdm]+)[^.·…\n]*?)[.·…\s]{2,}\s*(\d+)$",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        public static TableOfContentsResult DetectTableOfContents(IReadOnlyList<TextbookPageRecord>? pages)
        {
            var result = new TableOfContentsResult();
            if (pages == null || pages.Count == 0) return result;

            foreach (var page in pages)
            {
                var pNum = page.PageNumber;
                var text = !string.IsNullOrWhiteSpace(page.SearchableText) ? page.SearchableText : page.TextContent;
                if (string.IsNullOrWhiteSpace(text)) continue;

                var lines = text.Split(new[] { "\r\n", "\n", "\r" }, StringSplitOptions.RemoveEmptyEntries)
                    .Select(l => l.Trim())
                    .Where(l => l.Length > 0)
                    .ToList();

                var hasTocHeader = lines.Take(5).Any(l => TocTriggerRegex.IsMatch(l));
                if (!hasTocHeader) continue;

                result.TocPages.Add(pNum);
                foreach (var line in lines)
                {
                    if (TocTriggerRegex.IsMatch(line)) continue;
                    var entryMatch = TocEntryRegex.Match(line);
                    if (!entryMatch.Success) continue;

                    var rawFullTitle = entryMatch.Groups[1].Value.Trim();
                    var rawNum = entryMatch.Groups[2].Value;
                    var num = int.TryParse(rawNum, NumberStyles.Integer, CultureInfo.InvariantCulture, out var parsed)
                        ? parsed
                        : LessonHeadingParser.RomanToInt(rawNum);
                    var printedPage = int.Parse(entryMatch.Groups[3].Value, CultureInfo.InvariantCulture);
                    var parsedHeading = LessonHeadingParser.ParseLessonHeading(rawFullTitle);

                    result.TocEntries.Add(new TocEntry
                    {
                        LessonNumber = num,
                        RawNumber = rawNum,
                        Title = parsedHeading != null ? parsedHeading.Title : rawFullTitle,
                        NormalizedTitle = parsedHeading != null ? parsedHeading.NormalizedTitle : TeacherUtils.NormalizeLessonTitle(rawFullTitle),
                        PrintedPage = printedPage,
                        TocPageNumber = pNum
                    });
                }
            }

            return result;
        }

        public static List<LessonCandidate> DetectLessonCandidates(
            IReadOnlyList<TextbookPageRecord>? pages,
            int totalPageCount = 0)
        {
            if (pages == null || pages.Count == 0) return new List<LessonCandidate>();
            var toc = DetectTableOfContents(pages);
            return DetectLessonCandidates(pages, totalPageCount, toc.TocPages, toc.TocEntries);
        }

        public static List<LessonCandidate> DetectLessonCandidates(
            IReadOnlyList<TextbookPageRecord>? pages,
            IReadOnlyList<TocEntry>? tocEntriesOverride,
            int totalPageCount = 0)
        {
            if (pages == null || pages.Count == 0) return new List<LessonCandidate>();
            var toc = DetectTableOfContents(pages);
            var entries = tocEntriesOverride != null ? tocEntriesOverride : toc.TocEntries;
            return DetectLessonCandidates(pages, totalPageCount, toc.TocPages, entries);
        }

        private static List<LessonCandidate> DetectLessonCandidates(
            IReadOnlyList<TextbookPageRecord> pages,
            int totalPageCount,
            HashSet<int> tocPages,
            IReadOnlyList<TocEntry> tocEntries)
        {
            var pageCount = totalPageCount > 0 ? totalPageCount : pages.Max(p => p.PageNumber);
            var rawCandidates = new List<LessonCandidate>();
            string? currentUnitTitle = null;

            foreach (var page in pages)
            {
                var pNum = page.PageNumber;
                if (tocPages.Contains(pNum)) continue;

                var text = !string.IsNullOrWhiteSpace(page.SearchableText) ? page.SearchableText : page.TextContent;
                if (string.IsNullOrWhiteSpace(text)) continue;

                var lines = text.Split(new[] { "\r\n", "\n", "\r" }, StringSplitOptions.RemoveEmptyEntries)
                    .Select(l => l.Trim())
                    .Where(l => l.Length > 0)
                    .ToList();

                for (var lineIdx = 0; lineIdx < lines.Count; lineIdx++)
                {
                    var line = lines[lineIdx];
                    var nextLine = lineIdx + 1 < lines.Count ? lines[lineIdx + 1] : string.Empty;
                    var parsed = LessonHeadingParser.ParseLessonHeading(line, nextLine);
                    if (parsed == null) continue;

                    if (parsed.HeadingType == "unit")
                    {
                        currentUnitTitle = parsed.Title;
                        continue;
                    }

                    if (parsed.HeadingType == "lesson")
                    {
                        var corroboratedByToc = false;
                        var numberOnlyToc = false;

                        if (tocEntries.Count > 0)
                        {
                            foreach (var e in tocEntries)
                            {
                                var bothHaveNumber = parsed.LessonNumber.HasValue && e.LessonNumber.HasValue;
                                var hasSameNumber = bothHaveNumber && parsed.LessonNumber!.Value == e.LessonNumber!.Value;
                                var hasDiffNumber = bothHaveNumber && parsed.LessonNumber!.Value != e.LessonNumber!.Value;
                                var hasMatchingTitle = CheckTocTitleMatch(parsed.NormalizedTitle, e.NormalizedTitle);

                                if (hasDiffNumber)
                                {
                                    // Conflicting lesson numbers never corroborate even with identical title.
                                    continue;
                                }

                                if (hasSameNumber && hasMatchingTitle)
                                {
                                    corroboratedByToc = true;
                                    break;
                                }

                                if (hasSameNumber && !hasMatchingTitle)
                                {
                                    numberOnlyToc = true;
                                }
                                else if (!bothHaveNumber && hasMatchingTitle)
                                {
                                    corroboratedByToc = true;
                                    break;
                                }
                            }
                        }

                        var confidence = 0.85;
                        var detectionMethod = "heading";
                        if (corroboratedByToc)
                        {
                            confidence = 0.95;
                            detectionMethod = "heading_toc";
                        }
                        else if (numberOnlyToc)
                        {
                            confidence = 0.88;
                            detectionMethod = "heading";
                        }

                        rawCandidates.Add(new LessonCandidate
                        {
                            LessonNumber = parsed.LessonNumber,
                            RawNumber = parsed.RawNumber,
                            Title = parsed.Title,
                            NormalizedTitle = parsed.NormalizedTitle,
                            UnitTitle = currentUnitTitle,
                            StartPage = pNum,
                            Evidence = new LessonEvidenceInfo
                            {
                                PageNumber = pNum,
                                HeadingLine = parsed.RawHeading,
                                CorroboratedByToc = corroboratedByToc
                            },
                            CorroboratedByToc = corroboratedByToc,
                            Confidence = confidence,
                            DetectionMethod = detectionMethod
                        });
                    }
                }
            }

            // Deduplicate candidates by lessonNumber or normalizedTitle
            var deduplicated = new List<LessonCandidate>();
            foreach (var cand in rawCandidates)
            {
                var existingIdx = deduplicated.FindIndex(d =>
                    cand.LessonNumber.HasValue && d.LessonNumber.HasValue
                        ? d.LessonNumber.Value == cand.LessonNumber.Value
                        : string.Equals(d.NormalizedTitle, cand.NormalizedTitle, StringComparison.Ordinal));

                if (existingIdx >= 0)
                {
                    var existing = deduplicated[existingIdx];
                    if (Math.Abs(existing.StartPage - cand.StartPage) <= 2)
                    {
                        if (cand.Confidence > existing.Confidence)
                        {
                            deduplicated[existingIdx] = cand;
                        }
                    }
                    else
                    {
                        if (cand.CorroboratedByToc && !existing.CorroboratedByToc)
                        {
                            deduplicated[existingIdx] = cand;
                        }
                        else if (!cand.CorroboratedByToc && existing.CorroboratedByToc)
                        {
                            // Keep TOC-corroborated candidate.
                        }
                        else if (cand.Confidence > existing.Confidence)
                        {
                            deduplicated[existingIdx] = cand;
                        }
                        else if (existing.Confidence > cand.Confidence)
                        {
                            // Keep higher-confidence candidate.
                        }
                        else
                        {
                            deduplicated.Add(cand);
                        }
                    }
                }
                else
                {
                    deduplicated.Add(cand);
                }
            }

            deduplicated.Sort((a, b) => a.StartPage.CompareTo(b.StartPage));

            for (var i = 0; i < deduplicated.Count; i++)
            {
                var cur = deduplicated[i];
                var next = i + 1 < deduplicated.Count ? deduplicated[i + 1] : null;
                cur.EndPage = next != null ? Math.Max(cur.StartPage, next.StartPage - 1) : pageCount;
                if (cur.EndPage < cur.StartPage) cur.EndPage = cur.StartPage;
                if (pageCount > 0 && cur.EndPage > pageCount) cur.EndPage = pageCount;
            }

            return deduplicated;
        }

        private static bool CheckTocTitleMatch(string? norm1, string? norm2)
        {
            if (string.IsNullOrEmpty(norm1) || string.IsNullOrEmpty(norm2)) return false;
            if (string.Equals(norm1, norm2, StringComparison.Ordinal)) return true;
            if (norm1!.IndexOf(norm2!, StringComparison.Ordinal) >= 0 ||
                norm2!.IndexOf(norm1!, StringComparison.Ordinal) >= 0)
            {
                return true;
            }

            var set1 = new HashSet<string>(Regex.Split(norm1, @"\s+").Where(w => w.Length > 0), StringComparer.Ordinal);
            var set2 = new HashSet<string>(Regex.Split(norm2, @"\s+").Where(w => w.Length > 0), StringComparer.Ordinal);
            var union = new HashSet<string>(set1, StringComparer.Ordinal);
            foreach (var w in set2) union.Add(w);

            if (union.Count == 0) return false;
            var inter = 0;
            foreach (var w in set1)
            {
                if (set2.Contains(w)) inter++;
            }
            return (double)inter / union.Count >= 0.40;
        }
    }
}
