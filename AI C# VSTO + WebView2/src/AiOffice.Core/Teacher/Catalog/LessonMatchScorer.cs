using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text.RegularExpressions;
using AiOffice.Core.Teacher.Db;

namespace AiOffice.Core.Teacher.Catalog
{
    /// <summary>
    /// Fuzzy + normalized Vietnamese + lesson_part + token overlap scorer for matching schedule items to catalog lessons.
    /// </summary>
    public static class LessonMatchScorer
    {
        private static readonly Regex LessonNumRegex = new Regex(@"\b(?:bài|bai)\s+([0-9]+)\b", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex DigitRegex = new Regex(@"\d+", RegexOptions.Compiled);

        public static double TokenJaccardSimilarity(string? str1, string? str2)
        {
            if (string.IsNullOrWhiteSpace(str1) || string.IsNullOrWhiteSpace(str2)) return 0.0;

            var set1 = new HashSet<string>(
                Regex.Split(str1!.Trim(), @"\s+").Where(w => w.Length > 0),
                StringComparer.Ordinal);
            var set2 = new HashSet<string>(
                Regex.Split(str2!.Trim(), @"\s+").Where(w => w.Length > 0),
                StringComparer.Ordinal);

            if (set1.Count == 0 || set2.Count == 0) return 0.0;

            var intersection = 0;
            foreach (var word in set1)
            {
                if (set2.Contains(word)) intersection++;
            }

            var union = new HashSet<string>(set1, StringComparer.Ordinal);
            foreach (var word in set2) union.Add(word);

            return union.Count > 0 ? (double)intersection / union.Count : 0.0;
        }

        public static int? ExtractLessonNumber(string? title)
        {
            if (string.IsNullOrWhiteSpace(title)) return null;
            var match = LessonNumRegex.Match(title!);
            if (match.Success && int.TryParse(match.Groups[1].Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out var num))
            {
                return num;
            }
            return null;
        }

        public static LessonMatchScoreResult ScoreLessonMatch(LessonMatchQuery? query, CatalogLessonRecord? catalogLesson)
        {
            var q = query ?? new LessonMatchQuery();
            var cat = catalogLesson ?? new CatalogLessonRecord();

            var rawQueryTitle = q.LessonTitle ?? string.Empty;
            var extracted = TeacherUtils.ExtractLessonPartAndTitle(rawQueryTitle);
            var cleanQueryTitle = extracted.Title;
            var queryPart = !string.IsNullOrWhiteSpace(q.LessonPart) ? q.LessonPart : extracted.LessonPart;

            var normQuery = TeacherUtils.NormalizeLessonTitle(cleanQueryTitle);
            if (string.IsNullOrEmpty(normQuery)) normQuery = cleanQueryTitle.Trim().ToLowerInvariant();

            var rawCatTitle = !string.IsNullOrWhiteSpace(cat.NormalizedTitle) ? cat.NormalizedTitle : cat.Title;
            var normCatalog = TeacherUtils.NormalizeLessonTitle(rawCatTitle);
            if (string.IsNullOrEmpty(normCatalog)) normCatalog = rawCatTitle.Trim().ToLowerInvariant();

            var queryLessonNum = q.LessonNumber ?? ExtractLessonNumber(rawQueryTitle);
            var catalogLessonNum = cat.LessonNumber ?? ExtractLessonNumber(cat.Title);
            var isConfirmed = string.Equals(cat.Status, "confirmed", StringComparison.OrdinalIgnoreCase);

            if (queryLessonNum.HasValue && catalogLessonNum.HasValue && queryLessonNum.Value != catalogLessonNum.Value)
            {
                return new LessonMatchScoreResult
                {
                    Score = 0.1,
                    Components = new LessonMatchComponents
                    {
                        NumberMatch = -1,
                        TextSimilarity = 0.0,
                        PeriodMatch = 0.0,
                        IsConfirmed = isConfirmed
                    }
                };
            }

            var noAccentQuery = StripDiacriticsLower(normQuery);
            var noAccentCatalog = StripDiacriticsLower(normCatalog);

            var isExactMatch = !string.IsNullOrEmpty(normQuery) && !string.IsNullOrEmpty(normCatalog) &&
                (string.Equals(normQuery, normCatalog, StringComparison.Ordinal) ||
                 (!string.IsNullOrEmpty(noAccentQuery) && string.Equals(noAccentQuery, noAccentCatalog, StringComparison.Ordinal)));

            var jaccard = Math.Max(
                TokenJaccardSimilarity(normQuery, normCatalog),
                TokenJaccardSimilarity(noAccentQuery, noAccentCatalog));

            var isSubstringMatch = !string.IsNullOrEmpty(normQuery) && !string.IsNullOrEmpty(normCatalog) &&
                (normCatalog.IndexOf(normQuery, StringComparison.Ordinal) >= 0 ||
                 normQuery.IndexOf(normCatalog, StringComparison.Ordinal) >= 0 ||
                 (!string.IsNullOrEmpty(noAccentQuery) && !string.IsNullOrEmpty(noAccentCatalog) &&
                  (noAccentCatalog.IndexOf(noAccentQuery, StringComparison.Ordinal) >= 0 ||
                   noAccentQuery.IndexOf(noAccentCatalog, StringComparison.Ordinal) >= 0)));

            double baseScore;
            if (isExactMatch)
            {
                baseScore = 0.92;
            }
            else if (isSubstringMatch && jaccard >= 0.50)
            {
                baseScore = 0.78 + (jaccard * 0.10);
            }
            else if (isSubstringMatch)
            {
                baseScore = 0.76;
            }
            else if (jaccard >= 0.70)
            {
                baseScore = 0.75 + ((jaccard - 0.70) * 0.40);
            }
            else if (jaccard >= 0.40)
            {
                baseScore = 0.45 + ((jaccard - 0.40) * 0.90);
            }
            else
            {
                baseScore = jaccard * 0.90;
            }

            var numberBonus = 0.0;
            var hasMatchingNumber = queryLessonNum.HasValue && catalogLessonNum.HasValue && queryLessonNum.Value == catalogLessonNum.Value;
            if (hasMatchingNumber)
            {
                numberBonus = 0.05;
                if (jaccard > 0 && baseScore < 0.72)
                {
                    baseScore = 0.72;
                }
            }

            var confirmedBonus = isConfirmed ? 0.03 : 0.0;

            var periodAdjustment = 0.0;
            if (!string.IsNullOrWhiteSpace(queryPart) && !string.IsNullOrWhiteSpace(cat.PeriodLabel))
            {
                var qPartNorm = Regex.Replace(queryPart!.ToUpperInvariant(), @"\s+", string.Empty);
                var cPartNorm = Regex.Replace(cat.PeriodLabel!.ToUpperInvariant(), @"\s+", string.Empty);
                var qNumMatch = DigitRegex.Match(qPartNorm);
                var qNum = qNumMatch.Success ? qNumMatch.Value : null;
                var cNums = new HashSet<string>(StringComparer.Ordinal);
                foreach (Match m in DigitRegex.Matches(cPartNorm))
                {
                    cNums.Add(m.Value);
                }

                if (string.Equals(qPartNorm, cPartNorm, StringComparison.Ordinal))
                {
                    periodAdjustment = 0.02;
                }
                else if (!string.IsNullOrEmpty(qNum) && cNums.Contains(qNum!))
                {
                    periodAdjustment = 0.02;
                }
                else
                {
                    periodAdjustment = -0.25;
                }
            }

            var totalScore = Math.Max(0.0, Math.Min(1.0, baseScore + numberBonus + confirmedBonus + periodAdjustment));

            return new LessonMatchScoreResult
            {
                Score = Math.Round(totalScore, 4, MidpointRounding.AwayFromZero),
                Components = new LessonMatchComponents
                {
                    NumberMatch = hasMatchingNumber ? 1 : (queryLessonNum.HasValue && catalogLessonNum.HasValue ? -1 : 0),
                    TextSimilarity = Math.Round(baseScore, 4, MidpointRounding.AwayFromZero),
                    PeriodMatch = periodAdjustment,
                    IsConfirmed = isConfirmed
                }
            };
        }

        private static string StripDiacriticsLower(string? text)
        {
            if (string.IsNullOrWhiteSpace(text)) return string.Empty;
            return TeacherUtils.RemoveVietnameseDiacritics(text).ToLowerInvariant().Trim();
        }
    }
}
