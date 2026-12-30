using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text.RegularExpressions;

namespace AiOffice.Core.Teacher.Catalog
{
    /// <summary>
    /// Parses Vietnamese GDPT 2018 textbook lesson/unit headings and filters narrative false positives.
    /// </summary>
    public static class LessonHeadingParser
    {
        private static readonly Dictionary<char, int> RomanMap = new Dictionary<char, int>
        {
            ['i'] = 1,
            ['v'] = 5,
            ['x'] = 10,
            ['l'] = 50,
            ['c'] = 100,
            ['d'] = 500,
            ['m'] = 1000
        };

        private static readonly Regex RomanRegex = new Regex("^[ivxlcdm]+$", RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex FalsePositiveNarrativeRegex = new Regex(
            @"^(?:ở|như|xem|trong|về|tại|theo|sau|khi|làm|giải|chữa|chép|đối với|đọc lại|học sinh|hãy làm|các em làm)\s+",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        public static readonly Regex SubsectionPattern = new Regex(
            @"^(?:đọc|viết|nói và nghe|luyện từ và câu|vận dụng|góc sáng tạo|khám phá|thực hành|trò chơi|ghi nhớ|câu hỏi|bài tập|luyện tập|ôn tập và tự đánh giá)(?:\s*[:\-–—.]|\s*$)",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        public static readonly Regex BookNoisePattern = new Regex(
            @"^(?:mục lục|lời nói đầu|bảng tra cứu|hướng dẫn sử dụng|nhà xuất bản|bộ giáo dục|kết nối tri thức|chân trời sáng tạo|cánh diều|sách giáo khoa|trang\s*\d+)\b",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex LessonCommaRegex = new Regex(@"^bài\s*\d+\s*,", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex LessonLineRegex = new Regex(@"^(?:bài|bai)\s+([0-9]+|[ivxlcdm]+)(?:\s*[:\-–—.]\s*|\s+)(.*)$", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex StandaloneLessonRegex = new Regex(@"^(?:bài|bai)\s+([0-9]+|[ivxlcdm]+)[:\-–—.]?$", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex TopicLineRegex = new Regex(@"^(?:chủ đề|chu de|chủ điểm|chu diem)\s+([0-9]+|[ivxlcdm]+)(?:\s*[:\-–—.]\s*|\s+)(.*)$", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex PeriodLineRegex = new Regex(@"^(?:tiết|tiet)\s+([0-9]+)(?:\s*[:\-–—.]\s*|\s+)(.*)$", RegexOptions.IgnoreCase | RegexOptions.Compiled);

        public static int? RomanToInt(string? roman)
        {
            if (string.IsNullOrWhiteSpace(roman)) return null;
            var str = roman!.Trim().ToLowerInvariant();
            if (!RomanRegex.IsMatch(str)) return null;

            var result = 0;
            for (var i = 0; i < str.Length; i++)
            {
                var cur = RomanMap[str[i]];
                var next = i + 1 < str.Length ? RomanMap[str[i + 1]] : 0;
                if (next > 0 && cur < next)
                {
                    result += next - cur;
                    i++;
                }
                else
                {
                    result += cur;
                }
            }

            return result > 0 ? result : (int?)null;
        }

        public static bool IsFalsePositiveHeading(string? line)
        {
            if (string.IsNullOrWhiteSpace(line)) return true;
            var trimmed = line!.Trim();
            if (trimmed.Length < 3) return true;
            if (FalsePositiveNarrativeRegex.IsMatch(trimmed)) return true;
            if (BookNoisePattern.IsMatch(trimmed)) return true;
            if (LessonCommaRegex.IsMatch(trimmed)) return true;
            return false;
        }

        public static ParsedLessonHeading? ParseLessonHeading(string? line, string? nextLine = null)
        {
            if (string.IsNullOrWhiteSpace(line)) return null;
            var trimmed = line!.Trim();
            if (IsFalsePositiveHeading(trimmed)) return null;

            var headingType = "lesson";
            string? rawNum = null;
            var rawTitle = string.Empty;

            var match = LessonLineRegex.Match(trimmed);
            if (match.Success)
            {
                rawNum = match.Groups[1].Value;
                rawTitle = match.Groups[2].Value.Trim();
            }
            else
            {
                var standalone = StandaloneLessonRegex.Match(trimmed);
                if (standalone.Success)
                {
                    rawNum = standalone.Groups[1].Value;
                    if (!string.IsNullOrWhiteSpace(nextLine))
                    {
                        var nextTrimmed = nextLine!.Trim();
                        if (!IsFalsePositiveHeading(nextTrimmed) && !SubsectionPattern.IsMatch(nextTrimmed))
                        {
                            rawTitle = nextTrimmed;
                        }
                    }
                }
                else
                {
                    var topicMatch = TopicLineRegex.Match(trimmed);
                    if (topicMatch.Success)
                    {
                        headingType = "unit";
                        rawNum = topicMatch.Groups[1].Value;
                        rawTitle = topicMatch.Groups[2].Value.Trim();
                    }
                    else
                    {
                        var periodMatch = PeriodLineRegex.Match(trimmed);
                        if (periodMatch.Success)
                        {
                            headingType = "period";
                            rawNum = periodMatch.Groups[1].Value;
                            rawTitle = periodMatch.Groups[2].Value.Trim();
                        }
                    }
                }
            }

            if (string.IsNullOrEmpty(rawNum)) return null;

            int? lessonNumber = int.TryParse(rawNum, NumberStyles.Integer, CultureInfo.InvariantCulture, out var parsedInt)
                ? parsedInt
                : RomanToInt(rawNum);

            var cleanTitle = Regex.Replace(rawTitle, @"^[\s:\-–—.*#`_~]+", string.Empty);
            cleanTitle = Regex.Replace(cleanTitle, @"[\s:\-–—.*#`_~]+$", string.Empty).Trim();

            if (string.IsNullOrEmpty(cleanTitle) && headingType == "lesson")
            {
                cleanTitle = lessonNumber.HasValue ? $"Bài {lessonNumber.Value}" : $"Bài {rawNum}";
            }

            var normalizedTitle = TeacherUtils.NormalizeLessonTitle(cleanTitle);

            return new ParsedLessonHeading
            {
                IsHeading = true,
                HeadingType = headingType,
                LessonNumber = lessonNumber,
                RawNumber = rawNum!,
                Title = cleanTitle,
                NormalizedTitle = normalizedTitle,
                RawHeading = trimmed
            };
        }
    }
}
