using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;
using System.Text.Json;
using System.Text.RegularExpressions;
using AiOffice.Core.Teacher.Profile;

namespace AiOffice.Core.Teacher.Schedule
{
    /// <summary>
    /// Normalizes raw schedule rows, Vietnamese days/dates, subjects, lesson titles/parts,
    /// adjustments, specialist teacher markers, and constructs ScheduleItemV2 records.
    /// Port of src/teacher/schedule-parser/scheduleRowNormalizer.js and scheduleItemV2.js.
    /// </summary>
    public static class ScheduleRowNormalizer
    {
        private static readonly (string Key, string Canonical)[] DayMappings =
        {
            ("thứ hai", "Thứ Hai"),
            ("thu hai", "Thứ Hai"),
            ("thứ 2", "Thứ Hai"),
            ("thu 2", "Thứ Hai"),
            ("t2", "Thứ Hai"),
            ("hai", "Thứ Hai"),
            ("2", "Thứ Hai"),

            ("thứ ba", "Thứ Ba"),
            ("thu ba", "Thứ Ba"),
            ("thứ 3", "Thứ Ba"),
            ("thu 3", "Thứ Ba"),
            ("t3", "Thứ Ba"),
            ("ba", "Thứ Ba"),
            ("3", "Thứ Ba"),

            ("thứ tư", "Thứ Tư"),
            ("thu tu", "Thứ Tư"),
            ("thứ 4", "Thứ Tư"),
            ("thu 4", "Thứ Tư"),
            ("t4", "Thứ Tư"),
            ("tư", "Thứ Tư"),
            ("tu", "Thứ Tư"),
            ("4", "Thứ Tư"),

            ("thứ năm", "Thứ Năm"),
            ("thu nam", "Thứ Năm"),
            ("thứ 5", "Thứ Năm"),
            ("thu 5", "Thứ Năm"),
            ("t5", "Thứ Năm"),
            ("năm", "Thứ Năm"),
            ("nam", "Thứ Năm"),
            ("5", "Thứ Năm"),

            ("thứ sáu", "Thứ Sáu"),
            ("thu sau", "Thứ Sáu"),
            ("thứ 6", "Thứ Sáu"),
            ("thu 6", "Thứ Sáu"),
            ("t6", "Thứ Sáu"),
            ("sáu", "Thứ Sáu"),
            ("sau", "Thứ Sáu"),
            ("6", "Thứ Sáu"),

            ("thứ bảy", "Thứ Bảy"),
            ("thu bay", "Thứ Bảy"),
            ("thứ 7", "Thứ Bảy"),
            ("thu 7", "Thứ Bảy"),
            ("t7", "Thứ Bảy"),
            ("bảy", "Thứ Bảy"),
            ("bay", "Thứ Bảy"),
            ("7", "Thứ Bảy"),

            ("chủ nhật", "Chủ Nhật"),
            ("chu nhat", "Chủ Nhật"),
            ("cn", "Chủ Nhật")
        };

        private static readonly string[] WeekdayByDayOfWeek =
        {
            "Chủ Nhật", "Thứ Hai", "Thứ Ba", "Thứ Tư", "Thứ Năm", "Thứ Sáu", "Thứ Bảy"
        };

        private static readonly Regex RegexFullDate = new Regex(@"(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{4})", RegexOptions.Compiled);
        private static readonly Regex RegexPartialDate = new Regex(@"(\d{1,2})[\/\-](\d{1,2})", RegexOptions.Compiled);
        private static readonly Regex RegexPeriodDigits = new Regex(@"\b(\d+)\b", RegexOptions.Compiled);

        private static readonly Regex RegexSpecialistExplicit = new Regex(@"\b(?:gvbm|giáo\s+viên\s+bộ\s+môn)\b", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex RegexSpecialistParen = new Regex(@"\(\s*(?:cô|thầy|đc|đ\/c|gv)\s+(?!giáo\b|cô\b)[\p{L}0-9\s\.]{1,30}?\s*(?:dạy|soạn\s*giảng|soạn)?\s*\)", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex RegexSpecialistShortTeach = new Regex(@"^(?:cô|thầy|đc|đ\/c|gv)\s+(?!giáo\b|cô\b)[\p{L}0-9\s\.]{1,25}\s+(?:dạy|soạn\s*giảng|soạn)$", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex RegexSpecialistShortDc = new Regex(@"^(?:đc|đ\/c)\s+[\p{L}0-9\s\.]{1,20}$", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex RegexSpecialistAction = new Regex(@"\b(?:dạy|soạn\s*giảng)\b", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex RegexSpecialistRole = new Regex(@"(?:\bđc\b|\bđ\/c\b|\bgvbm\b)", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex RegexGvbmDay = new Regex(@"gvbm\s*dạy", RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex RegexLessonNumber = new Regex(@"^bài\s*(\d+)[\s:\-.]*", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex RegexLessonPartExplicit = new Regex(@"(?:[\(\[\{]\s*(?:tiết|tiet|t)\s*(\d+)\s*[\)\]\}]|\b(?:tiết|tiet|t)\s*(\d+)\b)", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex RegexLessonPartParenNumeric = new Regex(@"[\(\[\{]\s*(\d{1,2})\s*[\)\]\}]", RegexOptions.Compiled);

        private static readonly Regex RegexGddp = new Regex(@"(?:tích\s*hợp\s*)?gdđp\s*[:\-–—]?\s*(.*)", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex RegexProvince = new Regex(@"(?:tỉnh|thành\s*phố)\s+([\p{L}\s]+?)(?:$|[\,\.\;])", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex RegexStemAdj = new Regex(@"(?:bài\s*học\s*)?stem(?:\s*[\(\[\{]\s*(?:tiết|tiet|t)?\s*(\d+)\s*[\)\]\}])?", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex RegexExtraSubjectSuffix = new Regex(@"[-–—]\s*(?:TC|AI|STEM|QCN|QPAN|KNS|TH)\b.*$", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex RegexHoliday = new Regex(@"^(?:nghỉ\s*(?:lễ|tết|học|bù|giỗ\s*tổ)|ngày\s*nghỉ)\b", RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex RegexTagStem = new Regex(@"\bSTEM\b", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex RegexTagQcn = new Regex(@"\bQCN\b", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex RegexTagQpan = new Regex(@"\bQPAN\b", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex RegexTagKns = new Regex(@"\bKNS\b", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex RegexTagTh = new Regex(@"(?:[\(\[\-–—]\s*TH\b|\bTH\b)", RegexOptions.Compiled);

        private static readonly Regex RegexWeekNumber = new Regex(@"(?:kế\s*hoạch\s*dạy\s*học\s*|ke\s*hoach\s*day\s*hoc\s*|lịch\s*báo\s*giảng\s*|lich\s*bao\s*giang\s*)?(?:tuần|tuan)\s*[:\-]?\s*(\d{1,2})\b", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex RegexDateRange = new Regex(@"(?:từ|tu)?\s*(?:ngày|ngay)?\s*(\d{1,2}[\/\-\.]\d{1,2}(?:[\/\-\.]\d{4})?)\s+(?:đến|den|-|–|—)\s+(?:hết\s+ngày\s+|het\s+ngay\s+|ngày\s+|ngay\s+)?(\d{1,2}[\/\-\.]\d{1,2}(?:[\/\-\.]\d{4})?)", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex RegexDateParts = new Regex(@"(\d{1,2})[\/\-\.](\d{1,2})(?:[\/\-\.](\d{4}))?", RegexOptions.Compiled);
        private static readonly Regex RegexYear4 = new Regex(@"\b(19\d{2}|20\d{2})\b", RegexOptions.Compiled);
        private static readonly Regex RegexGradeHint = new Regex(@"(?:^|[\s,\(\-\|;])(?:lớp|lop|khối|khoi)\s*[:\-]?\s*(\d{1,2})([A-Za-z0-9]{0,4})\b", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex RegexTeacherName = new Regex(@"(?:giáo\s*viên(?:\s*chủ\s*nhiệm)?|giao\s*vien(?:\s*chu\s*nhiem)?|gvcn|gv\s*soạn|người\s*soạn|nguoi\s*soan|họ\s*(?:và|&)\s*tên(?:\s*(?:gv|giáo\s*viên))?)\s*[:\-]\s*([^\r\n;|]+)", RegexOptions.IgnoreCase | RegexOptions.Compiled);

        public static string DetectFileSignature(byte[]? buffer)
        {
            if (buffer == null || buffer.Length < 4) return "UNKNOWN";
            if (TeacherUtils.ValidateFileSignature(buffer, "docx")) return "DOCX";
            if (TeacherUtils.ValidateFileSignature(buffer, "pdf")) return "PDF";
            return "UNKNOWN";
        }

        public static bool IsLeapYear(int year)
        {
            return (year % 4 == 0 && year % 100 != 0) || (year % 400 == 0);
        }

        public static bool IsValidCalendarDate(int year, int month, int day)
        {
            if (year < 1 || month < 1 || month > 12 || day < 1 || day > 31) return false;
            var daysInMonth = new[] { 31, IsLeapYear(year) ? 29 : 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31 };
            return day <= daysInMonth[month - 1];
        }

        public static string NormalizeDayOfWeek(string? val)
        {
            if (string.IsNullOrWhiteSpace(val)) return string.Empty;
            var cleaned = Regex.Replace(val!.Normalize(NormalizationForm.FormC).ToLowerInvariant(), @"[\(\)\-_]", " ").Trim();
            cleaned = Regex.Replace(cleaned, @"\s+", " ");

            foreach (var mapping in DayMappings)
            {
                if (cleaned == mapping.Key)
                {
                    return mapping.Canonical;
                }
            }

            foreach (var mapping in DayMappings)
            {
                if (cleaned.StartsWith(mapping.Key + " ", StringComparison.Ordinal) ||
                    cleaned.StartsWith(mapping.Key + "(", StringComparison.Ordinal))
                {
                    return mapping.Canonical;
                }
            }

            return string.Empty;
        }

        public static NormalizedDateInfo NormalizeDate(string? val, int? headingYear = null)
        {
            if (string.IsNullOrWhiteSpace(val))
            {
                return new NormalizedDateInfo();
            }

            var cleaned = val!.Trim();
            var fullMatch = RegexFullDate.Match(cleaned);
            if (fullMatch.Success)
            {
                var day = int.Parse(fullMatch.Groups[1].Value, CultureInfo.InvariantCulture);
                var month = int.Parse(fullMatch.Groups[2].Value, CultureInfo.InvariantCulture);
                var year = int.Parse(fullMatch.Groups[3].Value, CultureInfo.InvariantCulture);
                if (!IsValidCalendarDate(year, month, day))
                {
                    return new NormalizedDateInfo
                    {
                        Date = string.Empty,
                        YearKnown = true,
                        RawDate = cleaned,
                        InvalidDate = true,
                        Year = year,
                        Month = month,
                        Day = day
                    };
                }

                return new NormalizedDateInfo
                {
                    Date = FormatIsoDate(year, month, day),
                    YearKnown = true,
                    RawDate = cleaned,
                    InvalidDate = false,
                    Year = year,
                    Month = month,
                    Day = day
                };
            }

            var partMatch = RegexPartialDate.Match(cleaned);
            if (partMatch.Success)
            {
                var day = int.Parse(partMatch.Groups[1].Value, CultureInfo.InvariantCulture);
                var month = int.Parse(partMatch.Groups[2].Value, CultureInfo.InvariantCulture);

                if (headingYear.HasValue && headingYear.Value > 0)
                {
                    var y = headingYear.Value;
                    if (!IsValidCalendarDate(y, month, day))
                    {
                        return new NormalizedDateInfo
                        {
                            Date = string.Empty,
                            YearKnown = true,
                            RawDate = cleaned,
                            InvalidDate = true,
                            Year = y,
                            Month = month,
                            Day = day
                        };
                    }

                    return new NormalizedDateInfo
                    {
                        Date = FormatIsoDate(y, month, day),
                        YearKnown = true,
                        RawDate = cleaned,
                        InvalidDate = false,
                        Year = y,
                        Month = month,
                        Day = day
                    };
                }

                var validMonthDay = month >= 1 && month <= 12 && day >= 1 && day <= 31;
                return new NormalizedDateInfo
                {
                    Date = string.Empty,
                    YearKnown = false,
                    RawDate = cleaned,
                    InvalidDate = !validMonthDay,
                    Month = month,
                    Day = day
                };
            }

            return new NormalizedDateInfo
            {
                Date = string.Empty,
                YearKnown = false,
                RawDate = cleaned,
                InvalidDate = false
            };
        }

        public static string NormalizeScheduleDate(string? val, int? headingYear = null)
        {
            return NormalizeDate(val, headingYear).Date;
        }

        public static bool DetectSpecialistMarker(string? text)
        {
            if (string.IsNullOrWhiteSpace(text)) return false;
            var t = text!.Normalize(NormalizationForm.FormC).Trim();

            if (RegexSpecialistExplicit.IsMatch(t)) return true;
            if (RegexSpecialistParen.IsMatch(t)) return true;
            if (t.Length <= 35 && RegexSpecialistShortTeach.IsMatch(t)) return true;
            if (t.Length <= 25 && RegexSpecialistShortDc.IsMatch(t)) return true;
            if (RegexSpecialistAction.IsMatch(t) && RegexSpecialistRole.IsMatch(t)) return true;

            return false;
        }

        public static SpecialistDetectionResult DetectGvbmSpecialist(string? rawSubject = null, string? rawTitle = null, string? rawAdjustment = null)
        {
            var isSpecialist = DetectSpecialistMarker(rawTitle) ||
                               DetectSpecialistMarker(rawAdjustment) ||
                               DetectSpecialistMarker(rawSubject);
            return new SpecialistDetectionResult
            {
                IsSpecialist = isSpecialist,
                ShouldGenerate = !isSpecialist,
                TeacherType = isSpecialist ? "specialist" : "homeroom",
                CleanTitle = rawTitle ?? string.Empty
            };
        }

        public static void SetParseConfidence(NormalizedScheduleRow? row, double value)
        {
            if (row == null) return;
            row.ParseConfidence = ClampRound2(value);
        }

        public static void SetParseConfidence(ScheduleItemV2? item, double value)
        {
            if (item == null) return;
            item.ParseConfidence = ClampRound2(value);
        }

        public static double CalculateRowConfidence(
            string? dayOfWeek,
            string? date,
            int? periodNumber,
            string? subject,
            string? lessonTitle,
            bool isSpecialist = false)
        {
            var dayConf = !string.IsNullOrWhiteSpace(dayOfWeek) ? 1.0 : 0.0;
            var dateConf = !string.IsNullOrWhiteSpace(date) ? 1.0 : 0.25;
            var periodConf = periodNumber.HasValue && periodNumber.Value > 0 ? 1.0 : 0.0;
            var subjectConf = !string.IsNullOrWhiteSpace(subject) ? 1.0 : 0.0;
            var titleConf = !string.IsNullOrWhiteSpace(lessonTitle) ? 1.0 : (isSpecialist ? 0.90 : 0.0);

            var total = (dateConf * 0.2) + (dayConf * 0.2) + (periodConf * 0.25) + (subjectConf * 0.2) + (titleConf * 0.15);
            return ClampRound2(total);
        }

        public static NormalizedScheduleRow NormalizeScheduleRow(
            string? rawDay = null,
            string? rawDate = null,
            string? rawPeriod = null,
            string? rawSubject = null,
            string? rawTitle = null,
            string? rawAdjustment = null,
            int? headingYear = null,
            bool isDayMerged = false,
            bool isDateMerged = false,
            int tableIndex = 0,
            int rowIndex = 0,
            IReadOnlyList<string>? rawCells = null)
        {
            var safeDay = (rawDay ?? string.Empty).Trim();
            var safeDate = (rawDate ?? string.Empty).Trim();
            var safePeriod = (rawPeriod ?? string.Empty).Trim();
            var safeTitle = (rawTitle ?? string.Empty).Trim();
            var subject = (rawSubject ?? string.Empty).Trim();
            var adjustment = (rawAdjustment ?? string.Empty).Trim();

            var dayOfWeek = NormalizeDayOfWeek(safeDay);
            var dateInfo = NormalizeDate(safeDate, headingYear);
            var date = dateInfo.Date;

            var warnings = new List<string>();
            if (dateInfo.InvalidDate)
            {
                warnings.Add("INVALID_DATE");
            }
            else if (!string.IsNullOrEmpty(safeDate) && !dateInfo.YearKnown)
            {
                warnings.Add("DATE_YEAR_UNKNOWN");
            }

            if (HasDayDateMismatch(dayOfWeek, dateInfo))
            {
                warnings.Add("DAY_DATE_MISMATCH");
            }

            if (isDayMerged) warnings.Add("MERGED_DAY_PROPAGATED");
            if (isDateMerged) warnings.Add("MERGED_DATE_PROPAGATED");
            if (string.IsNullOrEmpty(dayOfWeek)) warnings.Add("DAY_MISSING");

            int? periodNumber = null;
            var periodMatch = RegexPeriodDigits.Match(safePeriod);
            if (periodMatch.Success && int.TryParse(periodMatch.Groups[1].Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out var parsedP))
            {
                periodNumber = parsedP;
            }

            var isSpecialistInTitle = DetectSpecialistMarker(safeTitle);
            var isSpecialistInAdj = DetectSpecialistMarker(adjustment);
            var isSpecialistInSubj = DetectSpecialistMarker(subject);
            var isSpecialist = isSpecialistInTitle || isSpecialistInAdj || isSpecialistInSubj;

            string lessonTitle;
            var lessonPart = string.Empty;
            if (isSpecialist && (string.IsNullOrEmpty(safeTitle) || isSpecialistInTitle))
            {
                lessonTitle = string.IsNullOrEmpty(safeTitle) ? "GVBM dạy" : safeTitle;
            }
            else
            {
                var extracted = TeacherUtils.ExtractLessonPartAndTitle(safeTitle);
                lessonTitle = extracted.Title.Trim();
                lessonPart = !string.IsNullOrWhiteSpace(extracted.LessonPart)
                    ? TeacherUtils.NormalizePeriodLabel(extracted.LessonPart)
                    : string.Empty;
            }

            var teacherType = isSpecialist ? "specialist" : "homeroom";
            var shouldGenerate = !isSpecialist;

            var dateConf = 1.0;
            if (string.IsNullOrEmpty(date))
            {
                dateConf = dateInfo.InvalidDate ? 0.0 : (!string.IsNullOrEmpty(safeDate) ? 0.25 : 0.0);
            }
            else if (!dateInfo.YearKnown)
            {
                dateConf = 0.75;
            }
            else if (isDateMerged)
            {
                dateConf = 0.90;
            }

            var dayConf = 1.0;
            if (string.IsNullOrEmpty(dayOfWeek)) dayConf = 0.0;
            else if (isDayMerged) dayConf = 0.90;

            var periodConf = periodNumber.HasValue && periodNumber.Value > 0 ? 1.0 : 0.0;
            var subjectConf = !string.IsNullOrEmpty(subject) ? 1.0 : 0.0;
            var titleConf = !string.IsNullOrEmpty(lessonTitle) ? 1.0 : (isSpecialist ? 0.90 : 0.0);

            var totalConfidence = ClampRound2((dateConf * 0.2) + (dayConf * 0.2) + (periodConf * 0.25) + (subjectConf * 0.2) + (titleConf * 0.15));
            if (totalConfidence < 0.75)
            {
                warnings.Add("LOW_PARSE_CONFIDENCE");
            }

            var rawParts = new List<string>();
            if (!string.IsNullOrEmpty(safeDay)) rawParts.Add(safeDay);
            if (!string.IsNullOrEmpty(safeDate)) rawParts.Add(safeDate);
            if (!string.IsNullOrEmpty(safePeriod)) rawParts.Add(safePeriod);
            if (!string.IsNullOrEmpty(subject)) rawParts.Add(subject);
            if (!string.IsNullOrEmpty(safeTitle)) rawParts.Add(safeTitle);
            if (!string.IsNullOrEmpty(adjustment)) rawParts.Add(adjustment);
            var rawText = string.Join(" | ", rawParts);

            var parseNotes = JsonSerializer.Serialize(new
            {
                confidence = new
                {
                    date = dateConf,
                    day = dayConf,
                    period = periodConf,
                    subject = subjectConf,
                    lessonTitle = titleConf
                },
                dateInfo = new
                {
                    yearKnown = dateInfo.YearKnown,
                    rawDate = dateInfo.RawDate,
                    invalidDate = dateInfo.InvalidDate
                },
                warnings,
                isSpecialist,
                source = new
                {
                    tableIndex,
                    rowIndex
                }
            });

            return new NormalizedScheduleRow
            {
                Date = date,
                DayOfWeek = dayOfWeek,
                PeriodNumber = periodNumber,
                Subject = subject,
                LessonTitle = lessonTitle,
                LessonPart = lessonPart,
                Adjustment = adjustment,
                TeacherType = teacherType,
                IsSpecialist = isSpecialist,
                ShouldGenerate = shouldGenerate,
                ParseConfidence = totalConfidence,
                RawText = rawText,
                ParseNotes = parseNotes,
                DateInfo = dateInfo,
                Warnings = warnings,
                RawCells = rawCells != null ? new List<string>(rawCells) : new List<string>()
            };
        }

        /// <summary>
        /// Normalizes subject names into canonical form and extracts tags via TeacherUtils.NormalizeSubjectV2
        /// plus extended pedagogical tags (STEM, QCN, QPAN, KNS, TH).
        /// </summary>
        public static SubjectNormalizationResult NormalizeSubjectV2(string? rawSubject)
        {
            if (string.IsNullOrWhiteSpace(rawSubject))
            {
                return new SubjectNormalizationResult();
            }

            var originalSubject = Regex.Replace(rawSubject!.Normalize(NormalizationForm.FormC).Trim(), @"\s+", " ");
            var canonicalSubject = TeacherUtils.NormalizeSubjectV2(originalSubject, out var tags);

            AddTagIfMatched(tags, originalSubject, RegexTagStem, "STEM");
            AddTagIfMatched(tags, originalSubject, RegexTagQcn, "QCN");
            AddTagIfMatched(tags, originalSubject, RegexTagQpan, "QPAN");
            AddTagIfMatched(tags, originalSubject, RegexTagKns, "KNS");
            AddTagIfMatched(tags, originalSubject, RegexTagTh, "TH");

            if (RegexExtraSubjectSuffix.IsMatch(canonicalSubject))
            {
                var stripped = RegexExtraSubjectSuffix.Replace(canonicalSubject, string.Empty).Trim();
                canonicalSubject = TeacherUtils.NormalizeSubjectV2(stripped, out _);
            }

            canonicalSubject = ApplyExtraSubjectAliases(canonicalSubject);

            return new SubjectNormalizationResult
            {
                CanonicalSubject = canonicalSubject,
                OriginalSubject = originalSubject,
                Tags = tags.Distinct(StringComparer.OrdinalIgnoreCase).ToList()
            };
        }

        /// <summary>
        /// Extracts lesson number, lesson part (T1..T4), and normalized title while strictly preserving
        /// Vietnamese titles such as "Cô giáo dạy em điều hay".
        /// </summary>
        public static LessonNumberAndPartResult ExtractLessonNumberAndPart(string? rawTitle)
        {
            if (string.IsNullOrWhiteSpace(rawTitle))
            {
                return new LessonNumberAndPartResult();
            }

            var originalTrimmed = rawTitle!.Normalize(NormalizationForm.FormC).Trim();
            var str = originalTrimmed;
            int? lessonNumber = null;
            string? lessonPart = null;

            var numMatch = RegexLessonNumber.Match(str);
            if (numMatch.Success && int.TryParse(numMatch.Groups[1].Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out var num))
            {
                lessonNumber = num;
                str = str.Substring(numMatch.Length).Trim();
            }

            var partMatch = RegexLessonPartExplicit.Match(str);
            if (!partMatch.Success)
            {
                partMatch = RegexLessonPartParenNumeric.Match(str);
            }

            if (partMatch.Success)
            {
                var rawNum = !string.IsNullOrEmpty(partMatch.Groups[1].Value)
                    ? partMatch.Groups[1].Value
                    : (partMatch.Groups.Count > 2 ? partMatch.Groups[2].Value : string.Empty);

                if (int.TryParse(rawNum, NumberStyles.Integer, CultureInfo.InvariantCulture, out var pNum) && pNum >= 1 && pNum <= 20)
                {
                    lessonPart = "T" + pNum.ToString(CultureInfo.InvariantCulture);
                    var before = str.Substring(0, partMatch.Index);
                    var after = str.Substring(partMatch.Index + partMatch.Length);
                    str = (before + " " + after).Trim();
                    str = Regex.Replace(str, @"^[\s:\-–—]+", string.Empty);
                    str = Regex.Replace(str, @"[\s:\-–—]+$", string.Empty);
                    str = Regex.Replace(str, @"\s+", " ").Trim();
                }
            }

            str = Regex.Replace(str, @"^[:\-–—\.]+\s*", string.Empty);
            str = Regex.Replace(str, @"\s*[:\-–—\.]+$", string.Empty).Trim();

            return new LessonNumberAndPartResult
            {
                LessonNumber = lessonNumber,
                LessonPart = lessonPart,
                NormalizedTitle = string.IsNullOrEmpty(str) ? originalTrimmed : str
            };
        }

        public static ParsedAdjustment ParseAdjustmentsV2(string? rawAdjustment = null)
        {
            if (string.IsNullOrWhiteSpace(rawAdjustment))
            {
                return new ParsedAdjustment();
            }

            var trimmed = rawAdjustment!.Normalize(NormalizationForm.FormC).Trim();

            var gddpMatch = RegexGddp.Match(trimmed);
            if (gddpMatch.Success)
            {
                var topic = gddpMatch.Groups[1].Value.Trim();
                var provinceMatch = RegexProvince.Match(topic);
                return new ParsedAdjustment
                {
                    Type = "local_education",
                    Topic = topic,
                    IntegrationPart = null,
                    Province = provinceMatch.Success ? provinceMatch.Groups[1].Value.Trim() : "Bắc Ninh",
                    SourceRequired = true,
                    Raw = trimmed
                };
            }

            var stemMatch = RegexStemAdj.Match(trimmed);
            if (stemMatch.Success)
            {
                var partGroup = stemMatch.Groups[1].Value;
                var part = !string.IsNullOrEmpty(partGroup) && int.TryParse(partGroup, NumberStyles.Integer, CultureInfo.InvariantCulture, out var pNum)
                    ? "T" + pNum.ToString(CultureInfo.InvariantCulture)
                    : "T1";
                return new ParsedAdjustment
                {
                    Type = "stem",
                    Topic = trimmed,
                    IntegrationPart = part,
                    Province = null,
                    SourceRequired = true,
                    Raw = trimmed
                };
            }

            return new ParsedAdjustment
            {
                Type = "other",
                Topic = trimmed,
                IntegrationPart = null,
                Province = null,
                SourceRequired = false,
                Raw = trimmed
            };
        }

        public static bool MatchesSpecialistSubject(string? candidateSubject, string? targetSubject)
        {
            return TeacherUtils.MatchesSpecialistSubject(candidateSubject, targetSubject);
        }

        public static ScheduleItemV2 CreateScheduleItemV2(
            string? id = null,
            IEnumerable<string>? rawCells = null,
            int sourceTable = 0,
            int sourceRow = 0,
            string? teachingDate = null,
            string? dayOfWeek = null,
            int schedulePeriod = 1,
            string? rawSubject = null,
            string? rawTitle = null,
            string? rawAdjustment = null,
            TeachingProfileV2? profile = null,
            NormalizedDateInfo? dateInfo = null,
            List<string>? rowWarnings = null,
            string? parseReason = null,
            double parseConfidence = 0.95)
        {
            var itemId = !string.IsNullOrWhiteSpace(id) ? id! : Guid.NewGuid().ToString();
            var safeRawSubject = (rawSubject ?? string.Empty).Normalize(NormalizationForm.FormC).Trim();
            var safeRawTitle = (rawTitle ?? string.Empty).Normalize(NormalizationForm.FormC).Trim();
            var safeRawAdj = (rawAdjustment ?? string.Empty).Normalize(NormalizationForm.FormC).Trim();
            var safeTeachingDate = teachingDate ?? string.Empty;
            var safeDayOfWeek = dayOfWeek ?? string.Empty;

            var subjNorm = NormalizeSubjectV2(safeRawSubject);
            var canonicalSubject = subjNorm.CanonicalSubject;
            var originalSubject = subjNorm.OriginalSubject;
            var tags = subjNorm.Tags;

            var titleInfo = ExtractLessonNumberAndPart(safeRawTitle);
            var parsedAdjustments = ParseAdjustmentsV2(safeRawAdj);

            if (string.Equals(parsedAdjustments.Type, "stem", StringComparison.Ordinal))
            {
                AddTagIfMissing(tags, "STEM");
            }
            else if (string.Equals(parsedAdjustments.Type, "local_education", StringComparison.Ordinal))
            {
                AddTagIfMissing(tags, "GDĐP");
            }
            AddTagIfMatched(tags, safeRawAdj, RegexTagQcn, "QCN");
            AddTagIfMatched(tags, safeRawAdj, RegexTagQpan, "QPAN");
            AddTagIfMatched(tags, safeRawAdj, RegexTagKns, "KNS");

            var isSpecialistMarker =
                DetectSpecialistMarker(safeRawTitle) ||
                DetectSpecialistMarker(safeRawAdj) ||
                DetectSpecialistMarker(safeRawSubject) ||
                RegexGvbmDay.IsMatch(safeRawTitle);

            var isSpecialist = isSpecialistMarker;
            var specialistReasonCode = string.Empty;
            var specialistReasonMessage = string.Empty;

            var matchedSpecKey = FindMatchedSpecialistTeacherKey(profile, canonicalSubject, originalSubject, safeRawSubject);
            if (isSpecialistMarker)
            {
                specialistReasonCode = "SPECIALIST_MARKER";
                specialistReasonMessage = "Dòng ghi nhận giáo viên bộ môn phụ trách (GVBM dạy / soạn giảng)";
            }
            else if (!string.IsNullOrEmpty(matchedSpecKey))
            {
                isSpecialist = true;
                var teacherLabel = profile != null && profile.SpecialistTeachers.TryGetValue(matchedSpecKey!, out var tn) && !string.IsNullOrWhiteSpace(tn)
                    ? tn
                    : "GVBM";
                specialistReasonCode = "PROFILE_SPECIALIST_TEACHER_LIST";
                specialistReasonMessage = $"Môn {(string.IsNullOrEmpty(canonicalSubject) ? matchedSpecKey : canonicalSubject)} thuộc danh sách phân công GVBM ({teacherLabel})";
            }
            else if (IsSpecialistByOwnership(profile, canonicalSubject, originalSubject, safeRawSubject))
            {
                isSpecialist = true;
                specialistReasonCode = "PROFILE_SPECIALIST_OWNERSHIP";
                specialistReasonMessage = $"Môn {canonicalSubject} thuộc phân công giáo viên bộ môn theo hồ sơ dạy học";
            }

            var isHoliday = !isSpecialist && (RegexHoliday.IsMatch(safeRawTitle) || RegexHoliday.IsMatch(safeRawSubject));

            var classification = isHoliday
                ? new LessonTypeResolution
                {
                    LessonType = "holiday",
                    ComponentType = "non_instructional",
                    Confidence = 0.98,
                    Reason = "Ngày nghỉ / lễ không tổ chức dạy học"
                }
                : LessonTypeResolver.ResolveLessonType(
                    canonicalSubject,
                    originalSubject,
                    titleInfo.NormalizedTitle,
                    safeRawTitle,
                    titleInfo.LessonPart,
                    tags,
                    safeRawAdj,
                    isSpecialist);

            var generationPolicy = "GENERATE";
            var sourcePolicy = "textbook";
            var teacherOwnership = isSpecialist ? "specialist" : "homeroom";
            var shouldGenerate = true;
            var requiresInput = false;
            var issues = new List<ScheduleIssue>();

            if (isSpecialist)
            {
                generationPolicy = "SKIP_SPECIALIST";
                sourcePolicy = "none";
                shouldGenerate = false;
            }
            else if (isHoliday)
            {
                generationPolicy = "SKIP_HOLIDAY";
                sourcePolicy = "none";
                shouldGenerate = false;
            }
            else
            {
                if (tags.Any(t => string.Equals(t, "TC", StringComparison.OrdinalIgnoreCase)))
                {
                    sourcePolicy = "reinforcement";
                }
                else if (string.Equals(canonicalSubject, "HĐTN", StringComparison.OrdinalIgnoreCase))
                {
                    sourcePolicy = "school_rule";
                }
                else if (string.Equals(canonicalSubject, "Thư viện", StringComparison.OrdinalIgnoreCase))
                {
                    sourcePolicy = "library_policy";
                    var libPolicy = !string.IsNullOrWhiteSpace(profile?.LibraryPolicy)
                        ? profile!.LibraryPolicy
                        : profile?.SpecialLessonRules?.LibraryPolicy;
                    if (string.IsNullOrWhiteSpace(libPolicy))
                    {
                        requiresInput = true;
                        issues.Add(new ScheduleIssue
                        {
                            Code = "LIBRARY_POLICY_MISSING",
                            Severity = "warning",
                            Message = "Chưa cấu hình quy ước cho tiết thư viện (chuẩn bị hay hoạt động đọc sách)."
                        });
                    }
                }
                else if (string.Equals(parsedAdjustments.Type, "local_education", StringComparison.Ordinal))
                {
                    sourcePolicy = "local_resource";
                }
                else if (string.Equals(parsedAdjustments.Type, "stem", StringComparison.Ordinal))
                {
                    sourcePolicy = "stem_resource";
                }

                if (tags.Any(t => string.Equals(t, "AI", StringComparison.OrdinalIgnoreCase)))
                {
                    if (string.IsNullOrWhiteSpace(profile?.SpecialLessonRules?.AiTagPolicy))
                    {
                        issues.Add(new ScheduleIssue
                        {
                            Code = "AI_TAG_UNRESOLVED",
                            Severity = "warning",
                            Message = "Nhãn 'AI' trong tiết tăng cường chưa được định nghĩa trong hồ sơ dạy học."
                        });
                    }
                }
            }

            var cellList = rawCells != null ? rawCells.ToList() : new List<string>();
            var warnings = rowWarnings != null ? new List<string>(rowWarnings) : new List<string>();
            if (dateInfo != null)
            {
                if (dateInfo.InvalidDate && !warnings.Contains("INVALID_DATE"))
                {
                    warnings.Add("INVALID_DATE");
                }
                else if (!string.IsNullOrEmpty(dateInfo.RawDate) && !dateInfo.YearKnown && !warnings.Contains("DATE_YEAR_UNKNOWN"))
                {
                    warnings.Add("DATE_YEAR_UNKNOWN");
                }
                if (HasDayDateMismatch(safeDayOfWeek, dateInfo) && !warnings.Contains("DAY_DATE_MISMATCH"))
                {
                    warnings.Add("DAY_DATE_MISMATCH");
                }
            }

            var rawParts = new List<string>();
            if (!string.IsNullOrEmpty(safeDayOfWeek)) rawParts.Add(safeDayOfWeek);
            if (!string.IsNullOrEmpty(safeTeachingDate)) rawParts.Add(safeTeachingDate);
            rawParts.Add(schedulePeriod.ToString(CultureInfo.InvariantCulture));
            if (!string.IsNullOrEmpty(originalSubject)) rawParts.Add(originalSubject);
            if (!string.IsNullOrEmpty(safeRawTitle)) rawParts.Add(safeRawTitle);
            if (!string.IsNullOrEmpty(safeRawAdj)) rawParts.Add(safeRawAdj);

            return new ScheduleItemV2
            {
                Id = itemId,
                RawCells = cellList,
                SourceTable = sourceTable,
                SourceRow = sourceRow,
                TeachingDate = safeTeachingDate,
                DayOfWeek = safeDayOfWeek,
                SchedulePeriod = schedulePeriod,
                OriginalSubject = originalSubject,
                CanonicalSubject = canonicalSubject,
                OriginalLessonTitle = safeRawTitle,
                NormalizedLessonTitle = titleInfo.NormalizedTitle,
                LessonNumber = titleInfo.LessonNumber,
                LessonPart = titleInfo.LessonPart,
                LessonType = classification.LessonType,
                ComponentType = classification.ComponentType,
                Tags = tags,
                RawAdjustments = safeRawAdj,
                ParsedAdjustments = parsedAdjustments,
                GenerationPolicy = generationPolicy,
                SourcePolicy = sourcePolicy,
                TeacherOwnership = teacherOwnership,
                ShouldGenerate = shouldGenerate,
                ParseConfidence = ClampRound2(parseConfidence),
                ParseReason = !string.IsNullOrWhiteSpace(parseReason)
                    ? parseReason!
                    : "Tự động trích xuất từ bảng DOCX qua OOXML cell mapping",
                ClassificationConfidence = classification.Confidence,
                ClassificationReason = classification.Reason,
                IsSpecialist = isSpecialist,
                SpecialistReason = isSpecialist
                    ? new SpecialistReason { Code = specialistReasonCode, Message = specialistReasonMessage }
                    : null,
                RequiresInput = requiresInput,
                Issues = issues,
                Warnings = warnings,
                DateInfo = dateInfo,
                RawText = string.Join(" | ", rawParts)
            };
        }

        /// <summary>
        /// Extracts weekNumber, startDate, endDate, headingYear, gradeHint, className, and teacherName
        /// from heading lines (shared between DOCX and PDF parsers).
        /// </summary>
        public static ScheduleMetadata ExtractScheduleHeadingMetadata(IEnumerable<string> lines)
        {
            var meta = new ScheduleMetadata();
            if (lines == null) return meta;

            foreach (var rawLine in lines)
            {
                if (string.IsNullOrWhiteSpace(rawLine)) continue;
                var text = rawLine.Normalize(NormalizationForm.FormC).Trim();

                if (!meta.WeekNumber.HasValue)
                {
                    var wMatch = RegexWeekNumber.Match(text);
                    if (wMatch.Success && int.TryParse(wMatch.Groups[1].Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out var wNum))
                    {
                        if (wNum >= 1 && wNum <= 60)
                        {
                            meta.WeekNumber = wNum;
                        }
                    }
                }

                if (!meta.HeadingYear.HasValue)
                {
                    var ym = RegexYear4.Match(text);
                    if (ym.Success && int.TryParse(ym.Groups[1].Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out var yVal))
                    {
                        meta.HeadingYear = yVal;
                    }
                }

                if (string.IsNullOrEmpty(meta.StartDate))
                {
                    var dMatch = RegexDateRange.Match(text);
                    if (dMatch.Success)
                    {
                        var yearOnLine = RegexYear4.Match(text);
                        if (yearOnLine.Success && int.TryParse(yearOnLine.Groups[1].Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out var lineYear))
                        {
                            meta.HeadingYear = lineYear;
                        }

                        var startParts = RegexDateParts.Match(dMatch.Groups[1].Value);
                        var endParts = RegexDateParts.Match(dMatch.Groups[2].Value);
                        if (startParts.Success && endParts.Success)
                        {
                            var startD = int.Parse(startParts.Groups[1].Value, CultureInfo.InvariantCulture);
                            var startM = int.Parse(startParts.Groups[2].Value, CultureInfo.InvariantCulture);
                            int? yStart = startParts.Groups[3].Success
                                ? int.Parse(startParts.Groups[3].Value, CultureInfo.InvariantCulture)
                                : meta.HeadingYear;

                            var endD = int.Parse(endParts.Groups[1].Value, CultureInfo.InvariantCulture);
                            var endM = int.Parse(endParts.Groups[2].Value, CultureInfo.InvariantCulture);
                            int? yEnd = endParts.Groups[3].Success
                                ? int.Parse(endParts.Groups[3].Value, CultureInfo.InvariantCulture)
                                : (yStart ?? meta.HeadingYear);

                            if (!yStart.HasValue && yEnd.HasValue)
                            {
                                yStart = yEnd;
                            }

                            if (yStart.HasValue && yEnd.HasValue)
                            {
                                meta.HeadingYear = yStart;
                                var validStart = IsValidCalendarDate(yStart.Value, startM, startD);
                                var validEnd = IsValidCalendarDate(yEnd.Value, endM, endD);
                                if (validStart && validEnd)
                                {
                                    meta.StartDate = FormatIsoDate(yStart.Value, startM, startD);
                                    meta.EndDate = FormatIsoDate(yEnd.Value, endM, endD);
                                }
                                else if (!meta.Warnings.Any(w => w.Code == "INVALID_SCHEDULE_DATE_RANGE"))
                                {
                                    meta.Warnings.Add(new ScheduleIssue
                                    {
                                        Code = "INVALID_SCHEDULE_DATE_RANGE",
                                        Severity = "warning",
                                        Message = "Khoảng thời gian trong tiêu đề không hợp lệ theo lịch."
                                    });
                                }
                            }
                        }
                    }
                }

                if (!meta.GradeHint.HasValue)
                {
                    var gMatch = RegexGradeHint.Match(text);
                    if (gMatch.Success && int.TryParse(gMatch.Groups[1].Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out var gVal))
                    {
                        if (gVal >= 1 && gVal <= 12)
                        {
                            meta.GradeHint = gVal;
                            var suffix = gMatch.Groups[2].Value.Trim();
                            if (!string.IsNullOrEmpty(suffix))
                            {
                                meta.ClassName = gVal.ToString(CultureInfo.InvariantCulture) + suffix.ToUpperInvariant();
                            }
                        }
                    }
                }

                if (string.IsNullOrWhiteSpace(meta.TeacherName))
                {
                    var tMatch = RegexTeacherName.Match(text);
                    if (tMatch.Success)
                    {
                        var rawTeacher = Regex.Replace(
                            tMatch.Groups[1].Value,
                            @"\s*[,\-–—]\s*(?:lớp|lop|khối|khoi|tuần|tuan|năm\s*học|trường)\b.*$",
                            string.Empty,
                            RegexOptions.IgnoreCase);
                        var candidate = Regex.Replace(rawTeacher.Trim(), @"[\.\s]+$", string.Empty).Trim();
                        if (!string.IsNullOrEmpty(candidate) && candidate.IndexOf("...", StringComparison.Ordinal) < 0 && candidate.IndexOf("[", StringComparison.Ordinal) < 0)
                        {
                            meta.TeacherName = candidate;
                        }
                    }
                }
            }

            return meta;
        }

        internal static bool HasDayDateMismatch(string? dayOfWeek, NormalizedDateInfo? dateInfo)
        {
            if (string.IsNullOrEmpty(dayOfWeek) || dateInfo == null || dateInfo.InvalidDate ||
                !dateInfo.Year.HasValue || !dateInfo.Month.HasValue || !dateInfo.Day.HasValue)
            {
                return false;
            }

            if (!IsValidCalendarDate(dateInfo.Year.Value, dateInfo.Month.Value, dateInfo.Day.Value))
            {
                return false;
            }

            var dt = new DateTime(dateInfo.Year.Value, dateInfo.Month.Value, dateInfo.Day.Value, 0, 0, 0, DateTimeKind.Utc);
            var actualDayOfWeek = WeekdayByDayOfWeek[(int)dt.DayOfWeek];
            return !string.Equals(dayOfWeek, actualDayOfWeek, StringComparison.Ordinal);
        }

        private static string? FindMatchedSpecialistTeacherKey(
            TeachingProfileV2? profile,
            string canonicalSubject,
            string originalSubject,
            string rawSubject)
        {
            if (profile?.SpecialistTeachers == null || profile.SpecialistTeachers.Count == 0)
            {
                return null;
            }

            foreach (var kv in profile.SpecialistTeachers)
            {
                var k = kv.Key;
                if (string.IsNullOrWhiteSpace(k)) continue;
                if (MatchesSpecialistSubject(k, canonicalSubject) ||
                    MatchesSpecialistSubject(k, originalSubject) ||
                    MatchesSpecialistSubject(k, rawSubject))
                {
                    return k;
                }
            }

            return null;
        }

        private static bool IsSpecialistByOwnership(
            TeachingProfileV2? profile,
            string canonicalSubject,
            string originalSubject,
            string rawSubject)
        {
            if (profile?.SubjectOwnership == null || profile.SubjectOwnership.Count == 0)
            {
                return false;
            }

            // Direct key lookup takes priority (preserves explicit "GDTC": "homeroom" overrides)
            foreach (var candidate in new[] { canonicalSubject, originalSubject, rawSubject })
            {
                if (string.IsNullOrWhiteSpace(candidate)) continue;
                if (profile.SubjectOwnership.TryGetValue(candidate, out var directOwnership))
                {
                    return string.Equals(directOwnership, "specialist", StringComparison.OrdinalIgnoreCase);
                }
            }

            // Alias fallback (e.g., "Giáo dục thể chất": "specialist" matches "GDTC", or "Thư viện": "specialist" matches "Đọc thư viện")
            foreach (var kv in profile.SubjectOwnership)
            {
                if (string.IsNullOrWhiteSpace(kv.Key)) continue;
                if (MatchesSpecialistSubject(kv.Key, canonicalSubject) ||
                    MatchesSpecialistSubject(kv.Key, originalSubject) ||
                    MatchesSpecialistSubject(kv.Key, rawSubject))
                {
                    if (string.Equals(kv.Value, "specialist", StringComparison.OrdinalIgnoreCase))
                    {
                        return true;
                    }
                }
            }

            return false;
        }

        private static string ApplyExtraSubjectAliases(string canonical)
        {
            if (string.IsNullOrWhiteSpace(canonical)) return string.Empty;
            var lower = canonical.Trim().ToLowerInvariant();
            if (lower == "tn&xh" || lower == "tn & xh" || lower == "tự nhiên & xã hội" || lower == "tự nhiên xã hội")
                return "TNXH";
            if (lower == "đ.đức" || lower == "đ. đức")
                return "Đạo đức";
            if (lower == "c.nghệ" || lower == "c. nghệ")
                return "Công nghệ";
            if (lower == "ls&đl" || lower == "ls&dl" || lower == "lịch sử và địa lí" || lower == "lịch sử & địa lí")
                return "Lịch sử và Địa lí";
            if (lower == "khoa học" || lower == "k.học" || lower == "k. học")
                return "Khoa học";
            if (lower == "kể chuyện" || lower == "tập đọc" || lower == "chính tả" || lower == "luyện từ và câu")
                return "Tiếng Việt";
            return canonical;
        }

        private static void AddTagIfMatched(List<string> tags, string source, Regex pattern, string tag)
        {
            if (!string.IsNullOrEmpty(source) && pattern.IsMatch(source))
            {
                AddTagIfMissing(tags, tag);
            }
        }

        private static void AddTagIfMissing(List<string> tags, string tag)
        {
            if (!tags.Any(t => string.Equals(t, tag, StringComparison.OrdinalIgnoreCase)))
            {
                tags.Add(tag);
            }
        }

        private static string FormatIsoDate(int year, int month, int day)
        {
            return string.Format(CultureInfo.InvariantCulture, "{0:D4}-{1:D2}-{2:D2}", year, month, day);
        }

        private static double ClampRound2(double value)
        {
            var clamped = Math.Max(0.0, Math.Min(1.0, value));
            return Math.Round(clamped, 2, MidpointRounding.AwayFromZero);
        }
    }
}
