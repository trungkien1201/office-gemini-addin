using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Net;
using System.Text;
using System.Text.RegularExpressions;

namespace AiOffice.Core.Teacher
{
    public sealed class ExtractedLessonPartTitle
    {
        public string Title { get; set; } = string.Empty;
        public string? LessonPart { get; set; }
    }

    /// <summary>
    /// Vietnamese normalization, math operator spacing, FTS sanitization, and upload security helpers.
    /// Exact C# port of src/teacher/utils.js and scheduleItemV2 specialist matching helpers.
    /// </summary>
    public static class TeacherUtils
    {
        private static readonly Regex ParenPeriodRegex = new Regex(@"\(\s*(?:tiết|tiet|t)?\s*(\d+)\s*\)\s*$", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex DashPeriodRegex = new Regex(@"[\-–—:]\s*(?:tiết|tiet|t)\s*(\d+)\s*$", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex DateMaskRegex = new Regex(@"(?<![\d-])(?:\d{4}-(?:0[1-9]|1[0-2])-(?:0[1-9]|[12]\d|3[01])|(?:0[1-9]|[12]\d|3[01])-(?:0[1-9]|1[0-2])-\d{4})(?![\d-])", RegexOptions.Compiled);
        private static readonly Regex OpPlusEqMulDivRegex = new Regex(@"(\d|\))\s*([+=×÷])\s*(?=\d|\()", RegexOptions.Compiled);
        private static readonly Regex OpMinusEqRegex = new Regex(@"(\d|\))\s*([-−x])\s*(?=(?:\(\s*)*\d+(?:\s*\))*(?:\s*[+\-−×÷x]\s*(?:\(\s*)*\d+(?:\s*\))*)*\s*=)", RegexOptions.Compiled);
        private static readonly Regex OpOneSideLeftRegex = new Regex(@"(\d)\s+([-−x])(?=\d)", RegexOptions.Compiled);
        private static readonly Regex OpOneSideRightRegex = new Regex(@"(\d)([-−])\s+(?=\d)", RegexOptions.Compiled);

        public static string NormalizePeriodLabel(string? value)
        {
            if (string.IsNullOrWhiteSpace(value)) return string.Empty;
            var cleaned = value!.Trim();
            var match = Regex.Match(cleaned, @"(?:(?:tiết|tiet|t)\s*|^)(\d+)(?:\s*\))?$", RegexOptions.IgnoreCase);
            if (!match.Success)
            {
                match = Regex.Match(cleaned, @"\(\s*(?:tiết|tiet|t)?\s*(\d+)\s*\)", RegexOptions.IgnoreCase);
            }
            if (match.Success && int.TryParse(match.Groups[1].Value, out var num))
            {
                return "T" + num;
            }
            return string.Empty;
        }

        public static string NormalizeLessonTitle(string? title)
        {
            if (string.IsNullOrWhiteSpace(title)) return string.Empty;
            var norm = title!.Normalize(NormalizationForm.FormC).ToLowerInvariant().Trim();
            norm = Regex.Replace(norm, @"[*#`_~]", " ");
            norm = Regex.Replace(norm, @"[\s\-_:,.]+", " ");
            norm = Regex.Replace(norm, @"^bài\s*\d+\s*[:\-.]?\s*", string.Empty, RegexOptions.IgnoreCase);
            norm = Regex.Replace(norm, @"^bai\s*\d+\s*[:\-.]?\s*", string.Empty, RegexOptions.IgnoreCase);
            norm = Regex.Replace(norm, @"(\d)\s+(\d)", "$1$2");
            return norm.Trim();
        }

        public static ExtractedLessonPartTitle ExtractLessonPartAndTitle(string? rawTitle)
        {
            if (string.IsNullOrWhiteSpace(rawTitle)) return new ExtractedLessonPartTitle();
            var str = rawTitle!.Trim();
            string? lessonPart = null;

            var parenMatch = ParenPeriodRegex.Match(str);
            if (parenMatch.Success && int.TryParse(parenMatch.Groups[1].Value, out var pNum))
            {
                lessonPart = "T" + pNum;
                str = str.Substring(0, parenMatch.Index).Trim();
            }
            else
            {
                var dashMatch = DashPeriodRegex.Match(str);
                if (dashMatch.Success && int.TryParse(dashMatch.Groups[1].Value, out var dNum))
                {
                    lessonPart = "T" + dNum;
                    str = str.Substring(0, dashMatch.Index).Trim();
                }
            }

            str = Regex.Replace(str, @"[\-–—:]\s*$", string.Empty).Trim();
            return new ExtractedLessonPartTitle { Title = str, LessonPart = lessonPart };
        }

        public static string RemoveVietnameseDiacritics(string? text)
        {
            if (string.IsNullOrEmpty(text)) return string.Empty;
            var decomposed = text!.Normalize(NormalizationForm.FormD);
            var sb = new StringBuilder(decomposed.Length);
            foreach (var ch in decomposed)
            {
                if (CharUnicodeInfo.GetUnicodeCategory(ch) != UnicodeCategory.NonSpacingMark)
                {
                    sb.Append(ch == 'đ' ? 'd' : (ch == 'Đ' ? 'D' : ch));
                }
            }
            return sb.ToString().Normalize(NormalizationForm.FormC);
        }

        public static string SlugifyVietnamese(string? text)
        {
            if (string.IsNullOrWhiteSpace(text)) return "general";
            var str = RemoveVietnameseDiacritics(text).ToLowerInvariant().Trim();
            str = Regex.Replace(str, "[^a-z0-9]+", "-").Trim('-');
            return string.IsNullOrEmpty(str) ? "general" : str;
        }

        public static string NormalizeSubjectName(string? rawSubject)
        {
            if (string.IsNullOrWhiteSpace(rawSubject)) return string.Empty;
            var s = Regex.Replace(rawSubject!.Trim(), @"\s+", " ");

            if (Regex.IsMatch(s, @"^(?:(?:tiếng việt|t\.?\s*việt|tieng viet)(?:\s*\(.*?\)|[\s\-–—]+(?:tc|tăng cường).*?|[\s\-–—].*?)?|(?:tc|tăng cường|tang cuong)\s*(?:tiếng việt|t\.?\s*việt|tieng viet).*?)$", RegexOptions.IgnoreCase) ||
                Regex.IsMatch(s, @"^(?:luyện từ và câu|tập đọc|chính tả|kể chuyện)$", RegexOptions.IgnoreCase))
                return "Tiếng Việt";

            if (Regex.IsMatch(s, @"^(?:(?:toán|toan)(?:\s*\(.*?\)|[\s\-–—]+(?:tc|tăng cường|ai).*?|[\s\-–—].*?)?|(?:tc|tăng cường|tang cuong)\s*(?:toán|toan).*?)$", RegexOptions.IgnoreCase))
                return "Toán";

            if (Regex.IsMatch(s, @"^(?:tnxh|tự nhiên\s*(?:và|&)?\s*xã hội|tu nhien\s*(?:va|&)?\s*xa hoi)(?:\s*\(.*?\)|[\s\-–—].*?)?$", RegexOptions.IgnoreCase))
                return "Tự nhiên và Xã hội";

            if (Regex.IsMatch(s, @"^(?:hđtn|hdtn|hoạt động trải nghiệm|hoat dong trai nghiem)(?:\s*\(.*?\)|[\s\-–—].*?)?$", RegexOptions.IgnoreCase))
                return "Hoạt động trải nghiệm";

            if (Regex.IsMatch(s, @"^(?:đạo đức|dao duc)(?:\s*\(.*?\)|[\s\-–—].*?)?$", RegexOptions.IgnoreCase))
                return "Đạo đức";

            if (Regex.IsMatch(s, @"^(?:công nghệ|cong nghe)$", RegexOptions.IgnoreCase))
                return "Công nghệ";

            if (Regex.IsMatch(s, @"^(?:tin học|tin hoc)$", RegexOptions.IgnoreCase))
                return "Tin học";

            if (Regex.IsMatch(s, @"^(?:mĩ thuật|mỹ thuật|mi thuat|my thuat)$", RegexOptions.IgnoreCase))
                return "Mĩ thuật";

            if (Regex.IsMatch(s, @"^(?:âm nhạc|am nhac)$", RegexOptions.IgnoreCase))
                return "Âm nhạc";

            if (Regex.IsMatch(s, @"^(?:gdtc\*?|giáo dục thể chất|giao duc the chat)$", RegexOptions.IgnoreCase))
                return "Giáo dục thể chất";

            if (Regex.IsMatch(s, @"^(?:tiếng anh|tieng anh|english)$", RegexOptions.IgnoreCase))
                return "Tiếng Anh";

            if (Regex.IsMatch(s, @"^(?:ls&đl|ls&dl|lịch sử và địa lí|lịch sử & địa lí|lich su va dia li)$", RegexOptions.IgnoreCase))
                return "Lịch sử và Địa lí";

            if (Regex.IsMatch(s, @"^(?:khoa học|khoa hoc)$", RegexOptions.IgnoreCase))
                return "Khoa học";

            if (Regex.IsMatch(s, @"^(?:thư viện|đọc thư viện|thu vien|doc thu vien)$", RegexOptions.IgnoreCase))
                return "Thư viện";

            return s;
        }

        public static string NormalizeSubjectV2(string? rawSubject, out List<string> tags)
        {
            tags = new List<string>();
            if (string.IsNullOrWhiteSpace(rawSubject)) return string.Empty;
            var s = Regex.Replace(rawSubject!.Trim(), @"\s+", " ");

            if (Regex.IsMatch(s, @"\bTC\b", RegexOptions.IgnoreCase) || Regex.IsMatch(s, @"tăng\s*cường", RegexOptions.IgnoreCase))
                tags.Add("TC");
            if (Regex.IsMatch(s, @"\bAI\b", RegexOptions.IgnoreCase))
                tags.Add("AI");
            if (s.Contains("*"))
                tags.Add("*");

            var core = Regex.Replace(s, @"\(.*?\)", string.Empty);
            core = Regex.Replace(core, @"[-–—]\s*(?:TC|AI).*$", string.Empty, RegexOptions.IgnoreCase);
            core = Regex.Replace(core, @"\*", string.Empty).Trim();

            var lower = core.ToLowerInvariant();
            if (lower == "t.việt" || lower == "t. việt" || lower == "tv" || lower.Contains("tiếng việt") || lower.Contains("tieng viet"))
                return "Tiếng Việt";
            if (lower.Contains("toán") || lower.Contains("toan"))
                return "Toán";
            if (lower == "tnxh" || lower.Contains("tự nhiên") || lower.Contains("tu nhien"))
                return "TNXH";
            if (lower == "hđtn" || lower == "hdtn" || lower.Contains("trải nghiệm") || lower.Contains("trai nghiem") || lower.Contains("shdc") || lower.Contains("shl"))
                return "HĐTN";
            if (lower == "gdtc" || lower.Contains("thể chất") || lower.Contains("thể dục"))
                return "GDTC";
            if (lower.Contains("tiếng anh") || lower == "anh" || lower == "english")
                return "Tiếng Anh";
            if (lower.Contains("tin học") || lower == "tin")
                return "Tin học";
            if (lower.Contains("mĩ thuật") || lower.Contains("mỹ thuật"))
                return "Mĩ thuật";
            if (lower.Contains("âm nhạc") || lower == "nhạc")
                return "Âm nhạc";
            if (lower.Contains("công nghệ"))
                return "Công nghệ";
            if (lower.Contains("đạo đức"))
                return "Đạo đức";
            if (lower.Contains("thư viện") || lower.Contains("thu vien"))
                return "Thư viện";

            return core;
        }

        public static bool MatchesSpecialistSubject(string? candidate, string? target)
        {
            var c = (candidate ?? string.Empty).Trim().ToLowerInvariant();
            var t = (target ?? string.Empty).Trim().ToLowerInvariant();
            if (string.IsNullOrEmpty(c) || string.IsNullOrEmpty(t)) return false;
            if (c == t) return true;

            var cNoDia = RemoveVietnameseDiacritics(c);
            var tNoDia = RemoveVietnameseDiacritics(t);
            if (cNoDia == tNoDia) return true;

            if ((cNoDia.Contains("thu vien") || c.Contains("thư viện")) &&
                (tNoDia.Contains("thu vien") || t.Contains("thư viện")))
                return true;

            if ((cNoDia.Contains("tieng anh") || cNoDia == "anh") &&
                (tNoDia.Contains("tieng anh") || tNoDia == "anh"))
                return true;

            if ((cNoDia.Contains("tin hoc") || cNoDia == "tin") &&
                (tNoDia.Contains("tin hoc") || tNoDia == "tin"))
                return true;

            if ((cNoDia.Contains("am nhac") || cNoDia == "nhac") &&
                (tNoDia.Contains("am nhac") || tNoDia == "nhac"))
                return true;

            if ((cNoDia.Contains("mi thuat") || cNoDia.Contains("my thuat")) &&
                (tNoDia.Contains("mi thuat") || tNoDia.Contains("my thuat")))
                return true;

            if ((cNoDia.Contains("the chat") || cNoDia.Contains("the duc") || cNoDia == "gdtc") &&
                (tNoDia.Contains("the chat") || tNoDia.Contains("the duc") || tNoDia == "gdtc"))
                return true;

            return false;
        }

        public static bool IsReinforcementSubject(string? subject)
        {
            if (string.IsNullOrWhiteSpace(subject)) return false;
            var s = subject!.Trim().ToLowerInvariant();
            if (Regex.IsMatch(s, @"^gdtc\*?$") || s == "giáo dục thể chất" || s == "giao duc the chat")
                return false;

            return Regex.IsMatch(s, @"\btc\b", RegexOptions.IgnoreCase) ||
                   Regex.IsMatch(s, @"tăng\s*cường", RegexOptions.IgnoreCase) ||
                   Regex.IsMatch(s, @"tang\s*cuong", RegexOptions.IgnoreCase) ||
                   Regex.IsMatch(s, @"\(tc\b", RegexOptions.IgnoreCase) ||
                   Regex.IsMatch(s, @"-tc\b", RegexOptions.IgnoreCase) ||
                   Regex.IsMatch(s, @"_tc\b", RegexOptions.IgnoreCase);
        }

        public static bool TemplateAppliesToGrade(string? gradeScope, int? targetGrade)
        {
            if (string.IsNullOrWhiteSpace(gradeScope) || gradeScope == "all" || gradeScope == "*") return true;
            if (!targetGrade.HasValue) return false;
            var grade = targetGrade.Value;
            var scope = gradeScope!.Trim().ToLowerInvariant();

            if (scope == "tiểu học" || scope == "tieu hoc" || scope == "primary") return grade >= 1 && grade <= 5;
            if (scope == "thcs" || scope == "secondary") return grade >= 6 && grade <= 9;
            if (scope == "thpt" || scope == "high") return grade >= 10 && grade <= 12;

            var exact = Regex.Match(scope, @"^(?:lớp|lop|khối|khoi)?\s*(\d+)$");
            if (exact.Success && int.TryParse(exact.Groups[1].Value, out var g)) return g == grade;

            var range = Regex.Match(scope, @"^(\d+)\s*(?:-|\.\.)\s*(\d+)$");
            if (range.Success && int.TryParse(range.Groups[1].Value, out var min) && int.TryParse(range.Groups[2].Value, out var max))
            {
                return grade >= min && grade <= max;
            }
            return false;
        }

        public static int GetTemplateGradeSpecificity(string? gradeScope, int? targetGrade)
        {
            if (!TemplateAppliesToGrade(gradeScope, targetGrade)) return 0;
            if (string.IsNullOrWhiteSpace(gradeScope) || gradeScope == "all" || gradeScope == "*") return 1;
            var scope = gradeScope!.Trim().ToLowerInvariant();
            if (Regex.IsMatch(scope, @"^(?:lớp|lop|khối|khoi)?\s*\d+$")) return 4;
            if (Regex.IsMatch(scope, @"^\d+\s*(?:-|\.\.)\s*\d+$")) return 3;
            if (scope == "tiểu học" || scope == "tieu hoc" || scope == "primary" ||
                scope == "thcs" || scope == "secondary" || scope == "thpt" || scope == "high") return 2;
            return 1;
        }

        public static string SanitizeUploadFilename(string? filename, IReadOnlyCollection<string>? allowedExtensions = null)
        {
            if (string.IsNullOrWhiteSpace(filename)) throw new ArgumentException("Tên tệp không hợp lệ.", nameof(filename));
            var clean = Regex.Replace(filename!, @"[\x00-\x1f\x7f]", string.Empty);
            clean = Path.GetFileName(clean.Replace('\\', '/'));
            clean = Regex.Replace(clean, @"^\.+", string.Empty).Normalize(NormalizationForm.FormC);
            if (string.IsNullOrWhiteSpace(clean)) throw new ArgumentException("Tên tệp rỗng sau khi chuẩn hóa.", nameof(filename));

            if (clean.Length > 120)
            {
                var ext = Path.GetExtension(clean);
                clean = clean.Substring(0, Math.Max(1, 120 - ext.Length)) + ext;
            }

            if (allowedExtensions != null && allowedExtensions.Count > 0)
            {
                var ext = Path.GetExtension(clean).ToLowerInvariant();
                var valid = false;
                foreach (var allowed in allowedExtensions)
                {
                    var normExt = allowed.StartsWith(".", StringComparison.Ordinal) ? allowed.ToLowerInvariant() : "." + allowed.ToLowerInvariant();
                    if (normExt == ext) { valid = true; break; }
                }
                if (!valid)
                {
                    throw new InvalidOperationException($"Định dạng tệp không được phép ({ext}). Chỉ chấp nhận: {string.Join(", ", allowedExtensions)}");
                }
            }
            return clean;
        }

        public static bool ValidateFileSignature(byte[]? buffer, string expectedType)
        {
            if (buffer == null || buffer.Length < 4) return false;
            if (string.Equals(expectedType, "pdf", StringComparison.OrdinalIgnoreCase))
            {
                return buffer[0] == '%' && buffer[1] == 'P' && buffer[2] == 'D' && buffer[3] == 'F';
            }
            if (string.Equals(expectedType, "docx", StringComparison.OrdinalIgnoreCase) ||
                string.Equals(expectedType, "zip", StringComparison.OrdinalIgnoreCase))
            {
                return buffer[0] == 0x50 && buffer[1] == 0x4B && buffer[2] == 0x03 && buffer[3] == 0x04;
            }
            return true;
        }

        public static bool IsPathInside(string? parentDir, string? candidatePath)
        {
            if (string.IsNullOrWhiteSpace(parentDir) || string.IsNullOrWhiteSpace(candidatePath)) return false;
            var absParent = Path.GetFullPath(parentDir!.Trim()).TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);
            var absCandidate = Path.GetFullPath(candidatePath!.Trim()).TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);
            if (string.Equals(absParent, absCandidate, StringComparison.OrdinalIgnoreCase)) return true;
            return absCandidate.StartsWith(absParent + Path.DirectorySeparatorChar, StringComparison.OrdinalIgnoreCase);
        }

        public static string NormalizeTextbookPageText(string? text)
        {
            if (string.IsNullOrEmpty(text)) return string.Empty;
            var norm = text!.Normalize(NormalizationForm.FormC);
            norm = Regex.Replace(norm, @"[\u00a0\u1680\u2000-\u200a\u202f\u205f\u3000]", " ");
            norm = norm.Replace("\r\n", "\n").Replace('\r', '\n');
            var rawLines = norm.Split('\n');
            for (var i = 0; i < rawLines.Length; i++)
            {
                rawLines[i] = Regex.Replace(rawLines[i], @"[ \t]+", " ").Trim();
            }
            norm = string.Join("\n", rawLines);
            norm = Regex.Replace(norm, @"\n{3,}", "\n\n");
            return norm.Trim();
        }

        public static string FormatSafeSearchSnippet(string? snippet)
        {
            if (string.IsNullOrEmpty(snippet)) return string.Empty;
            var encoded = WebUtility.HtmlEncode(snippet!);
            return encoded.Replace("[[H]]", "<mark>").Replace("[[/H]]", "</mark>");
        }

        public static string NormalizeMathOperatorSpacing(string? text)
        {
            if (string.IsNullOrEmpty(text)) return string.Empty;
            var dates = new List<string>();
            var marker = "__DATE_TOKEN_";
            while (text!.IndexOf(marker, StringComparison.Ordinal) >= 0)
            {
                marker += "_";
            }

            var masked = DateMaskRegex.Replace(text, m =>
            {
                var idx = dates.Count;
                dates.Add(m.Value);
                return $"{marker}{idx}__";
            });

            var normalized = OpPlusEqMulDivRegex.Replace(masked, "$1 $2 ");
            normalized = OpMinusEqRegex.Replace(normalized, "$1 $2 ");
            normalized = OpOneSideLeftRegex.Replace(normalized, "$1 $2 ");
            normalized = OpOneSideRightRegex.Replace(normalized, "$1 $2 ");

            if (dates.Count == 0) return normalized;
            return Regex.Replace(normalized, Regex.Escape(marker) + @"(\d+)__", m =>
            {
                var i = int.Parse(m.Groups[1].Value, CultureInfo.InvariantCulture);
                return i >= 0 && i < dates.Count ? dates[i] : m.Value;
            });
        }

        public static string NormalizeLessonContentText(string? text)
        {
            if (string.IsNullOrWhiteSpace(text)) return string.Empty;
            var norm = text!.Normalize(NormalizationForm.FormC);
            norm = Regex.Replace(norm, @"[\u00a0\u1680\u2000-\u200a\u202f\u205f\u3000]", " ");
            norm = norm.Replace("\r\n", "\n").Replace('\r', '\n');

            var resultLines = new List<string>();
            foreach (var raw in norm.Split('\n'))
            {
                var trimmed = raw.Trim();
                if (trimmed.Length == 0) continue;
                if (Regex.IsMatch(trimmed, @"^\.{10,}$"))
                {
                    resultLines.Add(trimmed);
                }
                else
                {
                    var singleSpaced = Regex.Replace(trimmed, @"[ \t]{2,}", " ");
                    resultLines.Add(NormalizeMathOperatorSpacing(singleSpaced));
                }
            }
            return string.Join("\n", resultLines);
        }
    }
}
