using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using AiOffice.Core.Teacher.Templates;

namespace AiOffice.Core.Teacher.WordRenderer
{
    public sealed class WordRenderQaStats
    {
        public int OriginalPartsCount { get; set; }
        public int RenderedPartsCount { get; set; }
        public int UntouchedPartsVerified { get; set; }
        public int ActivityCount { get; set; }
        public int RemainingJustified { get; set; }
        public int RemainingSoftBreaks { get; set; }
        public int RemainingMultiSpaces { get; set; }
        public int RemainingStickyMath { get; set; }
        public int Non14ptSizes { get; set; }
        public int DotLinesOver95 { get; set; }
        public bool XmlBalanced { get; set; } = true;
    }

    public sealed class WordRenderQaResult
    {
        public bool Passed { get; set; }
        public List<string> Errors { get; set; } = new List<string>();
        public List<string> Warnings { get; set; } = new List<string>();
        public WordRenderQaStats Stats { get; set; } = new WordRenderQaStats();
    }

    public sealed class OpcRelationshipResolution
    {
        public string ResolvedTarget { get; set; } = string.Empty;
        public bool IsExternal { get; set; }
        public bool IsEscaped { get; set; }
    }

    /// <summary>
    /// Post-render DOCX QA validator verifying ZIP integrity, XML tag balancing,
    /// byte-for-byte SHA-256 preservation of untouched OPC parts, OPC relationship resolution,
    /// placeholder clearance, content presence, and all formatting invariants (alignment, soft breaks,
    /// whitespace/math, 14pt Times New Roman, 95-dot cap).
    /// C# netstandard2.0 port of src/teacher/word-renderer/wordRenderQa.js + Phase 5 strict invariants.
    /// </summary>
    public static class WordRenderQa
    {
        private const string WsCharClass = @"[ \t\u00a0\u1680\u2000-\u200a\u202f\u205f\u3000]";

        private static readonly string[] BalancedTagNames =
        {
            "w:document", "w:body", "w:tbl", "w:tr", "w:tc", "w:p", "w:r", "w:rPr"
        };

        private static readonly string[] RequiredTags = { "ten_bai", "mon", "lop", "thoi_luong" };

        private static readonly string[] OptionalTags =
        {
            "yeu_cau_can_dat",
            "do_dung_day_hoc",
            "dieu_chinh_sau_bai_day",
            "bo_sach",
            "phan_bai",
            "tiet",
            "tuan",
            "ngay_day"
        };

        private static readonly Regex ExternalSchemeRegex = new Regex(@"^(?:https?|mailto|ftp):", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex RelationshipTagRegex = new Regex(@"<Relationship\s+([^>]+)>", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex TargetAttrRegex = new Regex(@"Target=""([^""]+)""", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex TargetModeAttrRegex = new Regex(@"TargetMode=""([^""]+)""", RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex JustifiedRegex = new Regex(
            @"<w:jc\s+(?:[^>\""'/]|""[^""]*""|'[^']*'|/(?!>))*?w:val=[""'](?:both|distribute)[""']",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex BrTagRegex = new Regex(
            @"<w:br(?=[/>\s])(?:\s(?:[^>\""'/]|""[^""]*""|'[^']*'|/(?!>))*)?(?:\/>|>\s*</w:br\s*>)",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex TabTagRegex = new Regex(
            @"<w:tab(?=[/>\s])(?:\s(?:[^>\""'/]|""[^""]*""|'[^']*'|/(?!>))*)?(?:\/>|>\s*</w:tab\s*>)",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex AnyPPrRegex = new Regex(
            @"<w:pPr(?=[/>\s])(?:\s(?:[^>\""'/]|""[^""]*""|'[^']*'|/(?!>))*)?(?:\/>|>[\s\S]*?</w:pPr\s*>)",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex DottedLineRegex = new Regex(@"^\s*\.{10,}\s*$", RegexOptions.Compiled);
        private static readonly Regex DotOver95Regex = new Regex(@"\.{96,}", RegexOptions.Compiled);
        private static readonly Regex LeadingWsRegex = new Regex("^" + WsCharClass, RegexOptions.Compiled);
        private static readonly Regex TrailingWsRegex = new Regex(WsCharClass + "$", RegexOptions.Compiled);
        private static readonly Regex MultiWsRegex = new Regex(WsCharClass + "{2,}", RegexOptions.Compiled);

        private static readonly Regex SzValRegex = new Regex(
            @"<w:sz(?:Cs)?\s+(?:[^>\""'/]|""[^""]*""|'[^']*'|/(?!>))*?\bw:val=[""']([^""']*)[""']",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex RPrChangeRegex = new Regex(
            @"<w:rPrChange(?=[/>\s])(?:\s(?:[^>\""'/]|""[^""]*""|'[^']*'|/(?!>))*)?(?:\/>|>[\s\S]*?</w:rPrChange\s*>)",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex Sz28Regex = new Regex(
            @"<w:sz\s+(?:[^>\""'/]|""[^""]*""|'[^']*'|/(?!>))*?\bw:val=[""']28[""']",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex SzCs28Regex = new Regex(
            @"<w:szCs\s+(?:[^>\""'/]|""[^""]*""|'[^']*'|/(?!>))*?\bw:val=[""']28[""']",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex TimesNewRomanRFontsRegex = new Regex(
            @"<w:rFonts\s+[^>]*?Times\s+New\s+Roman",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex DurationStripRegex = new Regex(
            @"\s*\(\s*(?:khoảng?\s*)?\d+(?:[–\-]\d+)?\s*phút\s*\)|\s*-\s*\d+\s*phút|Thời\s*lượng\s*:\s*\d+\s*phút",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex GenericTagScanRegex = new Regex(
            @"<(\/?)([a-zA-Z0-9:_-]+)(?=[/>\s])((?:\s(?:[^>\""'/]|""[^""]*""|'[^']*'|/(?!>))*)?)(\/?)>",
            RegexOptions.Compiled);

        public static string ComputeSha256(byte[]? bytes)
        {
            return TeacherStorage.ComputeSha256Hex(bytes ?? Array.Empty<byte>());
        }

        public static OpcRelationshipResolution ResolveOpcRelationshipTarget(
            string relFilePath,
            string rawTarget,
            bool isExternal = false)
        {
            if (isExternal || ExternalSchemeRegex.IsMatch(rawTarget ?? string.Empty))
            {
                return new OpcRelationshipResolution
                {
                    ResolvedTarget = rawTarget ?? string.Empty,
                    IsExternal = true,
                    IsEscaped = false
                };
            }

            var unescapedTarget = rawTarget ?? string.Empty;
            try
            {
                unescapedTarget = Uri.UnescapeDataString(unescapedTarget);
            }
            catch
            {
                // Keep raw target if malformed percent encoding
            }

            var normRelPath = (relFilePath ?? string.Empty).Replace('\\', '/').TrimStart('/');
            var baseDir = string.Empty;
            if (!normRelPath.StartsWith("_rels/", StringComparison.OrdinalIgnoreCase))
            {
                var relsIdx = normRelPath.IndexOf("_rels/", StringComparison.OrdinalIgnoreCase);
                if (relsIdx > 0)
                {
                    baseDir = normRelPath.Substring(0, relsIdx).TrimEnd('/');
                }
            }

            string combined;
            if (unescapedTarget.StartsWith("/", StringComparison.Ordinal))
            {
                combined = unescapedTarget.Substring(1);
            }
            else
            {
                combined = string.IsNullOrEmpty(baseDir)
                    ? unescapedTarget
                    : baseDir + "/" + unescapedTarget;
            }

            var normalized = NormalizePosixPath(combined, out var escaped);
            return new OpcRelationshipResolution
            {
                ResolvedTarget = normalized,
                IsExternal = false,
                IsEscaped = escaped
            };
        }

        public static WordRenderQaResult ValidateStrict(
            byte[]? renderedBytes,
            byte[]? originalTemplateBytes = null,
            LessonPlanRenderInput? input = null)
        {
            var result = ValidateRenderedDocx(renderedBytes, originalTemplateBytes, input);
            if (!result.Passed)
            {
                throw new DocxPackageException(
                    "RENDER_QA_FAILED",
                    "Render QA thất bại: " + string.Join("; ", result.Errors));
            }
            return result;
        }

        public static WordRenderQaResult ValidateRenderedDocx(
            byte[]? renderedBytes,
            byte[]? originalTemplateBytes = null,
            LessonPlanRenderInput? input = null)
        {
            var errors = new List<string>();
            var warnings = new List<string>();
            var stats = new WordRenderQaStats
            {
                ActivityCount = input?.Activities.Count ?? 0,
                XmlBalanced = true
            };

            if (renderedBytes == null || renderedBytes.Length == 0)
            {
                errors.Add("RENDERED_BUFFER_EMPTY: Buffer giáo án Word rỗng.");
                return new WordRenderQaResult { Passed = false, Errors = errors, Warnings = warnings, Stats = stats };
            }

            Dictionary<string, byte[]>? origEntries = null;
            if (originalTemplateBytes != null && originalTemplateBytes.Length > 0)
            {
                try
                {
                    origEntries = ReadZipEntries(originalTemplateBytes);
                }
                catch (Exception ex)
                {
                    errors.Add($"ORIGINAL_DOCX_INVALID: {ex.Message}");
                    return new WordRenderQaResult { Passed = false, Errors = errors, Warnings = warnings, Stats = stats };
                }
            }

            Dictionary<string, byte[]> rendEntries;
            try
            {
                rendEntries = ReadZipEntries(renderedBytes);
            }
            catch (Exception ex)
            {
                errors.Add($"RENDERED_DOCX_INVALID: {ex.Message}");
                return new WordRenderQaResult { Passed = false, Errors = errors, Warnings = warnings, Stats = stats };
            }

            if (!rendEntries.TryGetValue("word/document.xml", out var rendDocBytes))
            {
                errors.Add("DOCUMENT_XML_MISSING: Không tìm thấy word/document.xml trong file kết quả.");
                return new WordRenderQaResult { Passed = false, Errors = errors, Warnings = warnings, Stats = stats };
            }

            var rendDocXml = Encoding.UTF8.GetString(rendDocBytes);
            if (string.IsNullOrWhiteSpace(rendDocXml))
            {
                errors.Add("DOCUMENT_XML_EMPTY: word/document.xml rỗng trong file kết quả.");
                return new WordRenderQaResult { Passed = false, Errors = errors, Warnings = warnings, Stats = stats };
            }

            // 2. Self-closing-aware XML tag balance check
            stats.XmlBalanced = ValidateBalancedXmlTags(rendDocXml, errors);

            // 3. Formatting invariants & stats on word/document.xml
            ComputeFormattingStats(rendDocXml, stats, errors);

            // 4. Verify untouched parts have exact matching SHA-256 & no unexpected entries
            stats.RenderedPartsCount = rendEntries.Count;
            if (origEntries != null)
            {
                stats.OriginalPartsCount = origEntries.Count;

                foreach (var kv in origEntries)
                {
                    if (string.Equals(kv.Key, "word/document.xml", StringComparison.OrdinalIgnoreCase))
                    {
                        continue;
                    }

                    if (!rendEntries.TryGetValue(kv.Key, out var rendPartBytes))
                    {
                        errors.Add($"UNTOUCHED_PART_MISSING: Phần gốc {kv.Key} bị thiếu trong kết quả.");
                        continue;
                    }

                    var origHash = ComputeSha256(kv.Value);
                    var rendHash = ComputeSha256(rendPartBytes);
                    if (!string.Equals(origHash, rendHash, StringComparison.Ordinal))
                    {
                        errors.Add($"UNTOUCHED_PART_MODIFIED: Phần {kv.Key} bị sửa đổi (SHA-256 không khớp với bản gốc).");
                    }
                    else
                    {
                        stats.UntouchedPartsVerified++;
                    }
                }

                foreach (var rendKey in rendEntries.Keys)
                {
                    if (!origEntries.ContainsKey(rendKey))
                    {
                        errors.Add($"UNEXPECTED_PACKAGE_ENTRY: Phát hiện phần {rendKey} không có trong mẫu gốc.");
                    }
                }
            }

            // 5. Relationship Target QA
            foreach (var relPath in new[] { "_rels/.rels", "word/_rels/document.xml.rels" })
            {
                if (!rendEntries.TryGetValue(relPath, out var relBytes)) continue;
                var relXml = Encoding.UTF8.GetString(relBytes);
                foreach (Match m in RelationshipTagRegex.Matches(relXml))
                {
                    var tag = m.Groups[1].Value;
                    var targetM = TargetAttrRegex.Match(tag);
                    if (!targetM.Success) continue;

                    var modeM = TargetModeAttrRegex.Match(tag);
                    var rawTarget = targetM.Groups[1].Value;
                    var isExternal = modeM.Success && string.Equals(modeM.Groups[1].Value, "External", StringComparison.OrdinalIgnoreCase);
                    var targetRes = ResolveOpcRelationshipTarget(relPath, rawTarget, isExternal);

                    if (targetRes.IsEscaped)
                    {
                        errors.Add($"BROKEN_PACKAGE_RELATIONSHIP: Mục liên kết {rawTarget} thoát ra ngoài gói tệp.");
                    }
                    else if (!targetRes.IsExternal)
                    {
                        var resolved = targetRes.ResolvedTarget;
                        var trimmedRaw = rawTarget.TrimStart('/');
                        if (!rendEntries.ContainsKey(resolved) && !rendEntries.ContainsKey(trimmedRaw))
                        {
                            errors.Add($"BROKEN_PACKAGE_RELATIONSHIP: Mục liên kết {resolved} không tồn tại trong gói tệp.");
                        }
                    }
                }
            }

            // 6. Placeholder clearance check
            foreach (var tag in RequiredTags)
            {
                if (rendDocXml.IndexOf("{" + tag + "}", StringComparison.Ordinal) >= 0 ||
                    rendDocXml.IndexOf("{{" + tag + "}}", StringComparison.Ordinal) >= 0)
                {
                    errors.Add($"UNRESOLVED_REQUIRED_PLACEHOLDER: Tag bắt buộc {{{tag}}} chưa được thay thế trong document.xml.");
                }
            }

            foreach (var tag in OptionalTags)
            {
                if (rendDocXml.IndexOf("{" + tag + "}", StringComparison.Ordinal) >= 0 ||
                    rendDocXml.IndexOf("{{" + tag + "}}", StringComparison.Ordinal) >= 0)
                {
                    warnings.Add($"UNRESOLVED_PLACEHOLDER: Vẫn còn tag chưa thay thế {{{tag}}} trong document.xml.");
                }
            }

            // 7. Ground-truth content presence check when input is provided
            if (input != null)
            {
                ValidatePlanContentPresence(rendDocXml, input, errors, warnings);
            }

            return new WordRenderQaResult
            {
                Passed = errors.Count == 0,
                Errors = errors,
                Warnings = warnings,
                Stats = stats
            };
        }

        private static bool ValidateBalancedXmlTags(string xml, List<string> errors)
        {
            var allBalanced = true;
            foreach (var tagName in BalancedTagNames)
            {
                var regex = new Regex(
                    @"<(\/?)(" + Regex.Escape(tagName) + @")(?=[/>\s])((?:\s(?:[^>\""'/]|""[^""]*""|'[^']*'|/(?!>))*)?)(\/?)>",
                    RegexOptions.IgnoreCase);

                var openCount = 0;
                var closeCount = 0;
                var depth = 0;
                var underflow = false;

                foreach (Match m in regex.Matches(xml))
                {
                    var isClosing = m.Groups[1].Value == "/";
                    var isSelfClosing = !isClosing && m.Groups[4].Value == "/";
                    if (isSelfClosing) continue;

                    if (!isClosing)
                    {
                        openCount++;
                        depth++;
                    }
                    else
                    {
                        closeCount++;
                        depth--;
                        if (depth < 0)
                        {
                            underflow = true;
                        }
                    }
                }

                if (underflow || openCount != closeCount || depth != 0)
                {
                    allBalanced = false;
                    errors.Add($"XML_TAG_MISMATCH: Thẻ <{tagName}> không cân bằng (mở: {openCount}, đóng: {closeCount}, depth: {depth}).");
                }
            }
            return allBalanced;
        }

        private static void ComputeFormattingStats(string xml, WordRenderQaStats stats, List<string> errors)
        {
            stats.RemainingJustified = JustifiedRegex.Matches(xml).Count;
            if (stats.RemainingJustified > 0)
            {
                errors.Add($"FORMATTING_JUSTIFIED_REMAINING: Còn {stats.RemainingJustified} đoạn căn đều (both/distribute) chưa chuyển sang căn trái.");
            }

            var softBreakCount = 0;
            foreach (Match m in BrTagRegex.Matches(xml))
            {
                if (OoxmlTextWriter.IsSoftBreakTag(m.Value))
                {
                    softBreakCount++;
                }
            }
            stats.RemainingSoftBreaks = softBreakCount;
            if (stats.RemainingSoftBreaks > 0)
            {
                errors.Add($"FORMATTING_SOFT_BREAKS_REMAINING: Còn {stats.RemainingSoftBreaks} ngắt dòng mềm (<w:br/>) chưa tách thành đoạn riêng.");
            }

            var allParas = ExtractAllOpenElementsBalanced(xml, "w:p");
            var multiSpaceParaCount = 0;
            foreach (var p in allParas)
            {
                var maskedBody = OoxmlTextWriter.MaskOpaqueContainers(p.InnerXml).Masked;
                maskedBody = AnyPPrRegex.Replace(maskedBody, string.Empty);

                var fullRuns = OoxmlTextWriter.ExtractRunsFromParagraph(maskedBody);
                if (fullRuns.Count == 0) continue;

                var fullPlain = string.Concat(fullRuns.Select(r => r.Text));
                if (DottedLineRegex.IsMatch(fullPlain)) continue;

                var hasViolation = false;
                var lineSegments = BrTagRegex.Split(maskedBody);
                foreach (var lineSeg in lineSegments)
                {
                    var tabSubSegments = TabTagRegex.Split(lineSeg);
                    for (var subIdx = 0; subIdx < tabSubSegments.Length; subIdx++)
                    {
                        var subRuns = OoxmlTextWriter.ExtractRunsFromParagraph(tabSubSegments[subIdx]);
                        if (subRuns.Count == 0) continue;

                        var subPlain = string.Concat(subRuns.Select(r => r.Text));
                        if (string.IsNullOrEmpty(subPlain) || DottedLineRegex.IsMatch(subPlain)) continue;

                        if (subIdx == 0 && LeadingWsRegex.IsMatch(subPlain))
                        {
                            hasViolation = true;
                            break;
                        }
                        if (TrailingWsRegex.IsMatch(subPlain) || MultiWsRegex.IsMatch(subPlain))
                        {
                            hasViolation = true;
                            break;
                        }
                    }
                    if (hasViolation) break;
                }

                if (hasViolation)
                {
                    multiSpaceParaCount++;
                }
            }
            stats.RemainingMultiSpaces = multiSpaceParaCount;
            if (stats.RemainingMultiSpaces > 0)
            {
                errors.Add($"FORMATTING_MULTI_SPACES_REMAINING: Còn {stats.RemainingMultiSpaces} đoạn văn bản có khoảng trắng thừa đầu/cuối hoặc nhiều dấu cách liên tiếp.");
            }

            var allTextRuns = OoxmlTextWriter.ExtractRunsFromParagraph(xml);
            var stickyMathCount = 0;
            var dotOver95Count = 0;
            foreach (var tr in allTextRuns)
            {
                if (DotOver95Regex.IsMatch(tr.Text))
                {
                    dotOver95Count++;
                }
                if (!string.Equals(TeacherUtils.NormalizeMathOperatorSpacing(tr.Text), tr.Text, StringComparison.Ordinal))
                {
                    stickyMathCount++;
                }
            }
            stats.RemainingStickyMath = stickyMathCount;
            stats.DotLinesOver95 = dotOver95Count;

            if (stats.RemainingStickyMath > 0)
            {
                errors.Add($"FORMATTING_STICKY_MATH_REMAINING: Còn {stats.RemainingStickyMath} chuỗi biểu thức toán chưa chuẩn hóa khoảng cách.");
            }
            if (stats.DotLinesOver95 > 0)
            {
                errors.Add($"FORMATTING_DOT_LINES_OVER_95: Còn {stats.DotLinesOver95} dòng dấu chấm vượt quá 95 ký tự.");
            }

            var non14ptCount = 0;
            foreach (Match szMatch in SzValRegex.Matches(xml))
            {
                if (!string.Equals(szMatch.Groups[1].Value, "28", StringComparison.Ordinal))
                {
                    non14ptCount++;
                }
            }

            var allRuns = ExtractAllOpenElementsBalanced(xml, "w:r");
            foreach (var r in allRuns)
            {
                var directRPrs = FindDirectChildElements(r.InnerXml, "w:rPr");
                if (directRPrs.Count != 1 || directRPrs[0].IsSelfClosing)
                {
                    non14ptCount++;
                    continue;
                }

                var activeRPrInner = RPrChangeRegex.Replace(directRPrs[0].InnerXml, string.Empty);
                var hasSz28 = Sz28Regex.IsMatch(activeRPrInner);
                var hasSzCs28 = SzCs28Regex.IsMatch(activeRPrInner);
                var hasTnr = TimesNewRomanRFontsRegex.IsMatch(activeRPrInner);
                if (!hasSz28 || !hasSzCs28 || !hasTnr)
                {
                    non14ptCount++;
                }
            }
            stats.Non14ptSizes = non14ptCount;
            if (stats.Non14ptSizes > 0)
            {
                errors.Add($"FORMATTING_NON_14PT_RUNS: Phát hiện {stats.Non14ptSizes} lỗi cỡ chữ/font (không phải 14pt Times New Roman).");
            }
        }

        private static void ValidatePlanContentPresence(
            string rendDocXml,
            LessonPlanRenderInput input,
            List<string> errors,
            List<string> warnings)
        {
            var plainDocText = string.Join("\n",
                ExtractAllOpenElementsBalanced(rendDocXml, "w:p")
                    .Select(p => string.Concat(OoxmlTextWriter.ExtractRunsFromParagraph(p.InnerXml).Select(r => r.Text))));

            var activities = input.Activities ?? new List<LessonPlanActivity>();
            var foundActivitiesCount = 0;

            for (var i = 0; i < activities.Count; i++)
            {
                var act = activities[i];
                var actTitle = !string.IsNullOrWhiteSpace(act.Name)
                    ? act.Name
                    : (!string.IsNullOrWhiteSpace(act.Title) ? act.Title! : $"Hoạt động {i + 1}");
                var cleanActTitle = DurationStripRegex.Replace(actTitle, string.Empty).Trim();

                if (!string.IsNullOrWhiteSpace(cleanActTitle) && ContainsTextOrNormalized(rendDocXml, plainDocText, cleanActTitle))
                {
                    foundActivitiesCount++;
                }

                var teacherText = !string.IsNullOrWhiteSpace(act.TeacherActions) ? act.TeacherActions : (act.TeacherActivity ?? string.Empty);
                if (string.IsNullOrWhiteSpace(teacherText))
                {
                    errors.Add($"ACTIVITY_CONTENT_MISSING: Hoạt động \"{actTitle}\" thiếu nội dung hoạt động của giáo viên.");
                }
                else
                {
                    var firstLineT = teacherText.Split(new[] { "\r\n", "\n" }, StringSplitOptions.RemoveEmptyEntries)
                        .Select(s => DurationStripRegex.Replace(s, string.Empty).Trim())
                        .FirstOrDefault(s => s.Length > 0) ?? string.Empty;
                    if (!string.IsNullOrEmpty(firstLineT) && !ContainsNormalizedPrefix(rendDocXml, plainDocText, firstLineT, 30))
                    {
                        errors.Add($"ACTIVITY_CONTENT_MISSING: Hoạt động \"{actTitle}\" thiếu nội dung hoạt động của giáo viên.");
                    }
                }

                var studentText = !string.IsNullOrWhiteSpace(act.StudentActions) ? act.StudentActions : (act.StudentActivity ?? string.Empty);
                if (string.IsNullOrWhiteSpace(studentText))
                {
                    errors.Add($"ACTIVITY_CONTENT_MISSING: Hoạt động \"{actTitle}\" thiếu nội dung hoạt động của học sinh.");
                }
                else
                {
                    var firstLineS = studentText.Split(new[] { "\r\n", "\n" }, StringSplitOptions.RemoveEmptyEntries)
                        .Select(s => DurationStripRegex.Replace(s, string.Empty).Trim())
                        .FirstOrDefault(s => s.Length > 0) ?? string.Empty;
                    if (!string.IsNullOrEmpty(firstLineS) && !ContainsNormalizedPrefix(rendDocXml, plainDocText, firstLineS, 30))
                    {
                        errors.Add($"ACTIVITY_CONTENT_MISSING: Hoạt động \"{actTitle}\" thiếu nội dung hoạt động của học sinh.");
                    }
                }
            }

            if (activities.Count > 0 && foundActivitiesCount != activities.Count)
            {
                errors.Add($"ACTIVITY_ROW_COUNT_MISMATCH: Số lượng hoạt động được xuất ({foundActivitiesCount}) không khớp với giáo án ({activities.Count}).");
            }

            if (input.Requirements?.Competencies != null && input.Requirements.Competencies.Count > 0)
            {
                var sampleComp = input.Requirements.Competencies[0].Description ?? string.Empty;
                if (!string.IsNullOrWhiteSpace(sampleComp) && !ContainsNormalizedPrefix(rendDocXml, plainDocText, sampleComp, 30))
                {
                    errors.Add("SECTION_CONTENT_DROPPED: Nội dung yêu cầu cần đạt bị thiếu trong kết quả xuất.");
                }
            }

            if (input.Materials != null)
            {
                var tMats = input.Materials.Teacher ?? new List<string>();
                var sMats = input.Materials.Students ?? new List<string>();
                if (tMats.Count == 0 && sMats.Count == 0)
                {
                    warnings.Add("MATERIALS_EMPTY: Kế hoạch bài dạy không có thông tin đồ dùng dạy học.");
                }
                else
                {
                    var sampleMat = tMats.Count > 0 ? tMats[0] : sMats[0];
                    if (!string.IsNullOrWhiteSpace(sampleMat) && !ContainsNormalizedPrefix(rendDocXml, plainDocText, sampleMat!, 20))
                    {
                        errors.Add("SECTION_CONTENT_DROPPED: Nội dung đồ dùng dạy học bị thiếu trong kết quả xuất.");
                    }
                }
            }

            if (!string.IsNullOrWhiteSpace(input.Homework))
            {
                var hw = input.Homework!.Trim();
                if (!string.IsNullOrEmpty(hw) &&
                    !ContainsNormalizedPrefix(rendDocXml, plainDocText, hw, 25) &&
                    rendDocXml.IndexOf("Bài tập về nhà", StringComparison.Ordinal) < 0)
                {
                    warnings.Add("HOMEWORK_NOT_RENDERED: Nội dung bài tập về nhà không xuất hiện trong tài liệu xuất.");
                }
            }
        }

        private static bool ContainsNormalizedPrefix(string xml, string plainDocText, string rawText, int maxLen)
        {
            if (string.IsNullOrWhiteSpace(rawText)) return true;
            var trimmed = rawText.Trim();
            var rawPrefix = trimmed.Length > maxLen ? trimmed.Substring(0, maxLen).Trim() : trimmed;
            if (ContainsTextOrNormalized(xml, plainDocText, rawPrefix)) return true;

            var normFull = TeacherUtils.NormalizeLessonContentText(trimmed);
            if (!string.IsNullOrEmpty(normFull))
            {
                var normFirstLine = normFull.Split('\n')[0].Trim();
                var normPrefix = normFirstLine.Length > maxLen ? normFirstLine.Substring(0, maxLen).Trim() : normFirstLine;
                if (ContainsTextOrNormalized(xml, plainDocText, normPrefix))
                {
                    return true;
                }
            }
            return false;
        }

        private static bool ContainsTextOrNormalized(string xml, string plainDocText, string sample)
        {
            if (string.IsNullOrEmpty(sample)) return true;
            if (xml.IndexOf(sample, StringComparison.Ordinal) >= 0 ||
                xml.IndexOf(OoxmlTextWriter.EscapeXml(sample), StringComparison.Ordinal) >= 0 ||
                plainDocText.IndexOf(sample, StringComparison.Ordinal) >= 0)
            {
                return true;
            }
            var norm = TeacherUtils.NormalizeLessonContentText(sample);
            if (!string.IsNullOrEmpty(norm))
            {
                var normShort = norm.Length > 30 ? norm.Substring(0, 30).Trim() : norm;
                if (xml.IndexOf(normShort, StringComparison.Ordinal) >= 0 ||
                    xml.IndexOf(OoxmlTextWriter.EscapeXml(normShort), StringComparison.Ordinal) >= 0 ||
                    plainDocText.IndexOf(normShort, StringComparison.Ordinal) >= 0)
                {
                    return true;
                }
            }
            return false;
        }

        private static Dictionary<string, byte[]> ReadZipEntries(byte[] zipBytes)
        {
            var map = new Dictionary<string, byte[]>(StringComparer.Ordinal);
            using var ms = new MemoryStream(zipBytes, writable: false);
            using var archive = new ZipArchive(ms, ZipArchiveMode.Read, leaveOpen: false);
            foreach (var entry in archive.Entries)
            {
                var norm = (entry.FullName ?? string.Empty).Replace('\\', '/').TrimStart('/');
                if (string.IsNullOrEmpty(norm) || norm.EndsWith("/", StringComparison.Ordinal))
                {
                    continue;
                }
                using var es = entry.Open();
                using var copyMs = new MemoryStream();
                es.CopyTo(copyMs);
                map[norm] = copyMs.ToArray();
            }
            return map;
        }

        private static string NormalizePosixPath(string pathStr, out bool isEscaped)
        {
            var parts = (pathStr ?? string.Empty).Replace('\\', '/').Split('/');
            var stack = new List<string>();
            isEscaped = false;

            foreach (var part in parts)
            {
                if (string.IsNullOrEmpty(part) || part == ".") continue;
                if (part == "..")
                {
                    if (stack.Count > 0)
                    {
                        stack.RemoveAt(stack.Count - 1);
                    }
                    else
                    {
                        isEscaped = true;
                    }
                }
                else
                {
                    stack.Add(part);
                }
            }

            return string.Join("/", stack);
        }

        private static List<OoxmlBalancedElement> ExtractAllOpenElementsBalanced(string xml, string tagName)
        {
            var regex = new Regex(
                @"<(\/?)(" + Regex.Escape(tagName) + @")(?=[/>\s])((?:\s(?:[^>\""'/]|""[^""]*""|'[^']*'|/(?!>))*)?)(\/?)>",
                RegexOptions.IgnoreCase);
            var stack = new Stack<(int StartIndex, int OpenTagEnd, string OpenTag, string Attrs)>();
            var elements = new List<OoxmlBalancedElement>();

            foreach (Match m in regex.Matches(xml))
            {
                var isClosing = m.Groups[1].Value == "/";
                var isSelfClosing = !isClosing && m.Groups[4].Value == "/";
                if (isSelfClosing) continue;

                if (!isClosing)
                {
                    stack.Push((m.Index, m.Index + m.Length, m.Value, m.Groups[3].Value));
                }
                else if (stack.Count > 0)
                {
                    var openInfo = stack.Pop();
                    var endIndex = m.Index + m.Length;
                    elements.Add(new OoxmlBalancedElement
                    {
                        StartIndex = openInfo.StartIndex,
                        EndIndex = endIndex,
                        OpenTag = openInfo.OpenTag,
                        Attrs = openInfo.Attrs,
                        CloseTag = m.Value,
                        InnerXml = xml.Substring(openInfo.OpenTagEnd, m.Index - openInfo.OpenTagEnd),
                        FullMatch = xml.Substring(openInfo.StartIndex, endIndex - openInfo.StartIndex)
                    });
                }
            }

            elements.Sort((a, b) => a.StartIndex.CompareTo(b.StartIndex));
            return elements;
        }

        private sealed class DirectChildInfo
        {
            public bool IsSelfClosing { get; set; }
            public string InnerXml { get; set; } = string.Empty;
        }

        private static List<DirectChildInfo> FindDirectChildElements(string innerXml, string targetTagName)
        {
            var targetLower = targetTagName.ToLowerInvariant();
            var children = new List<DirectChildInfo>();
            var depth = 0;
            int activeStart = -1;
            int activeOpenEnd = -1;

            foreach (Match m in GenericTagScanRegex.Matches(innerXml))
            {
                var isClosing = m.Groups[1].Value == "/";
                var tagLower = m.Groups[2].Value.ToLowerInvariant();
                var isSelfClosing = !isClosing && m.Groups[4].Value == "/";

                if (isSelfClosing)
                {
                    if (depth == 0 && tagLower == targetLower)
                    {
                        children.Add(new DirectChildInfo { IsSelfClosing = true, InnerXml = string.Empty });
                    }
                    continue;
                }

                if (!isClosing)
                {
                    if (depth == 0 && tagLower == targetLower)
                    {
                        activeStart = m.Index;
                        activeOpenEnd = m.Index + m.Length;
                    }
                    depth++;
                }
                else
                {
                    depth--;
                    if (depth < 0)
                    {
                        depth = 0;
                        activeStart = -1;
                        continue;
                    }
                    if (depth == 0 && activeStart != -1)
                    {
                        if (tagLower == targetLower)
                        {
                            children.Add(new DirectChildInfo
                            {
                                IsSelfClosing = false,
                                InnerXml = innerXml.Substring(activeOpenEnd, m.Index - activeOpenEnd)
                            });
                        }
                        activeStart = -1;
                    }
                }
            }

            return children;
        }
    }
}
