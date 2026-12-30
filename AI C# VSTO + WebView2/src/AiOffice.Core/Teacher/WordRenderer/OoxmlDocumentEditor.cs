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
    /// <summary>
    /// High-level OOXML word/document.xml editor and post-processor:
    /// heading normalization & centering, duration stripping, soft-break splitting,
    /// whitespace/math cleanup, 14pt Times New Roman run standardization, 95-dot clamping,
    /// and byte-preserving DOCX package post-processing.
    /// C# netstandard2.0 port of src/teacher/word-renderer/ooxmlDocumentEditor.js.
    /// </summary>
    public static class OoxmlDocumentEditor
    {
        private static readonly Regex SectionIHeadingRegex = new Regex(
            @"I\.\s*YÊU\s*CẦU\s*CẦN\s*ĐẠT",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex PeriodHeadingTextRegex = new Regex(
            @"^(?:Tiết|TIẾT)\s*(?:\d+|\[\.\.\.\])",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex StandaloneSubjectHeadingTextRegex = new Regex(
            @"^(?:TOÁN|TIẾNG VIỆT|CÔNG NGHỆ|ĐẠO ĐỨC|TỰ NHIÊN|TNXH|HOẠT ĐỘNG TRẢI NGHIỆM|HĐTN|KHOA HỌC|LỊCH SỬ|ĐỊA LÍ|CHỦ ĐIỂM|CHỦ ĐỀ|BÀI|LUYỆN ĐỌC|LUYỆN TẬP|HĐTCĐ)\b",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex TabsElementRegex = new Regex(
            @"<w:tabs(?=[/>\s])(?:\s(?:[^>\""'/]|""[^""]*""|'[^']*'|/(?!>))*)?(?:\/>|>[\s\S]*?</w:tabs\s*>)",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex JcElementRegex = new Regex(
            @"<w:jc(?=[/>\s])(?:\s(?:[^>\""'/]|""[^""]*""|'[^']*'|/(?!>))*)?(?:\/>|>[\s\S]*?</w:jc\s*>)",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex SelfClosingPPrRegex = new Regex(
            @"<w:pPr(?=[/>\s])((?:\s(?:[^>\""'/]|""[^""]*""|'[^']*'|/(?!>))*)?)\/>",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex OpenPPrRegex = new Regex(
            @"<w:pPr(?=[>\s])(?:\s(?:[^>\""'/]|""[^""]*""|'[^']*'|/(?!>))*)?>",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex OpenPStartRegex = new Regex(
            @"^(<w:p(?=[>\s])(?:\s(?:[^>\""'/]|""[^""]*""|'[^']*'|/(?!>))*)?>)",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex PeriodRunExactRegex = new Regex(
            @"(<w:t(?:\s[^>]*)?>\s*)(?:Tiết|tiết|TIẾT)\s*(\d+|\[\.\.\.\])[\.:]?(\s*</w:t>)",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex PeriodRunMultiSpaceRegex = new Regex(
            @"(<w:t(?:\s[^>]*)?>\s*)(?:Tiết|tiết|TIẾT)\s*(\d+|\[\.\.\.\])[\.:]?\s{2,}",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex ResidualPeriodDotRunRegex = new Regex(
            @"(TIẾT\s*(?:\d+|\[\.\.\.\]):</w:t>\s*</w:r>(?:\s*<w:r(?:\s[^>]*)?>\s*<w:t(?:\s[^>]*)?></w:t>\s*</w:r>)*\s*<w:r(?:\s[^>]*)?>\s*<w:t(?:\s[^>]*)?>)\s*[\.:]\s*(</w:t>\s*</w:r>)",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex ResidualPeriodDotWithSpacesRegex = new Regex(
            @"(TIẾT\s*(?:\d+|\[\.\.\.\]):</w:t>\s*</w:r>(?:\s*<w:r(?:\s[^>]*)?>\s*<w:t(?:\s[^>]*)?></w:t>\s*</w:r>)*\s*<w:r(?:\s[^>]*)?>\s*<w:t(?:\s[^>]*)?>)\s*[\.:]\s{2,}",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex ResidualPeriodPunctRegex = new Regex(
            @"(TIẾT\s*(?:\d+|\[\.\.\.\]):)\s*[\.:]+",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex PeriodSameRunSpacesRegex = new Regex(
            @"(<w:t(?:\s[^>]*)?>[\s\S]*?TIẾT\s*(?:\d+|\[\.\.\.\]):)\s{2,}([\s\S]*?</w:t>)",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex MultiSpaceOnlyRunRegex = new Regex(
            @"<w:r(?:\s[^>]*)>(?:(?!<w:r[\s>])[\s\S])*?<w:t(?:\s[^>]*)?>\s{2,}</w:t>\s*</w:r>",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex LeadingMultiSpaceInRunRegex = new Regex(
            @"(<w:t(?:\s[^>]*)?>)\s{2,}",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex DupLuyenDocRegex = new Regex(
            @"(LUYỆN\s*ĐỌC\s*[:：]\s*)+LUYỆN\s*ĐỌC\s*[:：]\s*",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex DupHdtcdRegex = new Regex(
            @"(HĐTCĐ\s*[:：]\s*)+HĐTCĐ\s*[:：]\s*",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex DoubleColonInTextRegex = new Regex(
            @"(:|：)\s*[:：]+",
            RegexOptions.Compiled);

        private static readonly Regex TextRunContentRegex = new Regex(
            @"<w:t(\b[^>]*)>([\s\S]*?)</w:t>",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex DurationParenRegex = new Regex(
            @"\s*\(\s*(?:khoảng?\s*)?\d+(?:[–\-]\d+)?\s*phút\s*\)",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex DurationDashRegex = new Regex(
            @"\s*-\s*\d+\s*phút",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex DurationLabelRegex = new Regex(
            @"Thời\s*lượng\s*:\s*\d+\s*phút",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        public static string NormalizeAndCenterHeadingParagraphs(string? documentXml)
        {
            if (string.IsNullOrEmpty(documentXml)) return documentXml ?? string.Empty;

            var reqMatch = SectionIHeadingRegex.Match(documentXml!);
            var cutoffIndex = reqMatch.Success ? reqMatch.Index : Math.Min(3000, documentXml!.Length);
            var headerRegion = documentXml!.Substring(0, cutoffIndex);
            var remainder = documentXml.Substring(cutoffIndex);

            var updatedHeader = OoxmlTextWriter.ForEachOuterParagraphSafely(headerRegion, pXml =>
            {
                var masked = OoxmlTextWriter.MaskOpaqueContainers(pXml);
                var xml = masked.Masked;
                var textContent = Regex.Replace(xml, @"<[^>]+>", string.Empty).Trim();

                if (PeriodHeadingTextRegex.IsMatch(textContent))
                {
                    if (TabsElementRegex.IsMatch(xml))
                    {
                        xml = TabsElementRegex.Replace(xml, "<w:tabs><w:tab w:val=\"center\" w:pos=\"4700\"/></w:tabs>", 1);
                    }
                    else
                    {
                        xml = InsertParagraphPropertyChild(xml, "<w:tabs><w:tab w:val=\"center\" w:pos=\"4700\"/></w:tabs>");
                    }

                    xml = PeriodRunExactRegex.Replace(xml, "$1TIẾT $2:$3");
                    xml = PeriodRunMultiSpaceRegex.Replace(xml, "$1TIẾT $2:  ");

                    xml = ResidualPeriodDotRunRegex.Replace(xml, "$1$2");
                    xml = ResidualPeriodDotWithSpacesRegex.Replace(xml, "$1  ");
                    xml = ResidualPeriodPunctRegex.Replace(xml, "$1");

                    xml = PeriodSameRunSpacesRegex.Replace(xml, m =>
                        $"{m.Groups[1].Value}</w:t></w:r><w:r><w:tab/></w:r><w:r><w:t xml:space=\"preserve\">{m.Groups[2].Value.TrimStart()}");

                    xml = MultiSpaceOnlyRunRegex.Replace(xml, "<w:r><w:tab/></w:r>");
                    xml = TextRunContentRegex.Replace(xml, m =>
                    {
                        var cleaned = DoubleColonInTextRegex.Replace(m.Groups[2].Value, ":");
                        return cleaned != m.Groups[2].Value ? $"<w:t{m.Groups[1].Value}>{cleaned}</w:t>" : m.Value;
                    });
                }
                else if (StandaloneSubjectHeadingTextRegex.IsMatch(textContent))
                {
                    if (JcElementRegex.IsMatch(xml))
                    {
                        xml = JcElementRegex.Replace(xml, "<w:jc w:val=\"center\"/>", 1);
                    }
                    else
                    {
                        xml = InsertParagraphPropertyChild(xml, "<w:jc w:val=\"center\"/>");
                    }

                    xml = LeadingMultiSpaceInRunRegex.Replace(xml, "$1");
                    xml = MultiSpaceOnlyRunRegex.Replace(xml, string.Empty);

                    xml = DupLuyenDocRegex.Replace(xml, "LUYỆN ĐỌC: ");
                    xml = DupHdtcdRegex.Replace(xml, "HĐTCĐ: ");
                    xml = TextRunContentRegex.Replace(xml, m =>
                    {
                        var cleaned = DoubleColonInTextRegex.Replace(m.Groups[2].Value, ":");
                        return cleaned != m.Groups[2].Value ? $"<w:t{m.Groups[1].Value}>{cleaned}</w:t>" : m.Value;
                    });
                }

                return OoxmlTextWriter.UnmaskOpaqueContainers(xml, masked.Blocks);
            });

            return updatedHeader + remainder;
        }

        public static string StripDurationNotations(string? xml)
        {
            if (string.IsNullOrEmpty(xml)) return xml ?? string.Empty;
            return TextRunContentRegex.Replace(xml!, m =>
            {
                var attrs = m.Groups[1].Value;
                var text = m.Groups[2].Value;
                var cleaned = DurationParenRegex.Replace(text, string.Empty);
                cleaned = DurationDashRegex.Replace(cleaned, string.Empty);
                cleaned = DurationLabelRegex.Replace(cleaned, string.Empty);
                return cleaned != text ? $"<w:t{attrs}>{cleaned}</w:t>" : m.Value;
            });
        }

        public static string PostNormalizeDocumentXml(string? documentXml)
        {
            if (string.IsNullOrEmpty(documentXml)) return string.Empty;

            var xml = NormalizeAndCenterHeadingParagraphs(documentXml);
            xml = StripDurationNotations(xml);
            xml = OoxmlTextWriter.NormalizeParagraphsInXml(xml);
            xml = OoxmlTextWriter.StandardizeRuns14ptInXml(xml);
            xml = OoxmlTextWriter.ClampDottedLinesTo95(xml);
            return xml;
        }

        /// <summary>
        /// Post-processes word/document.xml inside an existing DOCX package in-place inside a copy of the bytes,
        /// leaving all other ZIP parts byte-for-byte untouched.
        /// </summary>
        public static byte[] PostProcessDocxBytes(byte[] docxBytes)
        {
            if (docxBytes == null || docxBytes.Length == 0)
            {
                throw new DocxPackageException("INVALID_DOCX", "Dữ liệu DOCX rỗng.");
            }

            using var ms = new MemoryStream();
            ms.Write(docxBytes, 0, docxBytes.Length);
            ms.Position = 0;

            using (var archive = new ZipArchive(ms, ZipArchiveMode.Update, leaveOpen: true))
            {
                var docEntry = archive.Entries.FirstOrDefault(e =>
                    string.Equals(NormalizeEntryName(e.FullName), "word/document.xml", StringComparison.OrdinalIgnoreCase));

                if (docEntry == null)
                {
                    throw new DocxPackageException("DOCUMENT_XML_MISSING", "Tệp DOCX thiếu phần word/document.xml.");
                }

                string origXml;
                using (var entryStream = docEntry.Open())
                using (var reader = new StreamReader(entryStream, Encoding.UTF8, detectEncodingFromByteOrderMarks: true))
                {
                    origXml = reader.ReadToEnd();
                }

                var updatedXml = PostNormalizeDocumentXml(origXml);

                if (!string.Equals(updatedXml, origXml, StringComparison.Ordinal))
                {
                    var utf8NoBom = new UTF8Encoding(encoderShouldEmitUTF8Identifier: false);
                    var updatedBytes = utf8NoBom.GetBytes(updatedXml);
                    using (var entryStream = docEntry.Open())
                    {
                        entryStream.SetLength(0);
                        entryStream.Write(updatedBytes, 0, updatedBytes.Length);
                    }
                }
            }

            return ms.ToArray();
        }

        public static string EditDocumentXml(
            string? documentXml,
            LessonPlanRenderInput input,
            TemplateAnalysisProfile? analysis = null)
        {
            if (string.IsNullOrEmpty(documentXml)) return string.Empty;
            if (input == null) throw new ArgumentNullException(nameof(input));

            var slots = TemplateMappingEngine.MapLessonPlanToTemplateSlots(analysis, input);
            var mappings = analysis?.Mappings ?? new TemplateMappings();

            if (IsTableTargeted(mappings.RequirementsSection) ||
                IsTableTargeted(mappings.MaterialsSection) ||
                IsTableTargeted(mappings.AdjustmentsSection))
            {
                throw new DocxPackageException(
                    "UNSUPPORTED_SECTION_TABLE_MAPPING",
                    "Ánh xạ phần nội dung nhắm vào bảng hiện chưa được hỗ trợ.");
            }

            var modifiedXml = documentXml!;
            var schedule = input.Schedule;
            var lessonTitle = input.Identity.LessonTitle;
            var lessonPart = input.Identity.LessonPart ?? schedule?.LessonPart;
            var lessonNumber = input.Identity.LessonNumber ?? schedule?.LessonNumber;

            if (modifiedXml.IndexOf('[') >= 0 || modifiedXml.IndexOf('{') >= 0)
            {
                modifiedXml = OoxmlTextWriter.ForEachOuterParagraphSafely(modifiedXml, fullMatch =>
                {
                    var replaced = OoxmlTextWriter.ReplacePlaceholdersInParagraph(fullMatch, slots.Placeholders);
                    replaced = OoxmlTextWriter.ReplaceContextualPlaceholdersInParagraph(
                        replaced,
                        schedule,
                        slots.Placeholders,
                        lessonTitle,
                        lessonPart,
                        lessonNumber);
                    return replaced;
                });
            }

            modifiedXml = NormalizeAndCenterHeadingParagraphs(modifiedXml);

            if (mappings.ActivityTable != null && input.Activities.Count > 0)
            {
                modifiedXml = OoxmlTableRenderer.RenderActivityTableInDocumentXml(
                    modifiedXml,
                    mappings.ActivityTable,
                    input.Activities,
                    input.Options?.IncludeSourceReferences ?? false);
            }

            return PostNormalizeDocumentXml(modifiedXml);
        }

        private static string InsertParagraphPropertyChild(string pXml, string childXml)
        {
            if (SelfClosingPPrRegex.IsMatch(pXml))
            {
                return SelfClosingPPrRegex.Replace(pXml, $"<w:pPr$1>{childXml}</w:pPr>", 1);
            }
            if (OpenPPrRegex.IsMatch(pXml))
            {
                return OpenPPrRegex.Replace(pXml, m => m.Value + childXml, 1);
            }
            return OpenPStartRegex.Replace(pXml, $"$1<w:pPr>{childXml}</w:pPr>", 1);
        }

        private static bool IsTableTargeted(SectionMappingEntry? entry)
        {
            return entry != null &&
                   (string.Equals(entry.TargetType, "table", StringComparison.OrdinalIgnoreCase) ||
                    entry.InsideTable == true ||
                    entry.TableIndex.HasValue);
        }

        private static string NormalizeEntryName(string fullName)
        {
            return (fullName ?? string.Empty).Replace('\\', '/').TrimStart('/');
        }
    }
}
