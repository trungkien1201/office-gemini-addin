using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;
using System.Xml.Linq;

namespace AiOffice.Core.Teacher.Templates
{
    /// <summary>
    /// Reads and validates Word (.docx) OPC packages safely:
    /// ZIP signature verification, Zip Slip traversal prevention, ZIP bomb decompression bounds,
    /// XML DTD/XXE prohibition (DtdProcessing.Prohibit), and ordered block / metadata extraction.
    /// </summary>
    public static class DocxPackageReader
    {
        public const int MaxDocxBufferSize = TemplateConstants.MaxDocxBufferSize;
        public const int MaxDocumentXmlSize = TemplateConstants.MaxDocumentXmlSize;
        public const int MaxXmlPartSize = TemplateConstants.MaxXmlPartSize;
        public const int MaxTotalXmlUncompressedBytes = TemplateConstants.MaxTotalXmlUncompressedBytes;
        public const int MaxZipEntries = TemplateConstants.MaxZipEntries;

        private static readonly Regex HeaderFileRegex = new Regex(@"^word/header\d*\.xml$", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex FooterFileRegex = new Regex(@"^word/footer\d*\.xml$", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex ThemeFileRegex = new Regex(@"^word/theme/theme\d*\.xml$", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex MediaFileRegex = new Regex(@"^word/media/", RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private sealed class SizeTracker
        {
            public long TotalBytes;
            public long MaxTotalBytes;
        }

        private sealed class StyleInfo
        {
            public string StyleId { get; set; } = string.Empty;
            public string? Name { get; set; }
            public string? BasedOn { get; set; }
            public int? OutlineLevel { get; set; }
            public string? FontName { get; set; }
            public double? FontSizePt { get; set; }
            public int? LineSpacing { get; set; }
            public string? LineRule { get; set; }
            public int? SpaceBefore { get; set; }
            public int? SpaceAfter { get; set; }
        }

        public static string ComputeBufferHash(byte[] buffer)
        {
            if (buffer == null)
            {
                throw new ArgumentNullException(nameof(buffer), "Invalid buffer provided for hash computation.");
            }
            return TeacherStorage.ComputeSha256Hex(buffer);
        }

        public static bool ValidateZipMagic(byte[]? buffer)
        {
            return TeacherUtils.ValidateFileSignature(buffer, "docx");
        }

        private static bool IsOle2CompoundSignature(byte[] buffer)
        {
            return buffer.Length >= 8 &&
                   buffer[0] == 0xD0 && buffer[1] == 0xCF && buffer[2] == 0x11 && buffer[3] == 0xE0 &&
                   buffer[4] == 0xA1 && buffer[5] == 0xB1 && buffer[6] == 0x1A && buffer[7] == 0xE1;
        }

        public static DocxPackage ReadPackageFromFile(string docxPath, DocxReadOptions? options = null)
        {
            if (string.IsNullOrWhiteSpace(docxPath))
            {
                throw new DocxPackageException("INVALID_DOCX", "Đường dẫn tệp Word (.docx) không hợp lệ.");
            }
            if (!File.Exists(docxPath))
            {
                throw new FileNotFoundException("Không tìm thấy tệp Word (.docx).", docxPath);
            }
            var bytes = File.ReadAllBytes(docxPath);
            return ReadPackage(bytes, options);
        }

        public static DocxPackage ReadPackage(byte[]? buffer, DocxReadOptions? options = null)
        {
            var opts = options ?? new DocxReadOptions();
            var maxBufferSize = opts.MaxBufferSize > 0 ? opts.MaxBufferSize : MaxDocxBufferSize;
            var maxEntries = opts.MaxEntries > 0 ? opts.MaxEntries : MaxZipEntries;
            var maxDocXmlSize = opts.MaxDocumentXmlSize > 0 ? opts.MaxDocumentXmlSize : MaxDocumentXmlSize;
            var maxPartSize = opts.MaxXmlPartSize > 0 ? opts.MaxXmlPartSize : MaxXmlPartSize;
            var maxTotalXml = opts.MaxTotalXmlBytes > 0 ? opts.MaxTotalXmlBytes : MaxTotalXmlUncompressedBytes;

            ValidateBufferHeader(buffer, maxBufferSize);
            var nonNullBuffer = buffer!;
            var fileHash = ComputeBufferHash(nonNullBuffer);

            using var memStream = new MemoryStream(nonNullBuffer, writable: false);
            ZipArchive archive;
            try
            {
                archive = new ZipArchive(memStream, ZipArchiveMode.Read, leaveOpen: false);
            }
            catch (Exception ex) when (ex is InvalidDataException || ex is IOException || ex is ArgumentException)
            {
                throw new DocxPackageException("INVALID_DOCX", $"Không thể giải nén cấu trúc tệp Word DOCX: {ex.Message}", ex);
            }

            using (archive)
            {
                var entryNames = ValidateArchiveEntries(archive, maxEntries);

                var docEntry = FindEntry(archive, "word/document.xml");
                if (docEntry == null)
                {
                    var hasEncryptionInfo = FindEntry(archive, "EncryptionInfo") != null;
                    var hasEncryptedPkg = FindEntry(archive, "EncryptedPackage") != null;
                    if (hasEncryptionInfo && hasEncryptedPkg)
                    {
                        throw new DocxPackageException("INVALID_DOCX", "Tệp DOCX đang được mã hóa mật khẩu, không thể phân tích.");
                    }
                    throw new DocxPackageException("DOCUMENT_XML_MISSING", "Tệp DOCX không hợp lệ: thiếu phần nội dung chính word/document.xml.");
                }

                var tracker = new SizeTracker { MaxTotalBytes = maxTotalXml };

                var documentXml = SafeReadXmlPart(docEntry, "word/document.xml", maxDocXmlSize, tracker);
                var stylesXml = SafeReadXmlPart(FindEntry(archive, "word/styles.xml"), "word/styles.xml", maxPartSize, tracker);
                var numberingXml = SafeReadXmlPart(FindEntry(archive, "word/numbering.xml"), "word/numbering.xml", maxPartSize, tracker);
                var settingsXml = SafeReadXmlPart(FindEntry(archive, "word/settings.xml"), "word/settings.xml", maxPartSize, tracker);
                var contentTypesXml = SafeReadXmlPart(FindEntry(archive, "[Content_Types].xml"), "[Content_Types].xml", maxPartSize, tracker);
                var documentRelsXml = SafeReadXmlPart(FindEntry(archive, "word/_rels/document.xml.rels"), "word/_rels/document.xml.rels", maxPartSize, tracker);

                var headers = new List<DocxPartContent>();
                var footers = new List<DocxPartContent>();
                var themes = new List<DocxPartContent>();
                var media = new List<DocxMediaEntry>();

                foreach (var entry in archive.Entries)
                {
                    var normName = NormalizeZipEntryName(entry.FullName);
                    if (IsDirectoryEntry(entry, normName)) continue;

                    if (HeaderFileRegex.IsMatch(normName))
                    {
                        var xml = SafeReadXmlPart(entry, normName, maxPartSize, tracker);
                        var hdrDoc = ParseXmlSafely(xml, normName);
                        headers.Add(new DocxPartContent
                        {
                            Name = normName,
                            Xml = xml,
                            Text = ExtractPlainTextFromPart(hdrDoc)
                        });
                    }
                    else if (FooterFileRegex.IsMatch(normName))
                    {
                        var xml = SafeReadXmlPart(entry, normName, maxPartSize, tracker);
                        var ftrDoc = ParseXmlSafely(xml, normName);
                        footers.Add(new DocxPartContent
                        {
                            Name = normName,
                            Xml = xml,
                            Text = ExtractPlainTextFromPart(ftrDoc)
                        });
                    }
                    else if (ThemeFileRegex.IsMatch(normName))
                    {
                        var xml = SafeReadXmlPart(entry, normName, maxPartSize, tracker);
                        ParseXmlSafely(xml, normName);
                        themes.Add(new DocxPartContent
                        {
                            Name = normName,
                            Xml = xml
                        });
                    }
                    else if (MediaFileRegex.IsMatch(normName))
                    {
                        media.Add(new DocxMediaEntry { Name = normName });
                    }
                }

                // Validate XML safety (DTD/XXE prohibition) on all core parts
                var docXDoc = ParseXmlSafely(documentXml, "word/document.xml");
                XDocument? stylesXDoc = string.IsNullOrWhiteSpace(stylesXml) ? null : ParseXmlSafely(stylesXml, "word/styles.xml");
                if (!string.IsNullOrWhiteSpace(numberingXml)) ParseXmlSafely(numberingXml, "word/numbering.xml");
                if (!string.IsNullOrWhiteSpace(settingsXml)) ParseXmlSafely(settingsXml, "word/settings.xml");
                if (!string.IsNullOrWhiteSpace(contentTypesXml)) ParseXmlSafely(contentTypesXml, "[Content_Types].xml");
                XDocument? relsXDoc = string.IsNullOrWhiteSpace(documentRelsXml) ? null : ParseXmlSafely(documentRelsXml, "word/_rels/document.xml.rels");

                var pkg = new DocxPackage
                {
                    FileHash = fileHash,
                    FileSizeBytes = nonNullBuffer.Length,
                    DocumentXml = documentXml,
                    StylesXml = stylesXml,
                    NumberingXml = numberingXml,
                    SettingsXml = settingsXml,
                    ContentTypesXml = contentTypesXml,
                    DocumentRelsXml = documentRelsXml,
                    Headers = headers,
                    Footers = footers,
                    Themes = themes,
                    Media = media,
                    AllEntries = entryNames
                };

                PopulateExtractedPackageModel(pkg, docXDoc, stylesXDoc, relsXDoc);
                return pkg;
            }
        }

        public static DocxPackageInventory InventoryPackage(byte[]? buffer, DocxReadOptions? options = null)
        {
            var opts = options ?? new DocxReadOptions();
            var maxBufferSize = opts.MaxBufferSize > 0 ? opts.MaxBufferSize : MaxDocxBufferSize;
            var maxEntries = opts.MaxEntries > 0 ? opts.MaxEntries : MaxZipEntries;

            ValidateBufferHeader(buffer, maxBufferSize);
            var nonNullBuffer = buffer!;
            var fileHash = ComputeBufferHash(nonNullBuffer);

            using var memStream = new MemoryStream(nonNullBuffer, writable: false);
            ZipArchive archive;
            try
            {
                archive = new ZipArchive(memStream, ZipArchiveMode.Read, leaveOpen: false);
            }
            catch (Exception ex) when (ex is InvalidDataException || ex is IOException || ex is ArgumentException)
            {
                throw new DocxPackageException("INVALID_DOCX", $"Không thể giải nén cấu trúc tệp Word DOCX: {ex.Message}", ex);
            }

            using (archive)
            {
                var entries = ValidateArchiveEntries(archive, maxEntries);
                return new DocxPackageInventory
                {
                    FileHash = fileHash,
                    FileSizeBytes = nonNullBuffer.Length,
                    EntryCount = entries.Count,
                    Entries = entries,
                    HasDocumentXml = FindEntry(archive, "word/document.xml") != null,
                    HasStyles = FindEntry(archive, "word/styles.xml") != null,
                    HasNumbering = FindEntry(archive, "word/numbering.xml") != null,
                    HeaderCount = entries.Count(e => HeaderFileRegex.IsMatch(e)),
                    FooterCount = entries.Count(e => FooterFileRegex.IsMatch(e)),
                    MediaCount = entries.Count(e => MediaFileRegex.IsMatch(e))
                };
            }
        }

        public static XDocument ParseXmlSafely(string xml, string partName)
        {
            if (string.IsNullOrWhiteSpace(xml))
            {
                throw new DocxPackageException("INVALID_DOCX", $"Phần {partName} trống hoặc không chứa XML hợp lệ.");
            }

            var cleanXml = xml.TrimStart('\uFEFF');
            var settings = new XmlReaderSettings
            {
                DtdProcessing = DtdProcessing.Prohibit,
                XmlResolver = null,
                IgnoreWhitespace = false,
                MaxCharactersInDocument = 30_000_000
            };

            try
            {
                using var stringReader = new StringReader(cleanXml);
                using var xmlReader = XmlReader.Create(stringReader, settings);
                return XDocument.Load(xmlReader, LoadOptions.PreserveWhitespace);
            }
            catch (XmlException ex)
            {
                throw new DocxPackageException("INVALID_DOCX", $"Phần {partName} chứa XML không hợp lệ hoặc khai báo DTD bị cấm: {ex.Message}", ex);
            }
        }

        private static void ValidateBufferHeader(byte[]? buffer, int maxBufferSize)
        {
            if (buffer == null || buffer.Length == 0)
            {
                throw new DocxPackageException("INVALID_DOCX", "Tệp Word (.docx) không hợp lệ hoặc dữ liệu trống.");
            }

            if (buffer.Length > maxBufferSize)
            {
                var sizeMb = (int)Math.Round(buffer.Length / (1024.0 * 1024.0));
                var limitMb = (int)Math.Round(maxBufferSize / (1024.0 * 1024.0));
                throw new DocxPackageException("INVALID_DOCX", $"Dung lượng tệp DOCX ({sizeMb}MB) vượt quá giới hạn cho phép ({limitMb}MB).");
            }

            if (!ValidateZipMagic(buffer))
            {
                if (IsOle2CompoundSignature(buffer))
                {
                    throw new DocxPackageException("INVALID_DOCX", "Tệp có định dạng OLE2/được mã hóa mật khẩu hoặc .doc cũ, không phải tệp .docx (ZIP) hợp lệ.");
                }
                throw new DocxPackageException("INVALID_DOCX", "Tệp không phải là định dạng nén ZIP/DOCX hợp lệ (thiếu chữ ký ZIP 50 4B 03 04).");
            }
        }

        private static List<string> ValidateArchiveEntries(ZipArchive archive, int maxEntries)
        {
            var entries = archive.Entries;
            if (entries.Count > maxEntries)
            {
                throw new DocxPackageException("INVALID_DOCX", $"Tệp DOCX chứa quá nhiều tệp con ({entries.Count} > {maxEntries}).");
            }

            var entryNames = new List<string>(entries.Count);
            foreach (var entry in entries)
            {
                var rawName = entry.FullName ?? string.Empty;
                if (IsUnsafeZipEntryPath(rawName))
                {
                    throw new DocxPackageException("INVALID_DOCX", "Tệp DOCX chứa đường dẫn nén không an toàn (Zip Slip).");
                }
                entryNames.Add(NormalizeZipEntryName(rawName));
            }
            return entryNames;
        }

        private static bool IsUnsafeZipEntryPath(string rawName)
        {
            if (string.IsNullOrWhiteSpace(rawName)) return true;
            if (rawName.IndexOf('\0') >= 0) return true;
            if (rawName.StartsWith("/", StringComparison.Ordinal) || rawName.StartsWith("\\", StringComparison.Ordinal)) return true;
            if (rawName.IndexOf("..", StringComparison.Ordinal) >= 0) return true;
            if (rawName.Length >= 2 && rawName[1] == ':') return true;

            var segments = rawName.Split(new[] { '/', '\\' }, StringSplitOptions.RemoveEmptyEntries);
            foreach (var seg in segments)
            {
                if (seg == "." || seg == "..") return true;
            }
            return false;
        }

        private static string NormalizeZipEntryName(string rawName)
        {
            return (rawName ?? string.Empty).Replace('\\', '/');
        }

        private static bool IsDirectoryEntry(ZipArchiveEntry entry, string normalizedName)
        {
            return normalizedName.EndsWith("/", StringComparison.Ordinal) ||
                   (string.IsNullOrEmpty(entry.Name) && normalizedName.Length > 0);
        }

        private static ZipArchiveEntry? FindEntry(ZipArchive archive, string targetPath)
        {
            foreach (var entry in archive.Entries)
            {
                var norm = NormalizeZipEntryName(entry.FullName);
                if (string.Equals(norm, targetPath, StringComparison.OrdinalIgnoreCase))
                {
                    return entry;
                }
            }
            return null;
        }

        private static string SafeReadXmlPart(ZipArchiveEntry? entry, string partName, int maxSize, SizeTracker tracker)
        {
            if (entry == null) return string.Empty;

            if (entry.Length > maxSize)
            {
                var sizeMb = Math.Max(1, (int)Math.Round(entry.Length / (1024.0 * 1024.0)));
                var maxMb = Math.Max(1, (int)Math.Round(maxSize / (1024.0 * 1024.0)));
                throw new DocxPackageException("INVALID_DOCX", $"Phần {partName} ({sizeMb}MB) vượt quá giới hạn an toàn cho phép ({maxMb}MB).");
            }

            try
            {
                using var stream = entry.Open();
                using var outStream = new MemoryStream();
                var buffer = new byte[16384];
                long partBytes = 0;
                int bytesRead;

                while ((bytesRead = stream.Read(buffer, 0, buffer.Length)) > 0)
                {
                    partBytes += bytesRead;
                    if (partBytes > maxSize)
                    {
                        var sizeMb = Math.Max(1, (int)Math.Round(partBytes / (1024.0 * 1024.0)));
                        var maxMb = Math.Max(1, (int)Math.Round(maxSize / (1024.0 * 1024.0)));
                        throw new DocxPackageException("INVALID_DOCX", $"Phần {partName} ({sizeMb}MB) vượt quá giới hạn an toàn cho phép ({maxMb}MB).");
                    }

                    tracker.TotalBytes += bytesRead;
                    if (tracker.TotalBytes > tracker.MaxTotalBytes)
                    {
                        var totalMb = Math.Max(1, (int)Math.Round(tracker.TotalBytes / (1024.0 * 1024.0)));
                        throw new DocxPackageException("INVALID_DOCX", $"Tổng dung lượng XML giải nén ({totalMb}MB) vượt quá giới hạn an toàn cho phép.");
                    }

                    outStream.Write(buffer, 0, bytesRead);
                }

                outStream.Position = 0;
                using var reader = new StreamReader(outStream, Encoding.UTF8, detectEncodingFromByteOrderMarks: true);
                return reader.ReadToEnd();
            }
            catch (DocxPackageException)
            {
                throw;
            }
            catch (Exception ex) when (ex is InvalidDataException || ex is NotSupportedException || ex is IOException)
            {
                throw new DocxPackageException("INVALID_DOCX", $"Không thể đọc phần {partName} trong tệp DOCX: {ex.Message}", ex);
            }
        }

        internal static void PopulateExtractedPackageModel(
            DocxPackage pkg,
            XDocument docXDoc,
            XDocument? stylesXDoc,
            XDocument? relsXDoc)
        {
            var relMap = ParseRelationships(relsXDoc);
            var stylesMap = ParseStylesMap(stylesXDoc, out var defaultFont, out var defaultFontSizePt, out var defaultSpacing);
            var sections = ExtractSections(docXDoc, relMap);
            var primarySection = sections[sections.Count - 1];

            pkg.PageSetup = new DocxPageSetup
            {
                SectionCount = sections.Count,
                Sections = sections,
                PageSize = primarySection.PageSize,
                Orientation = primarySection.Orientation,
                Margins = primarySection.Margins
            };

            var fontOccurrences = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            var sizeOccurrences = new Dictionary<double, int>();
            var lineOccurrences = new Dictionary<int, int>();
            var lineRuleByLine = new Dictionary<int, string?>();
            var beforeOccurrences = new Dictionary<int, int>();
            var afterOccurrences = new Dictionary<int, int>();

            var orderedBlocks = new List<DocxOrderedBlock>();
            var flatParagraphs = new List<DocxParagraphInfo>();
            var tables = new List<DocxTableInfo>();

            var body = FindChild(docXDoc.Root, "body");
            if (body != null)
            {
                TraverseBodyElements(
                    body,
                    insideContentControl: false,
                    stylesMap,
                    orderedBlocks,
                    flatParagraphs,
                    tables,
                    fontOccurrences,
                    sizeOccurrences,
                    lineOccurrences,
                    lineRuleByLine,
                    beforeOccurrences,
                    afterOccurrences);
            }

            if (fontOccurrences.Count > 0)
            {
                defaultFont = fontOccurrences.OrderByDescending(kv => kv.Value).First().Key;
            }
            if (sizeOccurrences.Count > 0)
            {
                var topSize = sizeOccurrences.OrderByDescending(kv => kv.Value).First().Key;
                if (topSize > 0) defaultFontSizePt = topSize;
            }

            int? dominantLine = null;
            string? dominantLineRule = null;
            if (lineOccurrences.Count > 0)
            {
                dominantLine = lineOccurrences.OrderByDescending(kv => kv.Value).First().Key;
                lineRuleByLine.TryGetValue(dominantLine.Value, out dominantLineRule);
            }
            else if (defaultSpacing?.Line != null)
            {
                dominantLine = defaultSpacing.Line;
                dominantLineRule = defaultSpacing.LineRule;
            }

            int? dominantBefore = beforeOccurrences.Count > 0
                ? beforeOccurrences.OrderByDescending(kv => kv.Value).First().Key
                : defaultSpacing?.Before;
            int? dominantAfter = afterOccurrences.Count > 0
                ? afterOccurrences.OrderByDescending(kv => kv.Value).First().Key
                : defaultSpacing?.After;

            double? multiplier = null;
            if (dominantLine.HasValue && dominantLine.Value > 0 &&
                (string.IsNullOrEmpty(dominantLineRule) || string.Equals(dominantLineRule, "auto", StringComparison.OrdinalIgnoreCase)))
            {
                multiplier = Math.Round(dominantLine.Value / 240.0, 2);
            }

            var detectedFonts = fontOccurrences.Keys.ToList();
            if (detectedFonts.Count == 0 && !string.IsNullOrWhiteSpace(defaultFont))
            {
                detectedFonts.Add(defaultFont);
            }

            var detectedSizes = sizeOccurrences.Keys.OrderBy(s => s).ToList();
            if (detectedSizes.Count == 0 && defaultFontSizePt > 0)
            {
                detectedSizes.Add(defaultFontSizePt);
            }

            pkg.OrderedBlocks = orderedBlocks;
            pkg.Paragraphs = flatParagraphs;
            pkg.Tables = tables;
            pkg.Typography = new TemplateTypography
            {
                DefaultFont = defaultFont,
                DefaultFontSizePt = defaultFontSizePt,
                LineSpacingTwips = dominantLine,
                LineSpacingMultiplier = multiplier,
                LineRule = dominantLineRule,
                SpaceBeforeTwips = dominantBefore,
                SpaceAfterTwips = dominantAfter,
                DetectedFonts = detectedFonts,
                DetectedFontSizesPt = detectedSizes
            };
        }

        private static void TraverseBodyElements(
            XElement container,
            bool insideContentControl,
            Dictionary<string, StyleInfo> stylesMap,
            List<DocxOrderedBlock> orderedBlocks,
            List<DocxParagraphInfo> flatParagraphs,
            List<DocxTableInfo> tables,
            Dictionary<string, int> fontOccurrences,
            Dictionary<double, int> sizeOccurrences,
            Dictionary<int, int> lineOccurrences,
            Dictionary<int, string?> lineRuleByLine,
            Dictionary<int, int> beforeOccurrences,
            Dictionary<int, int> afterOccurrences)
        {
            foreach (var child in container.Elements())
            {
                var local = child.Name.LocalName;
                if (local == "Fallback" || local == "del" || local == "sectPr") continue;

                if (local == "sdt")
                {
                    var sdtContent = FindChild(child, "sdtContent");
                    if (sdtContent != null)
                    {
                        TraverseBodyElements(
                            sdtContent,
                            insideContentControl: true,
                            stylesMap,
                            orderedBlocks,
                            flatParagraphs,
                            tables,
                            fontOccurrences,
                            sizeOccurrences,
                            lineOccurrences,
                            lineRuleByLine,
                            beforeOccurrences,
                            afterOccurrences);
                    }
                    continue;
                }

                if (local == "Choice" || local == "AlternateContent")
                {
                    var target = local == "AlternateContent" ? FindChild(child, "Choice") : child;
                    if (target != null)
                    {
                        TraverseBodyElements(
                            target,
                            insideContentControl,
                            stylesMap,
                            orderedBlocks,
                            flatParagraphs,
                            tables,
                            fontOccurrences,
                            sizeOccurrences,
                            lineOccurrences,
                            lineRuleByLine,
                            beforeOccurrences,
                            afterOccurrences);
                    }
                    continue;
                }

                if (local == "p")
                {
                    if (child.IsEmpty && !child.HasElements) continue;
                    var pInfo = ParseParagraphElement(
                        child,
                        flatParagraphs.Count,
                        insideTable: false,
                        tableIndex: null,
                        insideContentControl: insideContentControl,
                        stylesMap,
                        fontOccurrences,
                        sizeOccurrences,
                        lineOccurrences,
                        lineRuleByLine,
                        beforeOccurrences,
                        afterOccurrences);

                    flatParagraphs.Add(pInfo);
                    orderedBlocks.Add(new DocxOrderedBlock
                    {
                        Kind = "paragraph",
                        BlockIndex = orderedBlocks.Count,
                        Paragraph = pInfo
                    });
                }
                else if (local == "tbl")
                {
                    var tblInfo = ParseTableElement(
                        child,
                        tables.Count,
                        insideContentControl,
                        stylesMap,
                        flatParagraphs,
                        fontOccurrences,
                        sizeOccurrences,
                        lineOccurrences,
                        lineRuleByLine,
                        beforeOccurrences,
                        afterOccurrences);

                    tables.Add(tblInfo);
                    orderedBlocks.Add(new DocxOrderedBlock
                    {
                        Kind = "table",
                        BlockIndex = orderedBlocks.Count,
                        Table = tblInfo
                    });
                }
            }
        }

        private static DocxParagraphInfo ParseParagraphElement(
            XElement pEl,
            int pIndex,
            bool insideTable,
            int? tableIndex,
            bool insideContentControl,
            Dictionary<string, StyleInfo> stylesMap,
            Dictionary<string, int> fontOccurrences,
            Dictionary<double, int> sizeOccurrences,
            Dictionary<int, int> lineOccurrences,
            Dictionary<int, string?> lineRuleByLine,
            Dictionary<int, int> beforeOccurrences,
            Dictionary<int, int> afterOccurrences)
        {
            string? pStyle = null;
            string? alignment = null;
            DocxParagraphSpacing? spacing = null;
            int? directOutlineLvl = null;
            var keepNext = false;
            var keepLines = false;

            var pPr = FindChild(pEl, "pPr");
            if (pPr != null)
            {
                var pStyleEl = FindChild(pPr, "pStyle");
                if (pStyleEl != null) pStyle = GetAttr(pStyleEl, "val");

                var jcEl = FindChild(pPr, "jc");
                if (jcEl != null) alignment = GetAttr(jcEl, "val");

                var outlineEl = FindChild(pPr, "outlineLvl");
                if (outlineEl != null && int.TryParse(GetAttr(outlineEl, "val"), out var oLvl) && oLvl >= 0 && oLvl <= 8)
                {
                    directOutlineLvl = oLvl + 1;
                }

                var spEl = FindChild(pPr, "spacing");
                if (spEl != null)
                {
                    var before = TryParseIntAttr(spEl, "before");
                    var after = TryParseIntAttr(spEl, "after");
                    var line = TryParseIntAttr(spEl, "line");
                    var lineRule = GetAttr(spEl, "lineRule");
                    spacing = new DocxParagraphSpacing
                    {
                        Before = before,
                        After = after,
                        Line = line,
                        LineRule = lineRule
                    };

                    if (line.HasValue && line.Value > 0)
                    {
                        lineOccurrences[line.Value] = lineOccurrences.TryGetValue(line.Value, out var lc) ? lc + 1 : 1;
                        if (!lineRuleByLine.ContainsKey(line.Value) && !string.IsNullOrEmpty(lineRule))
                        {
                            lineRuleByLine[line.Value] = lineRule;
                        }
                    }
                    if (before.HasValue)
                    {
                        beforeOccurrences[before.Value] = beforeOccurrences.TryGetValue(before.Value, out var bc) ? bc + 1 : 1;
                    }
                    if (after.HasValue)
                    {
                        afterOccurrences[after.Value] = afterOccurrences.TryGetValue(after.Value, out var ac) ? ac + 1 : 1;
                    }
                }

                keepNext = IsTogglePropertyEnabled(FindChild(pPr, "keepNext"));
                keepLines = IsTogglePropertyEnabled(FindChild(pPr, "keepLines"));
            }

            var headingLevel = directOutlineLvl ?? ResolveHeadingLevel(pStyle, stylesMap);

            var sb = new StringBuilder();
            var isBold = false;
            var isItalic = false;
            var runFonts = new List<string>();
            var runFontSet = new HashSet<string>(StringComparer.Ordinal);
            double? dominantRunSize = null;

            foreach (var rEl in EnumerateDirectRuns(pEl))
            {
                var rPr = FindChild(rEl, "rPr");
                if (rPr != null)
                {
                    if (IsTogglePropertyEnabled(FindChild(rPr, "b"))) isBold = true;
                    if (IsTogglePropertyEnabled(FindChild(rPr, "i"))) isItalic = true;

                    var rFonts = FindChild(rPr, "rFonts");
                    if (rFonts != null)
                    {
                        var font = GetAttr(rFonts, "ascii") ?? GetAttr(rFonts, "hAnsi") ?? GetAttr(rFonts, "cs");
                        if (!string.IsNullOrWhiteSpace(font))
                        {
                            var trimmedFont = font!.Trim();
                            if (runFontSet.Add(trimmedFont)) runFonts.Add(trimmedFont);
                            fontOccurrences[trimmedFont] = fontOccurrences.TryGetValue(trimmedFont, out var fc) ? fc + 1 : 1;
                        }
                    }

                    var sz = FindChild(rPr, "sz");
                    if (sz != null && int.TryParse(GetAttr(sz, "val"), out var szVal) && szVal > 0)
                    {
                        var pt = Math.Round(szVal / 2.0, 1);
                        dominantRunSize = pt;
                        sizeOccurrences[pt] = sizeOccurrences.TryGetValue(pt, out var sc) ? sc + 1 : 1;
                    }
                }

                AppendRunText(rEl, sb);
            }

            var fullText = sb.ToString();
            var trimmed = fullText.Trim();

            return new DocxParagraphInfo
            {
                Index = pIndex,
                Text = trimmed,
                RawLength = fullText.Length,
                PStyle = pStyle,
                HeadingLevel = headingLevel,
                Alignment = alignment,
                Spacing = spacing,
                KeepNext = keepNext,
                KeepLines = keepLines,
                IsBold = isBold,
                IsItalic = isItalic,
                FontSize = dominantRunSize,
                Fonts = runFonts,
                InsideTable = insideTable,
                TableIndex = tableIndex,
                InsideContentControl = insideContentControl,
                DirectBodyParagraph = !insideTable && !insideContentControl
            };
        }

        private static DocxTableInfo ParseTableElement(
            XElement tblEl,
            int tableIndex,
            bool insideContentControl,
            Dictionary<string, StyleInfo> stylesMap,
            List<DocxParagraphInfo> flatParagraphs,
            Dictionary<string, int> fontOccurrences,
            Dictionary<double, int> sizeOccurrences,
            Dictionary<int, int> lineOccurrences,
            Dictionary<int, string?> lineRuleByLine,
            Dictionary<int, int> beforeOccurrences,
            Dictionary<int, int> afterOccurrences)
        {
            string? tblStyle = null;
            DocxTableWidth? tblWidth = null;
            string? tblLayout = null;
            string? tblAlignment = null;
            var hasBorders = false;

            var tblPr = FindChild(tblEl, "tblPr");
            if (tblPr != null)
            {
                var sEl = FindChild(tblPr, "tblStyle");
                if (sEl != null) tblStyle = GetAttr(sEl, "val");

                var wEl = FindChild(tblPr, "tblW");
                if (wEl != null)
                {
                    tblWidth = new DocxTableWidth
                    {
                        WidthTwips = TryParseIntAttr(wEl, "w") ?? 0,
                        Type = GetAttr(wEl, "type") ?? "dxa"
                    };
                }

                var lEl = FindChild(tblPr, "tblLayout");
                if (lEl != null) tblLayout = GetAttr(lEl, "type");

                var jcEl = FindChild(tblPr, "jc");
                if (jcEl != null) tblAlignment = GetAttr(jcEl, "val");

                hasBorders = FindChild(tblPr, "tblBorders") != null;
            }

            var gridCols = new List<DocxGridCol>();
            var tblGrid = FindChild(tblEl, "tblGrid");
            if (tblGrid != null)
            {
                foreach (var col in tblGrid.Elements().Where(e => e.Name.LocalName == "gridCol"))
                {
                    gridCols.Add(new DocxGridCol { WidthTwips = TryParseIntAttr(col, "w") ?? 0 });
                }
            }

            var rows = new List<DocxTableRowInfo>();
            var rowIndex = 0;

            foreach (var trEl in tblEl.Elements().Where(e => e.Name.LocalName == "tr"))
            {
                var trPr = FindChild(trEl, "trPr");
                var isHeader = trPr != null && IsTogglePropertyEnabled(FindChild(trPr, "tblHeader"));
                var cantSplit = trPr != null && IsTogglePropertyEnabled(FindChild(trPr, "cantSplit"));

                int? rowHeight = null;
                string? heightRule = null;
                if (trPr != null)
                {
                    var hEl = FindChild(trPr, "trHeight");
                    if (hEl != null)
                    {
                        rowHeight = TryParseIntAttr(hEl, "val");
                        heightRule = GetAttr(hEl, "hRule") ?? "atLeast";
                    }
                }

                var cells = new List<DocxTableCellInfo>();
                var cellIndex = 0;
                var currentLogicalCol = 0;

                foreach (var tcEl in trEl.Elements().Where(e => e.Name.LocalName == "tc"))
                {
                    var gridSpan = 1;
                    string? vMerge = null;
                    int? widthTwips = null;
                    string? shading = null;
                    string? verticalAlignment = null;

                    var tcPr = FindChild(tcEl, "tcPr");
                    if (tcPr != null)
                    {
                        var gsEl = FindChild(tcPr, "gridSpan");
                        if (gsEl != null)
                        {
                            var gsVal = TryParseIntAttr(gsEl, "val");
                            if (gsVal.HasValue && gsVal.Value >= 1) gridSpan = gsVal.Value;
                        }

                        var vmEl = FindChild(tcPr, "vMerge");
                        if (vmEl != null)
                        {
                            vMerge = GetAttr(vmEl, "val") ?? "continue";
                        }

                        var wEl = FindChild(tcPr, "tcW");
                        if (wEl != null)
                        {
                            widthTwips = TryParseIntAttr(wEl, "w");
                        }

                        var shdEl = FindChild(tcPr, "shd");
                        if (shdEl != null)
                        {
                            shading = GetAttr(shdEl, "fill");
                        }

                        var vaEl = FindChild(tcPr, "vAlign");
                        if (vaEl != null)
                        {
                            verticalAlignment = GetAttr(vaEl, "val");
                        }
                    }

                    var logicalStart = currentLogicalCol;
                    var logicalEnd = currentLogicalCol + gridSpan - 1;
                    currentLogicalCol += gridSpan;

                    var cellSb = new StringBuilder();
                    var cellParagraphTexts = new List<string>();
                    var nestedParagraphs = new List<DocxParagraphInfo>();
                    var hasBold = false;

                    foreach (var cellPara in EnumerateCellParagraphs(tcEl))
                    {
                        if (cellPara.IsEmpty && !cellPara.HasElements) continue;

                        var pInfo = ParseParagraphElement(
                            cellPara,
                            flatParagraphs.Count,
                            insideTable: true,
                            tableIndex: tableIndex,
                            insideContentControl: insideContentControl,
                            stylesMap,
                            fontOccurrences,
                            sizeOccurrences,
                            lineOccurrences,
                            lineRuleByLine,
                            beforeOccurrences,
                            afterOccurrences);

                        flatParagraphs.Add(pInfo);
                        nestedParagraphs.Add(pInfo);

                        if (pInfo.IsBold) hasBold = true;
                        if (!string.IsNullOrWhiteSpace(pInfo.Text))
                        {
                            cellParagraphTexts.Add(pInfo.Text);
                            if (cellSb.Length > 0) cellSb.Append(' ');
                            cellSb.Append(pInfo.Text);
                        }
                    }

                    cells.Add(new DocxTableCellInfo
                    {
                        CellIndex = cellIndex++,
                        LogicalStartColumn = logicalStart,
                        LogicalEndColumn = logicalEnd,
                        GridSpan = gridSpan,
                        VMerge = vMerge,
                        WidthTwips = widthTwips,
                        Shading = shading,
                        VerticalAlignment = verticalAlignment,
                        IsBold = hasBold,
                        Text = cellSb.ToString().Trim(),
                        Paragraphs = cellParagraphTexts,
                        NestedParagraphs = nestedParagraphs
                    });
                }

                rows.Add(new DocxTableRowInfo
                {
                    RowIndex = rowIndex++,
                    IsHeader = isHeader,
                    CantSplit = cantSplit,
                    Height = rowHeight,
                    HeightRule = heightRule,
                    Cells = cells,
                    RawXmlLength = trEl.ToString(SaveOptions.DisableFormatting).Length
                });
            }

            var logicalColumnCount = gridCols.Count;
            if (logicalColumnCount == 0)
            {
                foreach (var row in rows)
                {
                    var sumSpan = row.Cells.Sum(c => Math.Max(1, c.GridSpan));
                    if (sumSpan > logicalColumnCount) logicalColumnCount = sumSpan;
                }
            }

            return new DocxTableInfo
            {
                TableIndex = tableIndex,
                RowCount = rows.Count,
                LogicalColumnCount = logicalColumnCount,
                GridCols = gridCols,
                TblStyle = tblStyle,
                TblWidth = tblWidth,
                TblLayout = tblLayout,
                Alignment = tblAlignment,
                HasBorders = hasBorders,
                Rows = rows
            };
        }

        private static IEnumerable<XElement> EnumerateCellParagraphs(XElement container)
        {
            foreach (var child in container.Elements())
            {
                var local = child.Name.LocalName;
                if (local == "Fallback" || local == "del") continue;
                if (local == "p")
                {
                    yield return child;
                }
                else if (local == "sdt")
                {
                    var sdtContent = FindChild(child, "sdtContent");
                    if (sdtContent != null)
                    {
                        foreach (var nested in EnumerateCellParagraphs(sdtContent))
                        {
                            yield return nested;
                        }
                    }
                }
                else if (local == "tbl")
                {
                    // Traverse paragraphs inside nested tables in document order without flattening the nested table into outer rows
                    foreach (var tr in child.Elements().Where(e => e.Name.LocalName == "tr"))
                    {
                        foreach (var tc in tr.Elements().Where(e => e.Name.LocalName == "tc"))
                        {
                            foreach (var nested in EnumerateCellParagraphs(tc))
                            {
                                yield return nested;
                            }
                        }
                    }
                }
            }
        }

        private static IEnumerable<XElement> EnumerateDirectRuns(XElement pEl)
        {
            foreach (var child in pEl.Elements())
            {
                var local = child.Name.LocalName;
                if (local == "pPr" || local == "Fallback" || local == "del" || local == "sectPr") continue;
                if (local == "r")
                {
                    yield return child;
                }
                else if (local == "hyperlink" || local == "ins" || local == "smartTag" || local == "sdt")
                {
                    var target = local == "sdt" ? (FindChild(child, "sdtContent") ?? child) : child;
                    foreach (var nestedRun in EnumerateDirectRuns(target))
                    {
                        yield return nestedRun;
                    }
                }
                else if (local == "AlternateContent")
                {
                    var choice = FindChild(child, "Choice");
                    if (choice != null)
                    {
                        foreach (var nestedRun in EnumerateDirectRuns(choice))
                        {
                            yield return nestedRun;
                        }
                    }
                }
            }
        }

        private static void AppendRunText(XElement rEl, StringBuilder sb)
        {
            foreach (var child in rEl.Elements())
            {
                var local = child.Name.LocalName;
                if (local == "rPr" || local == "Fallback" || local == "drawing" || local == "pict" || local == "object") continue;

                if (local == "t")
                {
                    sb.Append(child.Value);
                }
                else if (local == "br")
                {
                    var brType = GetAttr(child, "type");
                    if (string.IsNullOrEmpty(brType) || string.Equals(brType, "textWrapping", StringComparison.OrdinalIgnoreCase))
                    {
                        sb.Append('\n');
                    }
                }
                else if (local == "cr")
                {
                    sb.Append('\n');
                }
                else if (local == "tab")
                {
                    sb.Append(' ');
                }
                else if (local == "AlternateContent")
                {
                    var choice = FindChild(child, "Choice");
                    if (choice != null) AppendRunText(choice, sb);
                }
            }
        }

        private static Dictionary<string, (string Id, string Type, string Target, string RawTarget)> ParseRelationships(XDocument? relsDoc)
        {
            var map = new Dictionary<string, (string, string, string, string)>(StringComparer.Ordinal);
            if (relsDoc?.Root == null) return map;

            foreach (var rel in relsDoc.Root.Elements().Where(e => e.Name.LocalName == "Relationship"))
            {
                var id = GetAttr(rel, "Id");
                if (string.IsNullOrWhiteSpace(id)) continue;
                var type = GetAttr(rel, "Type") ?? string.Empty;
                var rawTarget = GetAttr(rel, "Target") ?? string.Empty;

                var normalizedTarget = rawTarget;
                if (!normalizedTarget.StartsWith("word/", StringComparison.OrdinalIgnoreCase) &&
                    !normalizedTarget.StartsWith("/", StringComparison.Ordinal))
                {
                    normalizedTarget = "word/" + normalizedTarget;
                }
                else if (normalizedTarget.StartsWith("/", StringComparison.Ordinal))
                {
                    normalizedTarget = normalizedTarget.Substring(1);
                }

                map[id!] = (id!, type, normalizedTarget, rawTarget);
            }
            return map;
        }

        private static Dictionary<string, StyleInfo> ParseStylesMap(
            XDocument? stylesDoc,
            out string defaultFont,
            out double defaultFontSizePt,
            out DocxParagraphSpacing? defaultSpacing)
        {
            defaultFont = "Times New Roman";
            defaultFontSizePt = 12.0;
            defaultSpacing = null;

            var stylesMap = new Dictionary<string, StyleInfo>(StringComparer.OrdinalIgnoreCase);
            if (stylesDoc?.Root == null) return stylesMap;

            var docDefaults = FindChild(stylesDoc.Root, "docDefaults");
            if (docDefaults != null)
            {
                var rPrDefault = FindChild(docDefaults, "rPrDefault");
                var defRPr = FindChild(rPrDefault, "rPr");
                if (defRPr != null)
                {
                    var rFonts = FindChild(defRPr, "rFonts");
                    if (rFonts != null)
                    {
                        var f = GetAttr(rFonts, "ascii") ?? GetAttr(rFonts, "hAnsi") ?? GetAttr(rFonts, "cs");
                        if (!string.IsNullOrWhiteSpace(f)) defaultFont = f!.Trim();
                    }

                    var sz = FindChild(defRPr, "sz");
                    if (sz != null && int.TryParse(GetAttr(sz, "val"), out var szVal) && szVal > 0)
                    {
                        defaultFontSizePt = Math.Round(szVal / 2.0, 1);
                    }
                }

                var pPrDefault = FindChild(docDefaults, "pPrDefault");
                var defPPr = FindChild(pPrDefault, "pPr");
                var defSp = FindChild(defPPr, "spacing");
                if (defSp != null)
                {
                    defaultSpacing = new DocxParagraphSpacing
                    {
                        Before = TryParseIntAttr(defSp, "before"),
                        After = TryParseIntAttr(defSp, "after"),
                        Line = TryParseIntAttr(defSp, "line"),
                        LineRule = GetAttr(defSp, "lineRule")
                    };
                }
            }

            foreach (var styleEl in stylesDoc.Root.Elements().Where(e => e.Name.LocalName == "style"))
            {
                var styleId = GetAttr(styleEl, "styleId");
                if (string.IsNullOrWhiteSpace(styleId)) continue;

                var info = new StyleInfo { StyleId = styleId! };
                var nameEl = FindChild(styleEl, "name");
                if (nameEl != null) info.Name = GetAttr(nameEl, "val");

                var basedOnEl = FindChild(styleEl, "basedOn");
                if (basedOnEl != null) info.BasedOn = GetAttr(basedOnEl, "val");

                var pPr = FindChild(styleEl, "pPr");
                if (pPr != null)
                {
                    var outlineEl = FindChild(pPr, "outlineLvl");
                    if (outlineEl != null && int.TryParse(GetAttr(outlineEl, "val"), out var lvl) && lvl >= 0 && lvl <= 8)
                    {
                        info.OutlineLevel = lvl + 1;
                    }

                    var spEl = FindChild(pPr, "spacing");
                    if (spEl != null)
                    {
                        info.LineSpacing = TryParseIntAttr(spEl, "line");
                        info.LineRule = GetAttr(spEl, "lineRule");
                        info.SpaceBefore = TryParseIntAttr(spEl, "before");
                        info.SpaceAfter = TryParseIntAttr(spEl, "after");
                    }
                }

                var rPr = FindChild(styleEl, "rPr");
                if (rPr != null)
                {
                    var rFonts = FindChild(rPr, "rFonts");
                    if (rFonts != null) info.FontName = GetAttr(rFonts, "ascii") ?? GetAttr(rFonts, "hAnsi") ?? GetAttr(rFonts, "cs");

                    var sz = FindChild(rPr, "sz");
                    if (sz != null && int.TryParse(GetAttr(sz, "val"), out var szVal) && szVal > 0)
                    {
                        info.FontSizePt = Math.Round(szVal / 2.0, 1);
                    }
                }

                stylesMap[styleId!] = info;
            }

            return stylesMap;
        }

        private static int? ResolveHeadingLevel(string? styleId, Dictionary<string, StyleInfo> stylesMap)
        {
            if (string.IsNullOrWhiteSpace(styleId)) return null;

            var visited = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var currentId = styleId;
            for (var depth = 0; depth < 16 && !string.IsNullOrWhiteSpace(currentId); depth++)
            {
                if (!visited.Add(currentId!)) break;

                if (stylesMap.TryGetValue(currentId!, out var info))
                {
                    if (info.OutlineLevel.HasValue) return info.OutlineLevel.Value;
                    var inferredFromName = InferHeadingLevelFromName(info.Name);
                    if (inferredFromName.HasValue) return inferredFromName.Value;
                    currentId = info.BasedOn;
                }
                else
                {
                    break;
                }
            }

            return InferHeadingLevelFromName(styleId);
        }

        private static int? InferHeadingLevelFromName(string? nameOrId)
        {
            if (string.IsNullOrWhiteSpace(nameOrId)) return null;
            var s = nameOrId!.Trim();
            var m = Regex.Match(s, @"^(?:heading|tiêu\s*đề)\s*(\d)$", RegexOptions.IgnoreCase);
            if (m.Success && int.TryParse(m.Groups[1].Value, out var lvl) && lvl >= 1 && lvl <= 9)
            {
                return lvl;
            }
            if (string.Equals(s, "Title", StringComparison.OrdinalIgnoreCase)) return 1;
            if (string.Equals(s, "Subtitle", StringComparison.OrdinalIgnoreCase)) return 2;
            return null;
        }

        private static List<DocxSectionProperties> ExtractSections(
            XDocument docXDoc,
            Dictionary<string, (string Id, string Type, string Target, string RawTarget)> relMap)
        {
            var sections = new List<DocxSectionProperties>();
            if (docXDoc.Root == null)
            {
                sections.Add(new DocxSectionProperties { SectionIndex = 0 });
                return sections;
            }

            var sectElements = docXDoc.Root
                .Descendants()
                .Where(e => e.Name.LocalName == "sectPr" && !HasAncestorNamed(e, "Fallback"))
                .ToList();

            for (var idx = 0; idx < sectElements.Count; idx++)
            {
                var sEl = sectElements[idx];
                var pageSize = new DocxPageSize();
                var orientation = "portrait";

                var pgSz = FindChild(sEl, "pgSz");
                if (pgSz != null)
                {
                    var w = TryParseIntAttr(pgSz, "w") ?? 11906;
                    var h = TryParseIntAttr(pgSz, "h") ?? 16838;
                    var orient = GetAttr(pgSz, "orient");
                    orientation = !string.IsNullOrWhiteSpace(orient)
                        ? orient!.ToLowerInvariant()
                        : (w > h ? "landscape" : "portrait");
                    pageSize = new DocxPageSize
                    {
                        WidthTwips = w,
                        HeightTwips = h,
                        WidthPt = Math.Round(w / 20.0, 1),
                        HeightPt = Math.Round(h / 20.0, 1),
                        WidthMm = Math.Round(w * 25.4 / 1440.0, 1),
                        HeightMm = Math.Round(h * 25.4 / 1440.0, 1)
                    };
                }

                var margins = new DocxPageMargins();
                var headerDistance = 720;
                var footerDistance = 720;
                var pgMar = FindChild(sEl, "pgMar");
                if (pgMar != null)
                {
                    var top = TryParseIntAttr(pgMar, "top") ?? 1440;
                    var right = TryParseIntAttr(pgMar, "right") ?? 1440;
                    var bottom = TryParseIntAttr(pgMar, "bottom") ?? 1440;
                    var left = TryParseIntAttr(pgMar, "left") ?? 1440;
                    headerDistance = TryParseIntAttr(pgMar, "header") ?? 720;
                    footerDistance = TryParseIntAttr(pgMar, "footer") ?? 720;
                    margins = new DocxPageMargins
                    {
                        TopTwips = top,
                        RightTwips = right,
                        BottomTwips = bottom,
                        LeftTwips = left,
                        TopMm = Math.Round(top * 25.4 / 1440.0, 1),
                        RightMm = Math.Round(right * 25.4 / 1440.0, 1),
                        BottomMm = Math.Round(bottom * 25.4 / 1440.0, 1),
                        LeftMm = Math.Round(left * 25.4 / 1440.0, 1)
                    };
                }

                var sectionType = "nextPage";
                var typeEl = FindChild(sEl, "type");
                if (typeEl != null)
                {
                    sectionType = GetAttr(typeEl, "val") ?? "nextPage";
                }

                var headerRefs = new List<DocxHeaderFooterRef>();
                foreach (var hr in sEl.Elements().Where(e => e.Name.LocalName == "headerReference"))
                {
                    var rId = GetAttr(hr, "id");
                    string? target = null;
                    if (!string.IsNullOrEmpty(rId) && relMap.TryGetValue(rId!, out var rel))
                    {
                        target = rel.Target;
                    }
                    headerRefs.Add(new DocxHeaderFooterRef
                    {
                        Type = GetAttr(hr, "type") ?? "default",
                        RelationshipId = rId,
                        Target = target
                    });
                }

                var footerRefs = new List<DocxHeaderFooterRef>();
                foreach (var fr in sEl.Elements().Where(e => e.Name.LocalName == "footerReference"))
                {
                    var rId = GetAttr(fr, "id");
                    string? target = null;
                    if (!string.IsNullOrEmpty(rId) && relMap.TryGetValue(rId!, out var rel))
                    {
                        target = rel.Target;
                    }
                    footerRefs.Add(new DocxHeaderFooterRef
                    {
                        Type = GetAttr(fr, "type") ?? "default",
                        RelationshipId = rId,
                        Target = target
                    });
                }

                sections.Add(new DocxSectionProperties
                {
                    SectionIndex = idx,
                    PageSize = pageSize,
                    Orientation = orientation,
                    Margins = margins,
                    HeaderDistance = headerDistance,
                    FooterDistance = footerDistance,
                    SectionType = sectionType,
                    HeaderReferences = headerRefs,
                    FooterReferences = footerRefs
                });
            }

            if (sections.Count == 0)
            {
                sections.Add(new DocxSectionProperties { SectionIndex = 0 });
            }

            return sections;
        }

        private static string ExtractPlainTextFromPart(XDocument partDoc)
        {
            if (partDoc.Root == null) return string.Empty;
            var parts = new List<string>();
            foreach (var pEl in partDoc.Root.Descendants().Where(e => e.Name.LocalName == "p" && !HasAncestorNamed(e, "Fallback") && !HasAncestorNamed(e, "del")))
            {
                var sb = new StringBuilder();
                foreach (var rEl in EnumerateDirectRuns(pEl))
                {
                    AppendRunText(rEl, sb);
                }
                var text = sb.ToString().Trim();
                if (text.Length > 0) parts.Add(text);
            }
            return string.Join(" ", parts);
        }

        private static bool HasAncestorNamed(XElement element, string localName)
        {
            var cur = element.Parent;
            while (cur != null)
            {
                if (cur.Name.LocalName == localName) return true;
                cur = cur.Parent;
            }
            return false;
        }

        private static XElement? FindChild(XElement? parent, string localName)
        {
            if (parent == null) return null;
            foreach (var el in parent.Elements())
            {
                if (el.Name.LocalName == localName) return el;
            }
            return null;
        }

        private static string? GetAttr(XElement? el, string localName)
        {
            if (el == null) return null;
            foreach (var attr in el.Attributes())
            {
                if (string.Equals(attr.Name.LocalName, localName, StringComparison.OrdinalIgnoreCase))
                {
                    return attr.Value;
                }
            }
            return null;
        }

        private static int? TryParseIntAttr(XElement? el, string localName)
        {
            var raw = GetAttr(el, localName);
            if (string.IsNullOrWhiteSpace(raw)) return null;
            return int.TryParse(raw, NumberStyles.Integer, CultureInfo.InvariantCulture, out var val) ? val : (int?)null;
        }

        private static bool IsTogglePropertyEnabled(XElement? toggleEl)
        {
            if (toggleEl == null) return false;
            var val = GetAttr(toggleEl, "val");
            if (string.IsNullOrEmpty(val)) return true;
            return !string.Equals(val, "0", StringComparison.Ordinal) &&
                   !string.Equals(val, "false", StringComparison.OrdinalIgnoreCase);
        }
    }
}
