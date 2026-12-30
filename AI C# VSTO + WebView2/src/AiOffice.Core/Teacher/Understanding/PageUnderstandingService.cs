using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.Json;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;
using AiOffice.Core.Gateway;
using AiOffice.Core.Teacher.Db;
using AiOffice.Core.Teacher.Textbooks;

namespace AiOffice.Core.Teacher.Understanding
{
    /// <summary>
    /// Extracts structured page understanding (headings, blocks, exercises, concepts, math expressions, diagrams)
    /// with deterministic page_content_hash caching in TeacherDbContext.
    /// </summary>
    public sealed class PageUnderstandingService
    {
        public const string UnderstandingVersion = "v1";

        private static readonly ConcurrentDictionary<string, byte> ActiveUnderstandingLocks =
            new ConcurrentDictionary<string, byte>(StringComparer.Ordinal);

        private static readonly JsonSerializerOptions JsonOptions = new JsonSerializerOptions
        {
            PropertyNameCaseInsensitive = true
        };

        private static readonly HashSet<string> ValidExtractionMethods = new HashSet<string>(
            new[] { "native", "ocr", "vision", "hybrid" }, StringComparer.OrdinalIgnoreCase);

        private static readonly HashSet<string> ValidSectionTypes = new HashSet<string>(
            new[] { "unit_header", "lesson_title", "activity_heading", "exercise_label", "other" }, StringComparer.OrdinalIgnoreCase);

        private static readonly HashSet<string> ValidBlockTypes = new HashSet<string>(
            new[] { "paragraph", "reading_passage", "rule_box", "dialogue", "poem", "table", "instructions" }, StringComparer.OrdinalIgnoreCase);

        private static readonly HashSet<string> ValidVisualTypes = new HashSet<string>(
            new[] { "illustration", "diagram", "chart", "map", "photo", "icon", "callout" }, StringComparer.OrdinalIgnoreCase);

        private static readonly HashSet<string> ValidPedagogicalRoles = new HashSet<string>(
            new[] { "primary_source", "supporting_context", "exercise_target", "decorative" }, StringComparer.OrdinalIgnoreCase);

        private static readonly Regex ExerciseLineRegex = new Regex(
            @"^(?:(?:bài|câu)\s*(\d+)[:\.\)]?|(\d{1,2})[:\.\)]\s*|(\d{1,2})\s+(?=[A-ZÀ-Ỹ>+=]))\s*(.*)",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex HeadingLineRegex = new Regex(
            @"^(?:bài\s+\d+[:\s\.\-]|khởi động|khám phá|luyện tập|vận dụng|thực hành|hoạt động\s+\d+|ghi nhớ|quy tắc)",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex MathExpressionRegex = new Regex(
            @"(?:\d+(?:[.,]\d+)?\s*[+\-−×÷x*/:]\s*\d+(?:[.,]\d+)?(?:\s*[+\-−×÷x*/:=<>]\s*\d+(?:[.,]\d+)?)*)",
            RegexOptions.Compiled);

        private static readonly Regex CodeBlockFenceRegex = new Regex(
            @"```(?:json)?\s*([\s\S]*?)\s*```",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private readonly TeacherDbContext? _db;
        private readonly AiGatewayClient? _aiClient;

        public PageUnderstandingService(TeacherDbContext? db = null, AiGatewayClient? aiClient = null)
        {
            _db = db;
            _aiClient = aiClient;
        }

        public static string ComputePageContentHash(
            string? pageText,
            string? imagePath = null,
            byte[]? imageBytes = null,
            string? mode = null)
        {
            var normalizedText = TeacherUtils.NormalizeTextbookPageText(pageText);
            var imgDigest = "no-image";

            if (imageBytes != null && imageBytes.Length > 0)
            {
                imgDigest = TeacherStorage.ComputeSha256Hex(imageBytes);
            }
            else if (!string.IsNullOrWhiteSpace(imagePath) && File.Exists(imagePath))
            {
                try
                {
                    imgDigest = TeacherStorage.ComputeSha256Hex(File.ReadAllBytes(imagePath));
                }
                catch
                {
                    imgDigest = imagePath!;
                }
            }

            var payload = $"{UnderstandingVersion}|{mode ?? "fast"}|{normalizedText}|{imgDigest}";
            return TeacherStorage.ComputeSha256Hex(Encoding.UTF8.GetBytes(payload));
        }

        public static PageUnderstandingValidationResult ValidatePageUnderstanding(PageUnderstandingV1? candidate)
        {
            var result = new PageUnderstandingValidationResult();
            if (candidate == null)
            {
                result.Errors.Add("root: đối tượng null");
                return result;
            }

            if (!string.Equals(candidate.SchemaVersion, UnderstandingVersion, StringComparison.Ordinal))
            {
                result.Errors.Add("schemaVersion: phải là 'v1'");
            }

            if (candidate.PageNumber <= 0)
            {
                result.Errors.Add("pageNumber: Số trang PDF phải là số nguyên dương");
            }

            if (string.Equals(candidate.ExtractionMethod, "pdfjs", StringComparison.OrdinalIgnoreCase))
            {
                candidate.ExtractionMethod = "native";
            }

            if (string.IsNullOrWhiteSpace(candidate.ExtractionMethod) || !ValidExtractionMethods.Contains(candidate.ExtractionMethod))
            {
                result.Errors.Add($"extractionMethod: giá trị '{candidate.ExtractionMethod}' không hợp lệ");
            }

            for (var i = 0; i < candidate.Headings.Count; i++)
            {
                var h = candidate.Headings[i];
                if (string.IsNullOrWhiteSpace(h.Text))
                {
                    result.Errors.Add($"headings[{i}].text: Tiêu đề không được để trống");
                }
            }

            for (var i = 0; i < candidate.ContentBlocks.Count; i++)
            {
                var b = candidate.ContentBlocks[i];
                if (string.IsNullOrWhiteSpace(b.Id)) result.Errors.Add($"contentBlocks[{i}].id: không được để trống");
                if (string.IsNullOrWhiteSpace(b.Text)) result.Errors.Add($"contentBlocks[{i}].text: không được để trống");
            }

            for (var i = 0; i < candidate.Exercises.Count; i++)
            {
                var ex = candidate.Exercises[i];
                if (string.IsNullOrWhiteSpace(ex.Id)) result.Errors.Add($"exercises[{i}].id: không được để trống");
                if (string.IsNullOrWhiteSpace(ex.Label)) result.Errors.Add($"exercises[{i}].label: không được để trống");
                if (string.IsNullOrWhiteSpace(ex.Prompt)) result.Errors.Add($"exercises[{i}].prompt: không được để trống");
            }

            for (var i = 0; i < candidate.VisualElements.Count; i++)
            {
                var vis = candidate.VisualElements[i];
                if (string.IsNullOrWhiteSpace(vis.Id)) result.Errors.Add($"visualElements[{i}].id: không được để trống");
                if (string.IsNullOrWhiteSpace(vis.Description)) result.Errors.Add($"visualElements[{i}].description: không được để trống");
            }

            result.Success = result.Errors.Count == 0;
            if (result.Success) result.Data = candidate;
            return result;
        }

        public static PageUnderstandingV1 CreateFallbackPageUnderstanding(
            int pageNumber,
            string? text = null,
            int? printedPageNumber = null,
            string? textbookId = null,
            int? textbookIndexRevision = null,
            string extractionMethod = "native",
            bool hasVisualTriggers = false,
            string visualRoutingReason = "text_fallback",
            bool ocrUsed = false,
            string? provider = null,
            string? model = null,
            bool needsReview = false,
            IEnumerable<string>? warnings = null)
        {
            var trimmed = (text ?? string.Empty).Trim();
            var blocks = new List<PageContentBlock>();
            if (trimmed.Length > 0)
            {
                blocks.Add(new PageContentBlock
                {
                    Id = $"block_p{pageNumber}_1",
                    Type = "paragraph",
                    Text = trimmed
                });
            }

            return new PageUnderstandingV1
            {
                SchemaVersion = UnderstandingVersion,
                PageNumber = pageNumber > 0 ? pageNumber : 1,
                PrintedPageNumber = printedPageNumber,
                TextbookId = textbookId,
                TextbookIndexRevision = textbookIndexRevision,
                ExtractionMethod = string.Equals(extractionMethod, "pdfjs", StringComparison.OrdinalIgnoreCase) ? "native" : extractionMethod,
                HasVisualTriggers = hasVisualTriggers,
                VisualRoutingReason = visualRoutingReason,
                NativeTextAvailable = trimmed.Length > 0,
                OcrUsed = ocrUsed,
                VisionUsed = false,
                Provider = provider,
                Model = model,
                NeedsReview = needsReview,
                Warnings = warnings != null ? new List<string>(warnings) : new List<string>(),
                ContentBlocks = blocks,
                MathExpressions = ExtractMathExpressions(trimmed)
            };
        }

        public static PageUnderstandingV1 ExtractStructuredText(
            string? rawText,
            int pageNumber = 1,
            int? printedPageNumber = null,
            string? textbookId = null,
            int? textbookIndexRevision = null,
            string extractionMethod = "native",
            bool hasVisualTriggers = false,
            string visualRoutingReason = "text_extracted",
            bool ocrUsed = false,
            string? provider = null,
            string? model = null,
            bool needsReview = false,
            IEnumerable<string>? warnings = null)
        {
            var text = (rawText ?? string.Empty).Trim();
            if (text.Length == 0)
            {
                return CreateFallbackPageUnderstanding(
                    pageNumber,
                    text,
                    printedPageNumber,
                    textbookId,
                    textbookIndexRevision,
                    extractionMethod,
                    hasVisualTriggers,
                    visualRoutingReason,
                    ocrUsed,
                    provider,
                    model,
                    needsReview,
                    warnings);
            }

            var lines = text.Split(new[] { "\r\n", "\n", "\r" }, StringSplitOptions.RemoveEmptyEntries)
                .Select(l => l.Trim())
                .Where(l => l.Length > 0)
                .ToList();

            var headings = new List<PageHeading>();
            var contentBlocks = new List<PageContentBlock>();
            var exercises = new List<PageExercise>();
            var concepts = new List<string>();

            var currentBlockLines = new List<string>();
            var blockIdx = 1;
            var exIdx = 1;

            void FlushBlock()
            {
                if (currentBlockLines.Count > 0)
                {
                    contentBlocks.Add(new PageContentBlock
                    {
                        Id = $"block_p{pageNumber}_{blockIdx++}",
                        Type = "paragraph",
                        Text = string.Join(" ", currentBlockLines)
                    });
                    currentBlockLines.Clear();
                }
            }

            foreach (var line in lines)
            {
                var exMatch = ExerciseLineRegex.Match(line);
                if (exMatch.Success)
                {
                    FlushBlock();
                    var exNum = !string.IsNullOrEmpty(exMatch.Groups[1].Value) ? exMatch.Groups[1].Value
                        : (!string.IsNullOrEmpty(exMatch.Groups[2].Value) ? exMatch.Groups[2].Value : exMatch.Groups[3].Value);
                    var exPrompt = exMatch.Groups[4].Value.Trim();
                    exercises.Add(new PageExercise
                    {
                        Id = $"ex_p{pageNumber}_{exIdx++}",
                        Label = $"Bài {exNum}",
                        Prompt = string.IsNullOrWhiteSpace(exPrompt) ? line : exPrompt
                    });
                    continue;
                }

                if (HeadingLineRegex.IsMatch(line) && line.Length < 100)
                {
                    FlushBlock();
                    var isLesson = line.StartsWith("bài", StringComparison.OrdinalIgnoreCase);
                    headings.Add(new PageHeading
                    {
                        Text = line,
                        Level = isLesson ? 1 : 2,
                        SectionType = isLesson ? "lesson_title" : "activity_heading"
                    });

                    if (line.IndexOf("ghi nhớ", StringComparison.OrdinalIgnoreCase) >= 0 ||
                        line.IndexOf("quy tắc", StringComparison.OrdinalIgnoreCase) >= 0 ||
                        isLesson)
                    {
                        concepts.Add(line);
                    }
                    continue;
                }

                currentBlockLines.Add(line);
            }

            FlushBlock();

            if (contentBlocks.Count == 0 && exercises.Count == 0 && text.Length > 0)
            {
                contentBlocks.Add(new PageContentBlock
                {
                    Id = $"block_p{pageNumber}_1",
                    Type = "paragraph",
                    Text = text
                });
            }

            return new PageUnderstandingV1
            {
                SchemaVersion = UnderstandingVersion,
                PageNumber = pageNumber > 0 ? pageNumber : 1,
                PrintedPageNumber = printedPageNumber,
                TextbookId = textbookId,
                TextbookIndexRevision = textbookIndexRevision,
                ExtractionMethod = string.Equals(extractionMethod, "pdfjs", StringComparison.OrdinalIgnoreCase) ? "native" : extractionMethod,
                HasVisualTriggers = hasVisualTriggers,
                VisualRoutingReason = visualRoutingReason,
                NativeTextAvailable = true,
                OcrUsed = ocrUsed,
                VisionUsed = false,
                Provider = provider,
                Model = model,
                NeedsReview = needsReview,
                Warnings = warnings != null ? new List<string>(warnings) : new List<string>(),
                Headings = headings,
                ContentBlocks = contentBlocks,
                Exercises = exercises,
                Concepts = concepts,
                MathExpressions = ExtractMathExpressions(text)
            };
        }

        public async Task<PageUnderstandingV1> GeneratePageUnderstandingAsync(
            PageUnderstandingRequest request,
            CancellationToken cancellationToken = default)
        {
            if (request == null) throw new ArgumentNullException(nameof(request));

            var pageNumber = request.PageNumber > 0 ? request.PageNumber : 1;
            var rawText = (request.RawText ?? string.Empty).Trim();
            var mode = string.IsNullOrWhiteSpace(request.Mode) ? "fast" : request.Mode.Trim();
            var imageExists = !string.IsNullOrWhiteSpace(request.ImagePath) && File.Exists(request.ImagePath);
            var pdfExists = !string.IsNullOrWhiteSpace(request.PdfPath) && File.Exists(request.PdfPath);
            var hasBase64 = !string.IsNullOrWhiteSpace(request.PageImageBase64);
            var hasMock = request.MockAiResponder != null;
            var imageSourceAvailable = imageExists || hasBase64 || pdfExists || hasMock;

            var routing = request.Routing ?? VisualRouter.EvaluateVisualRouting(rawText, new VisualRoutingOptions
            {
                PageNumber = pageNumber,
                Mode = mode,
                HasImages = request.HasImages || request.ImageCount > 0,
                ImageCount = request.ImageCount,
                ImageAvailable = imageSourceAvailable,
                ImageSourceAvailable = imageSourceAvailable,
                HasMockAiResponse = hasMock,
                PageImageBase64 = request.PageImageBase64
            });

            if (!routing.UseVision || string.Equals(mode, "text_only", StringComparison.OrdinalIgnoreCase))
            {
                return ExtractStructuredText(
                    rawText,
                    pageNumber,
                    request.PrintedPageNumber,
                    request.TextbookId,
                    request.TextbookIndexRevision,
                    request.ExtractionMethod,
                    routing.UseVision,
                    routing.Reason,
                    request.OcrUsed);
            }

            string? resolvedBase64 = request.PageImageBase64;
            string resolvedMime = string.IsNullOrWhiteSpace(request.PageImageMime) ? "image/png" : request.PageImageMime;

            if (string.IsNullOrWhiteSpace(resolvedBase64) && imageExists)
            {
                var bytes = File.ReadAllBytes(request.ImagePath!);
                resolvedBase64 = Convert.ToBase64String(bytes);
                var ext = Path.GetExtension(request.ImagePath)?.ToLowerInvariant() ?? string.Empty;
                if (ext == ".jpg" || ext == ".jpeg") resolvedMime = "image/jpeg";
            }
            else if (string.IsNullOrWhiteSpace(resolvedBase64) && !hasMock && pdfExists)
            {
                try
                {
                    using var pdfDoc = TextbookPdfExtractor.ValidatePdf(request.PdfPath);
                    if (pageNumber <= pdfDoc.PageCount)
                    {
                        var extracted = TextbookPdfExtractor.ExtractPageText(pdfDoc, pageNumber, extractPrimaryImage: true);
                        if (extracted.PrimaryImage != null && extracted.PrimaryImage.Bytes.Length > 0)
                        {
                            resolvedBase64 = Convert.ToBase64String(extracted.PrimaryImage.Bytes);
                            resolvedMime = extracted.PrimaryImage.MimeType;
                        }
                    }
                }
                catch
                {
                    // Fallback gracefully below if embedded image cannot be extracted.
                }
            }

            if (string.IsNullOrWhiteSpace(resolvedBase64) && !hasMock)
            {
                return ExtractStructuredText(
                    rawText,
                    pageNumber,
                    request.PrintedPageNumber,
                    request.TextbookId,
                    request.TextbookIndexRevision,
                    request.ExtractionMethod,
                    routing.UseVision,
                    $"{routing.Reason}+no_image_source",
                    request.OcrUsed,
                    request.Provider,
                    request.Model,
                    needsReview: true,
                    warnings: new[] { "VISION_IMAGE_UNAVAILABLE" });
            }

            var prompt = BuildVisionPrompt(pageNumber, rawText);
            const string systemInstruction =
                "Bạn là chuyên gia phân tích bố cục SGK tiểu học Việt Nam. Luôn xuất JSON chính xác theo chuẩn PageUnderstandingV1, liên kết chính xác bài tập với hình ảnh (visualRefs), không bịa đặt nội dung không có trên trang sách.";

            string rawAiText;
            try
            {
                if (request.MockAiResponder != null)
                {
                    rawAiText = await request.MockAiResponder(prompt, rawText, cancellationToken).ConfigureAwait(false);
                }
                else
                {
                    var client = _aiClient ?? new AiGatewayClient();
                    var ownsClient = _aiClient == null;
                    try
                    {
                        var chatResp = await client.ChatAsync(new AiChatRequest
                        {
                            Provider = request.Provider,
                            ApiKey = request.ApiKey,
                            Model = request.Model,
                            RouterBaseUrl = request.RouterBaseUrl,
                            Prompt = prompt,
                            SystemInstruction = systemInstruction,
                            Temperature = 0.1,
                            ImageBase64 = resolvedBase64,
                            ImageMime = resolvedMime
                        }, cancellationToken).ConfigureAwait(false);
                        rawAiText = chatResp.Text;
                    }
                    finally
                    {
                        if (ownsClient) client.Dispose();
                    }
                }
            }
            catch (Exception ex)
            {
                return ExtractStructuredText(
                    rawText,
                    pageNumber,
                    request.PrintedPageNumber,
                    request.TextbookId,
                    request.TextbookIndexRevision,
                    request.ExtractionMethod,
                    routing.UseVision,
                    $"{routing.Reason}+vision_call_failed",
                    request.OcrUsed,
                    request.Provider,
                    request.Model,
                    needsReview: true,
                    warnings: new[] { "VISION_CALL_FAILED", $"VISION_CALL_ERROR: {ex.Message}" });
            }

            var parsed = TryParseVisionResponse(rawAiText, pageNumber, request, routing);
            if (parsed != null)
            {
                var validation = ValidatePageUnderstanding(parsed);
                if (validation.Success && validation.Data != null)
                {
                    return validation.Data;
                }
            }

            return ExtractStructuredText(
                rawText,
                pageNumber,
                request.PrintedPageNumber,
                request.TextbookId,
                request.TextbookIndexRevision,
                request.ExtractionMethod,
                routing.UseVision,
                $"{routing.Reason}+vision_fallback",
                request.OcrUsed,
                request.Provider,
                request.Model,
                needsReview: true,
                warnings: new[] { "VISION_OUTPUT_INVALID" });
        }

        public async Task<UnderstandPagesResult> UnderstandPagesAsync(
            string textbookId,
            int? startPage = null,
            int? endPage = null,
            UnderstandPagesOptions? options = null,
            CancellationToken cancellationToken = default)
        {
            if (_db == null) throw new InvalidOperationException("TeacherDbContext is required for UnderstandPagesAsync.");
            if (string.IsNullOrWhiteSpace(textbookId)) throw new ArgumentException("textbookId không được để trống.", nameof(textbookId));

            if (!ActiveUnderstandingLocks.TryAdd(textbookId, 1))
            {
                throw new UnderstandingException(
                    "TEXTBOOK_UNDERSTANDING_ALREADY_RUNNING",
                    $"Sách giáo khoa '{textbookId}' đang trong tiến trình phân tích bóc tách (understanding).");
            }

            var tb = _db.GetTextbook(textbookId);
            if (tb == null)
            {
                ActiveUnderstandingLocks.TryRemove(textbookId, out _);
                throw new UnderstandingException("TEXTBOOK_NOT_FOUND", $"Không tìm thấy sách giáo khoa '{textbookId}'.");
            }

            var opts = options ?? new UnderstandPagesOptions();
            var mode = string.IsNullOrWhiteSpace(opts.Mode) ? "fast" : opts.Mode.Trim();

            try
            {
                _db.UpdateTextbookUnderstandingStatus(textbookId, "understanding");

                var effStart = startPage.HasValue && startPage.Value > 0 ? startPage.Value : 1;
                var effEnd = endPage.HasValue && endPage.Value >= effStart
                    ? endPage.Value
                    : (tb.PageCount > 0 ? tb.PageCount : int.MaxValue);

                var allPages = _db.GetTextbookPages(textbookId);
                var targetPages = allPages
                    .Where(p => p.PageNumber >= effStart && p.PageNumber <= effEnd)
                    .OrderBy(p => p.PageNumber)
                    .ToList();

                var existingUnderstandings = _db.GetPageUnderstandings(textbookId, effStart, effEnd);
                var existingByPage = new Dictionary<int, PageUnderstandingRecord>();
                foreach (var rec in existingUnderstandings)
                {
                    existingByPage[rec.PageNumber] = rec;
                }

                var processed = 0;
                var cacheHits = 0;
                var aiCalls = 0;
                var totalToProcess = Math.Max(1, targetPages.Count);
                var resultRecords = new List<PageUnderstandingRecord>(targetPages.Count);

                foreach (var page in targetPages)
                {
                    cancellationToken.ThrowIfCancellationRequested();

                    var pageText = !string.IsNullOrWhiteSpace(page.SearchableText) ? page.SearchableText : page.TextContent;
                    var providedImg = opts.PageImageBytesProvider?.Invoke(page.PageNumber);
                    var contentHash = ComputePageContentHash(pageText, page.ImagePath, providedImg, mode);

                    if (!opts.ForceRefresh &&
                        existingByPage.TryGetValue(page.PageNumber, out var cached) &&
                        string.Equals(cached.UnderstandingVersion, UnderstandingVersion, StringComparison.Ordinal) &&
                        cached.TextbookIndexRevision == tb.IndexRevision &&
                        string.Equals(cached.PageContentHash, contentHash, StringComparison.Ordinal))
                    {
                        var cachedObj = DeserializeUnderstanding(cached.UnderstandingJson);
                        var cachedFailed = cachedObj == null || cachedObj.Warnings.Contains("VISION_CALL_FAILED");
                        if (!cachedFailed)
                        {
                            cacheHits++;
                            processed++;
                            resultRecords.Add(cached);
                            opts.ProgressCallback?.Invoke(
                                (int)Math.Round((double)processed / totalToProcess * 100.0),
                                $"Trang {page.PageNumber}: dùng cache (hash khớp).");
                            continue;
                        }
                    }

                    var pageMeta = ParsePageMetadata(page.MetadataJson);
                    var pageHasImages = (!string.IsNullOrWhiteSpace(page.ImagePath) && File.Exists(page.ImagePath)) ||
                                        (providedImg != null && providedImg.Length > 0) ||
                                        (pageMeta != null && (pageMeta.HasImages || pageMeta.ImageCount > 0));

                    var understanding = await GeneratePageUnderstandingAsync(new PageUnderstandingRequest
                    {
                        PageNumber = page.PageNumber,
                        PrintedPageNumber = page.PrintedPageNumber,
                        RawText = pageText,
                        ImagePath = page.ImagePath,
                        PdfPath = tb.PdfPath,
                        PageImageBase64 = providedImg != null && providedImg.Length > 0 ? Convert.ToBase64String(providedImg) : null,
                        Mode = mode,
                        TextbookId = textbookId,
                        TextbookIndexRevision = tb.IndexRevision,
                        ExtractionMethod = pageMeta?.ExtractionMethod == "ocr" ? "ocr" : "native",
                        OcrUsed = pageMeta?.OcrUsed ?? false,
                        HasImages = pageHasImages,
                        ImageCount = pageMeta?.ImageCount ?? 0,
                        Provider = opts.Provider,
                        ApiKey = opts.ApiKey,
                        Model = opts.Model,
                        RouterBaseUrl = opts.RouterBaseUrl,
                        MockAiResponder = opts.MockAiResponder
                    }, cancellationToken).ConfigureAwait(false);

                    if (understanding.VisionUsed || understanding.Warnings.Contains("VISION_CALL_FAILED"))
                    {
                        aiCalls++;
                    }

                    var record = new PageUnderstandingRecord
                    {
                        Id = $"tpu_{textbookId}_p{page.PageNumber}_rev{tb.IndexRevision}",
                        TextbookId = textbookId,
                        PageNumber = page.PageNumber,
                        UnderstandingVersion = UnderstandingVersion,
                        HasVisualElements = understanding.VisualElements.Count > 0 || understanding.Diagrams.Count > 0,
                        VisualRoutingReason = understanding.VisualRoutingReason,
                        UnderstandingJson = JsonSerializer.Serialize(understanding),
                        Model = understanding.Model,
                        TextbookIndexRevision = tb.IndexRevision,
                        PageContentHash = contentHash
                    };

                    _db.UpsertPageUnderstanding(record);
                    resultRecords.Add(record);
                    processed++;

                    opts.ProgressCallback?.Invoke(
                        (int)Math.Round((double)processed / totalToProcess * 100.0),
                        $"Đã hoàn tất {processed}/{totalToProcess} trang.");
                }

                var allCurrent = _db.GetPageUnderstandings(textbookId, 1, tb.PageCount > 0 ? tb.PageCount : int.MaxValue)
                    .Where(u => u.TextbookIndexRevision == tb.IndexRevision)
                    .ToList();

                var hasReviewIssues = allCurrent.Any(item =>
                {
                    var u = DeserializeUnderstanding(item.UnderstandingJson);
                    if (u == null) return true;
                    if (u.NeedsReview) return true;
                    return u.Warnings.Any(w =>
                        w == "VISION_CALL_FAILED" ||
                        w == "VISION_OUTPUT_INVALID" ||
                        w == "VISION_IMAGE_UNAVAILABLE" ||
                        w == "VISUAL_REF_NOT_FOUND");
                });

                var isComplete = tb.PageCount > 0 && allCurrent.Count >= tb.PageCount;
                var finalStatus = hasReviewIssues ? "review" : (isComplete ? "completed" : "partial");
                _db.UpdateTextbookUnderstandingStatus(textbookId, finalStatus);

                return new UnderstandPagesResult
                {
                    TextbookId = textbookId,
                    FinalStatus = finalStatus,
                    ProcessedPages = processed,
                    CacheHits = cacheHits,
                    AiCalls = aiCalls,
                    TotalPages = tb.PageCount,
                    Revision = tb.IndexRevision,
                    Records = resultRecords
                };
            }
            catch (OperationCanceledException)
            {
                try { _db.UpdateTextbookUnderstandingStatus(textbookId, "pending"); } catch { }
                throw;
            }
            catch
            {
                try { _db.UpdateTextbookUnderstandingStatus(textbookId, "error"); } catch { }
                throw;
            }
            finally
            {
                ActiveUnderstandingLocks.TryRemove(textbookId, out _);
            }
        }

        public static PageUnderstandingV1? DeserializeUnderstanding(string? json)
        {
            if (string.IsNullOrWhiteSpace(json)) return null;
            try
            {
                return JsonSerializer.Deserialize<PageUnderstandingV1>(json!, JsonOptions);
            }
            catch
            {
                return null;
            }
        }

        private static string BuildVisionPrompt(int pageNumber, string rawText)
        {
            return $@"
Hãy phân tích hình ảnh và văn bản của trang sách giáo khoa số {pageNumber} (Tiểu học GDPT 2018 Việt Nam).
Trích xuất toàn diện cấu trúc nội dung và các yếu tố thị giác thành JSON theo cấu trúc PageUnderstandingV1.

VĂN BẢN TRÍCH XUẤT THÔ CỦA TRANG:
""""""
{rawText}
""""""

YÊU CẦU TRÍCH XUẤT:
1. visualSummary: Tóm tắt ngắn gọn các yếu tố trực quan trên trang (nếu có).
2. headings: Danh sách các tiêu đề (tên bài, tên mục, hoạt động).
3. contentBlocks: Các đoạn văn bản bài học, bài đọc, ghi nhớ, quy tắc (type: ""paragraph"" | ""reading_passage"" | ""rule_box"" | ""dialogue"" | ""poem"" | ""table"" | ""instructions"").
4. exercises: Các câu hỏi, bài tập kèm nhãn (Bài 1, Bài 2...), yêu cầu bài, subQuestions, visualDependency: true/false, visualRefs.
5. concepts: Các khái niệm, quy tắc hoặc nội dung ghi nhớ chính.
6. mathExpressions: Các biểu thức, phép tính toán học xuất hiện trên trang.
7. diagrams: Mô tả ngắn các sơ đồ, tia số, hình vẽ, bảng biểu.
8. visualElements: Toàn bộ tranh minh họa, sơ đồ, biểu đồ, bản đồ trong trang kèm id, type, description, labels, pedagogicalRole.

Chỉ trả về JSON thuần túy trong khối codeblock json.";
        }

        private static PageUnderstandingV1? TryParseVisionResponse(
            string? rawAiText,
            int pageNumber,
            PageUnderstandingRequest request,
            VisualRoutingResult routing)
        {
            if (string.IsNullOrWhiteSpace(rawAiText)) return null;
            var clean = rawAiText!.Trim();
            var fenceMatch = CodeBlockFenceRegex.Match(clean);
            if (fenceMatch.Success)
            {
                clean = fenceMatch.Groups[1].Value.Trim();
            }

            try
            {
                using var doc = JsonDocument.Parse(clean);
                var root = doc.RootElement;
                if (root.ValueKind != JsonValueKind.Object) return null;

                if (root.TryGetProperty("pageUnderstanding", out var nested) && nested.ValueKind == JsonValueKind.Object)
                {
                    root = nested;
                }

                var result = new PageUnderstandingV1
                {
                    SchemaVersion = UnderstandingVersion,
                    PageNumber = pageNumber,
                    PrintedPageNumber = request.PrintedPageNumber,
                    TextbookId = request.TextbookId,
                    TextbookIndexRevision = request.TextbookIndexRevision,
                    ExtractionMethod = "vision",
                    HasVisualTriggers = true,
                    VisualRoutingReason = routing.Reason,
                    NativeTextAvailable = !string.IsNullOrWhiteSpace(request.RawText),
                    OcrUsed = request.OcrUsed,
                    VisionUsed = true,
                    Provider = request.Provider,
                    Model = request.Model,
                    VisualSummary = GetString(root, "visualSummary") ?? string.Empty,
                    NeedsReview = GetBool(root, "needsReview") ?? false,
                    Warnings = GetStringList(root, "warnings"),
                    Concepts = GetStringList(root, "concepts"),
                    MathExpressions = GetStringList(root, "mathExpressions"),
                    Diagrams = GetStringList(root, "diagrams")
                };

                if (root.TryGetProperty("headings", out var headingsEl) && headingsEl.ValueKind == JsonValueKind.Array)
                {
                    foreach (var item in headingsEl.EnumerateArray())
                    {
                        if (item.ValueKind == JsonValueKind.String)
                        {
                            var t = (item.GetString() ?? string.Empty).Trim();
                            if (t.Length > 0) result.Headings.Add(new PageHeading { Text = t, Level = 1, SectionType = "other" });
                        }
                        else if (item.ValueKind == JsonValueKind.Object)
                        {
                            var t = (GetString(item, "text") ?? GetString(item, "title") ?? string.Empty).Trim();
                            if (t.Length == 0) continue;
                            var level = Math.Max(1, Math.Min(4, GetInt(item, "level") ?? 1));
                            var rawType = GetString(item, "sectionType") ?? GetString(item, "type") ?? "other";
                            var secType = NormalizeSectionType(rawType);
                            result.Headings.Add(new PageHeading { Text = t, Level = level, SectionType = secType });
                        }
                    }
                }

                if (root.TryGetProperty("contentBlocks", out var blocksEl) && blocksEl.ValueKind == JsonValueKind.Array)
                {
                    var idx = 1;
                    foreach (var item in blocksEl.EnumerateArray())
                    {
                        if (item.ValueKind == JsonValueKind.String)
                        {
                            var t = (item.GetString() ?? string.Empty).Trim();
                            if (t.Length > 0)
                            {
                                result.ContentBlocks.Add(new PageContentBlock
                                {
                                    Id = $"block_p{pageNumber}_{idx++}",
                                    Type = "paragraph",
                                    Text = t
                                });
                            }
                        }
                        else if (item.ValueKind == JsonValueKind.Object)
                        {
                            var t = (GetString(item, "text") ?? string.Empty).Trim();
                            if (t.Length == 0) continue;
                            var id = GetString(item, "id");
                            var rawType = GetString(item, "type") ?? "paragraph";
                            result.ContentBlocks.Add(new PageContentBlock
                            {
                                Id = string.IsNullOrWhiteSpace(id) ? $"block_p{pageNumber}_{idx++}" : id!,
                                Type = ValidBlockTypes.Contains(rawType) ? rawType : "paragraph",
                                Text = t
                            });
                        }
                    }
                }

                if (root.TryGetProperty("visualElements", out var visEl) && visEl.ValueKind == JsonValueKind.Array)
                {
                    var idx = 1;
                    foreach (var item in visEl.EnumerateArray())
                    {
                        if (item.ValueKind != JsonValueKind.Object) continue;
                        var id = GetString(item, "id");
                        var rawType = GetString(item, "type") ?? "illustration";
                        var rawRole = GetString(item, "pedagogicalRole") ?? "supporting_context";
                        var caption = GetString(item, "caption");
                        var desc = (GetString(item, "description") ?? caption ?? $"Hình minh họa trang {pageNumber}").Trim();

                        VisualBoundingBox? bbox = null;
                        if (item.TryGetProperty("bbox", out var bboxEl) && bboxEl.ValueKind == JsonValueKind.Object)
                        {
                            bbox = new VisualBoundingBox
                            {
                                X = GetDouble(bboxEl, "x") ?? 0,
                                Y = GetDouble(bboxEl, "y") ?? 0,
                                Width = GetDouble(bboxEl, "width") ?? 0,
                                Height = GetDouble(bboxEl, "height") ?? 0
                            };
                        }

                        result.VisualElements.Add(new PageVisualElement
                        {
                            Id = string.IsNullOrWhiteSpace(id) ? $"vis_p{pageNumber}_{idx++}" : id!,
                            Type = ValidVisualTypes.Contains(rawType) ? rawType : "illustration",
                            Description = desc,
                            Caption = string.IsNullOrWhiteSpace(caption) ? null : caption,
                            Labels = GetStringList(item, "labels"),
                            PedagogicalRole = ValidPedagogicalRoles.Contains(rawRole) ? rawRole : "supporting_context",
                            Bbox = bbox,
                            Confidence = GetDouble(item, "confidence")
                        });
                    }
                }

                var knownVisualIds = new HashSet<string>(
                    result.VisualElements.Select(v => v.Id).Where(id => !string.IsNullOrWhiteSpace(id)),
                    StringComparer.Ordinal);
                var hasDanglingRef = false;

                if (root.TryGetProperty("exercises", out var exEl) && exEl.ValueKind == JsonValueKind.Array)
                {
                    var idx = 1;
                    foreach (var item in exEl.EnumerateArray())
                    {
                        if (item.ValueKind != JsonValueKind.Object) continue;
                        var promptText = (GetString(item, "prompt") ?? GetString(item, "instruction") ?? GetString(item, "question") ?? GetString(item, "text") ?? string.Empty).Trim();
                        if (promptText.Length == 0) continue;

                        var id = GetString(item, "id");
                        var label = (GetString(item, "label") ?? $"Bài {idx}").Trim();
                        if (Regex.IsMatch(label, @"^\d+$")) label = $"Bài {label}";

                        var vRefs = GetStringList(item, "visualRefs");
                        foreach (var vid in vRefs)
                        {
                            if (!knownVisualIds.Contains(vid))
                            {
                                hasDanglingRef = true;
                            }
                        }

                        var visDep = (GetBool(item, "visualDependency") ?? false) || vRefs.Count > 0;
                        result.Exercises.Add(new PageExercise
                        {
                            Id = string.IsNullOrWhiteSpace(id) ? $"ex_p{pageNumber}_{idx}" : id!,
                            Label = label,
                            Prompt = promptText,
                            SubQuestions = GetStringList(item, "subQuestions"),
                            VisualDependency = visDep,
                            VisualRefs = vRefs
                        });
                        idx++;
                    }
                }

                if (hasDanglingRef)
                {
                    result.NeedsReview = true;
                    if (!result.Warnings.Contains("VISUAL_REF_NOT_FOUND"))
                    {
                        result.Warnings.Add("VISUAL_REF_NOT_FOUND");
                    }
                }

                if (result.MathExpressions.Count == 0 && !string.IsNullOrWhiteSpace(request.RawText))
                {
                    result.MathExpressions = ExtractMathExpressions(request.RawText);
                }

                if (string.IsNullOrWhiteSpace(result.VisualSummary) && result.VisualElements.Count > 0)
                {
                    result.VisualSummary = string.Join("; ", result.VisualElements.Select(v => v.Description));
                }

                return result;
            }
            catch
            {
                return null;
            }
        }

        private static List<string> ExtractMathExpressions(string? text)
        {
            var list = new List<string>();
            if (string.IsNullOrWhiteSpace(text)) return list;

            var seen = new HashSet<string>(StringComparer.Ordinal);
            foreach (Match m in MathExpressionRegex.Matches(text!))
            {
                var val = Regex.Replace(m.Value.Trim(), @"\s+", " ");
                if (val.Length >= 3 && seen.Add(val))
                {
                    list.Add(val);
                }
            }
            return list;
        }

        private static string NormalizeSectionType(string rawType)
        {
            if (ValidSectionTypes.Contains(rawType)) return rawType;
            var lower = rawType.ToLowerInvariant();
            if (lower == "theme" || lower == "unit") return "unit_header";
            if (lower == "lesson") return "lesson_title";
            if (lower == "activity_section" || lower == "activity") return "activity_heading";
            return "other";
        }

        private static TextbookPageMetadata? ParsePageMetadata(string? json)
        {
            if (string.IsNullOrWhiteSpace(json)) return null;
            try
            {
                return JsonSerializer.Deserialize<TextbookPageMetadata>(json!, JsonOptions);
            }
            catch
            {
                return null;
            }
        }

        private static string? GetString(JsonElement obj, string prop)
        {
            if (!obj.TryGetProperty(prop, out var el)) return null;
            if (el.ValueKind == JsonValueKind.String) return el.GetString();
            if (el.ValueKind == JsonValueKind.Number) return el.GetRawText();
            return null;
        }

        private static bool? GetBool(JsonElement obj, string prop)
        {
            if (!obj.TryGetProperty(prop, out var el)) return null;
            if (el.ValueKind == JsonValueKind.True) return true;
            if (el.ValueKind == JsonValueKind.False) return false;
            return null;
        }

        private static int? GetInt(JsonElement obj, string prop)
        {
            if (!obj.TryGetProperty(prop, out var el)) return null;
            if (el.ValueKind == JsonValueKind.Number && el.TryGetInt32(out var val)) return val;
            if (el.ValueKind == JsonValueKind.String && int.TryParse(el.GetString(), out var parsed)) return parsed;
            return null;
        }

        private static double? GetDouble(JsonElement obj, string prop)
        {
            if (!obj.TryGetProperty(prop, out var el)) return null;
            if (el.ValueKind == JsonValueKind.Number && el.TryGetDouble(out var val)) return val;
            return null;
        }

        private static List<string> GetStringList(JsonElement obj, string prop)
        {
            var list = new List<string>();
            if (!obj.TryGetProperty(prop, out var el) || el.ValueKind != JsonValueKind.Array) return list;
            foreach (var item in el.EnumerateArray())
            {
                if (item.ValueKind == JsonValueKind.String)
                {
                    var s = item.GetString();
                    if (!string.IsNullOrWhiteSpace(s)) list.Add(s!.Trim());
                }
                else if (item.ValueKind == JsonValueKind.Object)
                {
                    var s = GetString(item, "sourceText") ?? GetString(item, "text") ?? item.GetRawText();
                    if (!string.IsNullOrWhiteSpace(s)) list.Add(s!.Trim());
                }
            }
            return list;
        }
    }
}
