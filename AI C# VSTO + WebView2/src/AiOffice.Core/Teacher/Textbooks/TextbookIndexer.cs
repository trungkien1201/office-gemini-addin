using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.IO;
using System.Text.Json;
using System.Threading;
using System.Threading.Tasks;
using AiOffice.Core.Teacher.Db;

namespace AiOffice.Core.Teacher.Textbooks
{
    /// <summary>
    /// Staged, transactional textbook indexing pipeline with OCR fallback, image swap, and FTS5 QA.
    /// Preserves prior indexed pages and FTS5 records if re-indexing fails or is cancelled.
    /// </summary>
    public sealed class TextbookIndexer
    {
        public const string IndexerVersion = "1.0.0";
        public const double MinOcrConfidenceForAutoAccept = 0.70;

        private static readonly ConcurrentDictionary<string, byte> ActiveIndexingLocks =
            new ConcurrentDictionary<string, byte>(StringComparer.Ordinal);

        private readonly TeacherDbContext _db;
        private readonly TeacherStorage _storage;
        private readonly TextbookOcrService _ocrService;

        public TextbookIndexer(
            TeacherDbContext db,
            TeacherStorage? storage = null,
            TextbookOcrService? ocrService = null)
        {
            _db = db ?? throw new ArgumentNullException(nameof(db));
            _storage = storage ?? db.Storage;
            _ocrService = ocrService ?? new TextbookOcrService();
        }

        public bool IsIndexing(string textbookId)
        {
            if (string.IsNullOrWhiteSpace(textbookId)) return false;
            return ActiveIndexingLocks.ContainsKey(textbookId);
        }

        public async Task<TextbookIndexResult> IndexTextbookAsync(
            string textbookId,
            TextbookIndexOptions? options = null,
            CancellationToken cancellationToken = default)
        {
            if (string.IsNullOrWhiteSpace(textbookId))
            {
                throw new ArgumentException("textbookId không được để trống.", nameof(textbookId));
            }

            if (!ActiveIndexingLocks.TryAdd(textbookId, 1))
            {
                throw new TextbookException(
                    "TEXTBOOK_ALREADY_INDEXING",
                    $"Sách giáo khoa '{textbookId}' đang trong quá trình index.");
            }

            var tb = _db.GetTextbook(textbookId);
            if (tb == null)
            {
                ActiveIndexingLocks.TryRemove(textbookId, out _);
                throw new TextbookException("TEXTBOOK_NOT_FOUND", $"Không tìm thấy sách giáo khoa với mã '{textbookId}'.");
            }

            var wasPreviouslyIndexed = string.Equals(tb.IndexStatus, "indexed", StringComparison.OrdinalIgnoreCase);
            var currentStatus = string.IsNullOrWhiteSpace(tb.IndexStatus) ? "uploaded" : tb.IndexStatus;

            try
            {
                TextbookIndexStatus.AssertTransition(currentStatus, "indexing");
            }
            catch
            {
                ActiveIndexingLocks.TryRemove(textbookId, out _);
                throw;
            }

            var startedAt = DateTime.UtcNow.ToString("O");
            var progress = options?.ProgressCallback;
            var jobToken = $"idx_{DateTime.UtcNow.Ticks}_{Guid.NewGuid().ToString("N").Substring(0, 6)}";
            var stagingBaseDir = Path.Combine(_storage.Paths.Temp, "textbook-index", textbookId);
            var stagingImgDir = Path.Combine(stagingBaseDir, jobToken);
            var backupDir = Path.Combine(stagingBaseDir, $"backup_{jobToken}");
            var finalPagesDir = _storage.GetTextbookPagesDir(textbookId, ensureExists: false);
            var swapPerformed = false;
            var swapCommitted = false;

            try
            {
                progress?.Invoke(5, "Đang mở và xác thực tệp PDF SGK...");
                _db.UpdateTextbookIndexStatus(textbookId, "indexing", error: null, indexerVersion: IndexerVersion);

                using var pdfDoc = TextbookPdfExtractor.ValidatePdf(tb.PdfPath);
                var pageCount = pdfDoc.PageCount;
                progress?.Invoke(10, $"Đã xác thực PDF ({pageCount} trang). Đang trích xuất nội dung...");

                var stagedPages = new List<TextbookPageRecord>(pageCount);
                var allWarnings = new List<TextbookIndexWarning>();
                var textPagesCount = 0;
                var ocrPagesCount = 0;
                var emptyPagesCount = 0;
                var imagePagesCount = 0;

                var ocrOptions = BuildEffectiveOcrOptions(options);
                var qaOptions = new TextbookQaOptions
                {
                    MinCharsPerUsablePage = options?.MinCharsPerUsablePage ?? TextbookIndexQa.DefaultMinCharsPerUsablePage,
                    MaxEmptyPageRatioForWarning = options?.MaxEmptyPageRatioForWarning ?? TextbookIndexQa.DefaultMaxEmptyPageRatioForWarning
                };

                for (var pageNum = 1; pageNum <= pageCount; pageNum++)
                {
                    if (cancellationToken.IsCancellationRequested)
                    {
                        throw new TextbookException("INDEX_CANCELLED", "Tác vụ index đã bị người dùng hủy.");
                    }

                    var pageWarnings = new List<string>();
                    PdfPageExtractionResult pageTextRes;
                    try
                    {
                        pageTextRes = TextbookPdfExtractor.ExtractPageText(pdfDoc, pageNum);
                    }
                    catch
                    {
                        pageWarnings.Add("PDF_TEXT_EXTRACTION_FAILED");
                        pageTextRes = new PdfPageExtractionResult { PageNumber = pageNum };
                    }

                    var nativeText = pageTextRes.NormalizedText ?? string.Empty;
                    var finalSearchableText = nativeText;
                    var extractionMethod = nativeText.Length > 0 ? "pdf-text" : "none";
                    var ocrUsed = false;
                    double? ocrConfidence = null;
                    var ocrNeedsReview = false;
                    var imageRendered = false;
                    var pageImagePath = string.Empty;

                    // Resolve available image bytes from caller provider, existing storage file, or embedded PDF image.
                    var existingStorageImgPath = _storage.GetTextbookPageImagePath(textbookId, pageNum);
                    var providedBytes = options?.PageImageBytesProvider?.Invoke(pageNum);
                    byte[]? imageBytesForPage = providedBytes;
                    var imageMime = "image/png";
                    if ((imageBytesForPage == null || imageBytesForPage.Length == 0) && pageTextRes.PrimaryImage != null)
                    {
                        imageBytesForPage = pageTextRes.PrimaryImage.Bytes;
                        imageMime = pageTextRes.PrimaryImage.MimeType;
                    }

                    var hasDiskImage = File.Exists(existingStorageImgPath);
                    if (options?.RenderImages == true && ((imageBytesForPage != null && imageBytesForPage.Length > 0) || hasDiskImage))
                    {
                        Directory.CreateDirectory(stagingImgDir);
                        var stagedTarget = Path.Combine(stagingImgDir, $"page_{pageNum}.png");
                        if (imageBytesForPage != null && imageBytesForPage.Length > 0)
                        {
                            File.WriteAllBytes(stagedTarget, imageBytesForPage);
                        }
                        else
                        {
                            File.Copy(existingStorageImgPath, stagedTarget, overwrite: true);
                        }
                        pageImagePath = existingStorageImgPath;
                        imageRendered = true;
                        imagePagesCount++;
                    }

                    var needsOcr = TextbookOcrService.ShouldUseOcr(pageTextRes, ocrOptions.MinUsableChars);
                    if (needsOcr)
                    {
                        if (_ocrService.HasOcrProvider(ocrOptions))
                        {
                            var ocrInput = new OcrInput
                            {
                                PageNumber = pageNum,
                                ImageBytes = imageBytesForPage,
                                ImageMimeType = imageMime,
                                ImagePath = imageRendered
                                    ? Path.Combine(stagingImgDir, $"page_{pageNum}.png")
                                    : (hasDiskImage ? existingStorageImgPath : null)
                            };

                            var ocrRes = await _ocrService.OcrPageAsync(ocrInput, ocrOptions, cancellationToken).ConfigureAwait(false);
                            if (!string.IsNullOrWhiteSpace(ocrRes.Text))
                            {
                                finalSearchableText = TeacherUtils.NormalizeTextbookPageText(ocrRes.Text);
                                extractionMethod = "ocr";
                                ocrUsed = true;
                                ocrPagesCount++;

                                ocrConfidence = ocrRes.Confidence;
                                ocrNeedsReview = ocrRes.NeedsReview;
                                if (ocrConfidence.HasValue && ocrConfidence.Value < MinOcrConfidenceForAutoAccept)
                                {
                                    ocrNeedsReview = true;
                                    pageWarnings.Add("LOW_OCR_CONFIDENCE");
                                }
                            }
                            else
                            {
                                extractionMethod = nativeText.Length > 0 ? "pdf-text" : "none";
                                if (ocrRes.Warnings != null)
                                {
                                    pageWarnings.AddRange(ocrRes.Warnings);
                                }
                            }
                        }
                        else
                        {
                            pageWarnings.Add("OCR_UNAVAILABLE");
                            extractionMethod = nativeText.Length > 0 ? "pdf-text" : "none";
                        }
                    }

                    if (finalSearchableText.Length > 0)
                    {
                        textPagesCount++;
                    }
                    else
                    {
                        emptyPagesCount++;
                        pageWarnings.Add("EMPTY_PAGE");
                    }

                    foreach (var w in pageWarnings)
                    {
                        allWarnings.Add(new TextbookIndexWarning { PageNumber = pageNum, Warning = w });
                    }

                    var metadata = new TextbookPageMetadata
                    {
                        ExtractionMethod = extractionMethod,
                        NativeTextLength = nativeText.Length,
                        SearchableTextLength = finalSearchableText.Length,
                        OcrUsed = ocrUsed,
                        OcrConfidence = ocrConfidence,
                        OcrNeedsReview = ocrNeedsReview,
                        ImageRendered = imageRendered,
                        HasImages = pageTextRes.HasImages,
                        ImageCount = pageTextRes.ImageCount,
                        NeedsReview = ocrNeedsReview ||
                                      (needsOcr && extractionMethod != "ocr") ||
                                      pageWarnings.Contains("PDF_TEXT_EXTRACTION_FAILED"),
                        Warnings = pageWarnings
                    };

                    stagedPages.Add(new TextbookPageRecord
                    {
                        TextbookId = textbookId,
                        PageNumber = pageNum,
                        PrintedPageNumber = null,
                        TextContent = nativeText,
                        SearchableText = finalSearchableText,
                        ImagePath = pageImagePath,
                        MetadataJson = JsonSerializer.Serialize(metadata)
                    });

                    if (pageNum % 5 == 0 || pageNum == pageCount)
                    {
                        var pct = (int)Math.Round(15.0 + ((double)pageNum / pageCount) * 70.0);
                        progress?.Invoke(pct, $"Đang xử lý trang {pageNum}/{pageCount}...");
                    }
                }

                progress?.Invoke(88, "Đang kiểm tra chất lượng sơ bộ (Preliminary QA)...");
                var prelimQa = TextbookIndexQa.ValidateStagedPages(stagedPages, pageCount, qaOptions);
                if (!prelimQa.IsValid)
                {
                    var first = prelimQa.FatalErrors[0];
                    throw new TextbookException(
                        string.IsNullOrWhiteSpace(first.Code) ? "INDEX_QA_FAILED" : first.Code,
                        $"QA sơ bộ thất bại: {first.Message}",
                        fatalErrors: prelimQa.FatalErrors);
                }

                progress?.Invoke(92, "Đang hoán đổi thư mục ảnh và ghi CSDL...");

                int newRevision;
                try
                {
                    if (Directory.Exists(finalPagesDir))
                    {
                        Directory.CreateDirectory(stagingBaseDir);
                        SafeMoveDir(finalPagesDir, backupDir);
                        swapPerformed = true;
                    }

                    if (options?.RenderImages == true && Directory.Exists(stagingImgDir))
                    {
                        var finalParent = Path.GetDirectoryName(finalPagesDir);
                        if (!string.IsNullOrWhiteSpace(finalParent))
                        {
                            Directory.CreateDirectory(finalParent!);
                        }
                        SafeMoveDir(stagingImgDir, finalPagesDir);
                        swapPerformed = true;
                    }

                    progress?.Invoke(95, "Đang ghi nhận dữ liệu vào CSDL và kiểm tra toàn vẹn...");

                    newRevision = _db.ReplaceTextbookPagesAtomic(
                        textbookId,
                        stagedPages,
                        inserted =>
                        {
                            var finalQa = options?.CustomFinalQaValidator != null
                                ? options.CustomFinalQaValidator(inserted, pageCount)
                                : TextbookIndexQa.Validate(textbookId, pageCount, _db, qaOptions);

                            if (!finalQa.IsValid)
                            {
                                var firstFatal = finalQa.FatalErrors.Count > 0
                                    ? finalQa.FatalErrors[0]
                                    : new TextbookQaIssue { Code = "INDEX_QA_FAILED", Message = "Final QA thất bại." };
                                throw new TextbookException(
                                    string.IsNullOrWhiteSpace(firstFatal.Code) ? "INDEX_QA_FAILED" : firstFatal.Code,
                                    $"Final QA thất bại: {firstFatal.Message}",
                                    fatalErrors: finalQa.FatalErrors);
                            }

                            return true;
                        },
                        IndexerVersion);

                    swapCommitted = true;
                    TryDeleteDir(backupDir);
                    TryDeleteDir(stagingImgDir);
                }
                catch
                {
                    if (swapPerformed && !swapCommitted)
                    {
                        TryDeleteDir(finalPagesDir);
                        if (Directory.Exists(backupDir))
                        {
                            try { SafeMoveDir(backupDir, finalPagesDir); } catch { }
                        }
                        swapPerformed = false;
                    }
                    throw;
                }

                var completedAt = DateTime.UtcNow.ToString("O");
                progress?.Invoke(100, $"Hoàn thành index {pageCount} trang SGK.");

                return new TextbookIndexResult
                {
                    TextbookId = textbookId,
                    Status = "indexed",
                    PageCount = pageCount,
                    TextPages = textPagesCount,
                    OcrPages = ocrPagesCount,
                    EmptyPages = emptyPagesCount,
                    ImagePages = imagePagesCount,
                    IndexRevision = newRevision,
                    Warnings = allWarnings,
                    StartedAt = startedAt,
                    CompletedAt = completedAt,
                    IndexerVersion = IndexerVersion
                };
            }
            catch (Exception ex)
            {
                if (swapPerformed && !swapCommitted)
                {
                    try
                    {
                        TryDeleteDir(finalPagesDir);
                        if (Directory.Exists(backupDir))
                        {
                            SafeMoveDir(backupDir, finalPagesDir);
                        }
                    }
                    catch { }
                }

                var tex = ex as TextbookException;
                var code = tex?.Code;
                var isCancelled = string.Equals(code, "INDEX_CANCELLED", StringComparison.Ordinal);
                var errorDetail = !string.IsNullOrWhiteSpace(code) ? $"[{code}] {ex.Message}" : ex.Message;

                try
                {
                    if (wasPreviouslyIndexed)
                    {
                        var msg = isCancelled ? "INDEX_CANCELLED" : $"REINDEX_FAILED: {errorDetail}";
                        _db.UpdateTextbookIndexStatus(textbookId, "indexed", error: msg);
                    }
                    else
                    {
                        _db.UpdateTextbookIndexStatus(
                            textbookId,
                            isCancelled ? "uploaded" : "error",
                            error: isCancelled ? "INDEX_CANCELLED" : errorDetail);
                    }
                }
                catch { }

                throw;
            }
            finally
            {
                ActiveIndexingLocks.TryRemove(textbookId, out _);
                TryDeleteDir(stagingImgDir);
                if (Directory.Exists(backupDir))
                {
                    if (!Directory.Exists(finalPagesDir))
                    {
                        try { SafeMoveDir(backupDir, finalPagesDir); } catch { }
                    }
                    else
                    {
                        TryDeleteDir(backupDir);
                    }
                }
                try
                {
                    if (Directory.Exists(stagingBaseDir) &&
                        Directory.GetFileSystemEntries(stagingBaseDir).Length == 0)
                    {
                        Directory.Delete(stagingBaseDir, false);
                    }
                }
                catch { }
            }
        }

        private static OcrOptions BuildEffectiveOcrOptions(TextbookIndexOptions? options)
        {
            var src = options?.OcrOptions;
            return new OcrOptions
            {
                MinUsableChars = options?.MinUsableChars ?? src?.MinUsableChars ?? 25,
                OcrProvider = options?.OcrProvider ?? src?.OcrProvider,
                Provider = src?.Provider ?? "9router",
                ApiKey = src?.ApiKey,
                Model = src?.Model,
                RouterBaseUrl = src?.RouterBaseUrl,
                Temperature = src?.Temperature ?? 0.0,
                MockAiResponder = src?.MockAiResponder
            };
        }

        private static void SafeMoveDir(string src, string dest)
        {
            if (!Directory.Exists(src)) return;
            var parent = Path.GetDirectoryName(dest);
            if (!string.IsNullOrWhiteSpace(parent)) Directory.CreateDirectory(parent!);
            Directory.Move(src, dest);
        }

        private static void TryDeleteDir(string dir)
        {
            try
            {
                if (Directory.Exists(dir))
                {
                    Directory.Delete(dir, recursive: true);
                }
            }
            catch { }
        }
    }
}
