using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Text.Json;
using AiOffice.Core.Teacher.Db;
using AiOffice.Core.Teacher.Understanding;

namespace AiOffice.Core.Teacher.Evidence
{
    /// <summary>
    /// Assembles validated LessonEvidencePack artifacts from catalog lessons, textbook page ranges,
    /// page understandings (refusing stale revisions), FTS5 search hits, and manual/missing modes.
    /// </summary>
    public static class LessonEvidencePackBuilder
    {
        public static LessonEvidencePack Build(TeacherDbContext db, EvidencePackBuildRequest? request)
        {
            if (db == null) throw new ArgumentNullException(nameof(db));
            var req = request ?? new EvidencePackBuildRequest();

            if (req.Mode == EvidenceSourceMode.ManualOnly)
            {
                return BuildManualOnlyPack(req);
            }

            if (req.Mode == EvidenceSourceMode.MissingSource)
            {
                return BuildMissingSourcePack(req, req.MissingSourceReason ?? "MISSING_SOURCE");
            }

            var textbookId = !string.IsNullOrWhiteSpace(req.TextbookId)
                ? req.TextbookId
                : (!string.IsNullOrWhiteSpace(req.Textbook?.Id) ? req.Textbook!.Id : req.CatalogLesson?.TextbookId);

            if (string.IsNullOrWhiteSpace(textbookId))
            {
                if (req.AllowMissingSource) return BuildMissingSourcePack(req, "EVIDENCE_TEXTBOOK_ID_MISSING");
                throw new EvidenceException("EVIDENCE_TEXTBOOK_ID_MISSING", "textbookId là bắt buộc để xây dựng LessonEvidencePack.");
            }

            var catalogLessonId = !string.IsNullOrWhiteSpace(req.CatalogLessonId)
                ? req.CatalogLessonId
                : req.CatalogLesson?.Id;

            if (string.IsNullOrWhiteSpace(catalogLessonId))
            {
                if (req.AllowMissingSource) return BuildMissingSourcePack(req, "EVIDENCE_CATALOG_LESSON_ID_MISSING");
                throw new EvidenceException("EVIDENCE_CATALOG_LESSON_ID_MISSING", "catalogLessonId là bắt buộc để xây dựng LessonEvidencePack.");
            }

            var tb = req.Textbook ?? db.GetTextbook(textbookId!);
            if (tb == null && req.AllowMissingSource)
            {
                return BuildMissingSourcePack(req, "TEXTBOOK_NOT_FOUND");
            }

            var subject = !string.IsNullOrWhiteSpace(req.CanonicalSubject)
                ? req.CanonicalSubject
                : (!string.IsNullOrWhiteSpace(req.Subject) ? req.Subject : tb?.Subject);

            if (string.IsNullOrWhiteSpace(subject))
            {
                throw new EvidenceException("EVIDENCE_SUBJECT_MISSING", "Môn học (subject) là bắt buộc để xây dựng LessonEvidencePack.");
            }

            var title = !string.IsNullOrWhiteSpace(req.Title) ? req.Title : req.CatalogLesson?.Title;
            if (string.IsNullOrWhiteSpace(title))
            {
                throw new EvidenceException("EVIDENCE_TITLE_MISSING", "Tên bài học (title) là bắt buộc để xây dựng LessonEvidencePack.");
            }

            var rawGrade = req.Grade ?? tb?.Grade;
            if (!rawGrade.HasValue || rawGrade.Value < 1 || rawGrade.Value > 12)
            {
                throw new EvidenceException(
                    "EVIDENCE_GRADE_MISSING",
                    $"Khối lớp không hợp lệ hoặc bị thiếu ({rawGrade}). Không thể tự ý gán lớp 1 cho bài học.");
            }

            var grade = rawGrade.Value;
            var volume = req.Volume ?? tb?.Volume;
            var bookSeriesId = !string.IsNullOrWhiteSpace(req.BookSeriesId) ? req.BookSeriesId! : (tb?.BookSeriesId ?? string.Empty);
            var lessonPart = !string.IsNullOrWhiteSpace(req.LessonPart) ? req.LessonPart : req.CatalogLesson?.PeriodLabel;

            var startPage = req.StartPage ?? req.CatalogLesson?.StartPage ?? 1;
            var endPage = req.EndPage ?? req.CatalogLesson?.EndPage ?? startPage;

            if (startPage < 1 || endPage < startPage)
            {
                throw new ArgumentException($"Khoảng trang không hợp lệ: startPage={startPage}, endPage={endPage}");
            }

            var currentRevision = tb?.IndexRevision ?? 0;
            var storedUnderstandings = db.GetPageUnderstandings(textbookId!, startPage, endPage);

            var understandingByPage = new Dictionary<int, PageUnderstandingV1>();
            var packWarnings = new List<string>();
            var stalePages = new HashSet<int>();

            foreach (var row in storedUnderstandings)
            {
                var pNum = row.PageNumber;
                if (currentRevision > 0 && row.TextbookIndexRevision != currentRevision)
                {
                    stalePages.Add(pNum);
                    AddUniqueWarning(packWarnings, $"UNDERSTANDING_STALE_PAGE_{pNum}");
                    continue;
                }

                var parsed = PageUnderstandingService.DeserializeUnderstanding(row.UnderstandingJson);
                if (parsed != null)
                {
                    understandingByPage[pNum] = parsed;
                }
            }

            var rawPages = db.GetTextbookPages(textbookId!)
                .Where(p => p.PageNumber >= startPage && p.PageNumber <= endPage)
                .OrderBy(p => p.PageNumber)
                .ToList();

            if (rawPages.Count == 0 && req.AllowMissingSource)
            {
                return BuildMissingSourcePack(req, "LESSON_SOURCE_EMPTY");
            }

            var rawPageByNumber = new Dictionary<int, TextbookPageRecord>();
            foreach (var p in rawPages)
            {
                rawPageByNumber[p.PageNumber] = p;
            }

            var pages = new List<EvidencePageItem>();
            var verifiedExercises = new List<VerifiedExercise>();
            var verifiedReadings = new List<VerifiedReading>();
            var verifiedVisuals = new List<VerifiedVisual>();

            for (var pNum = startPage; pNum <= endPage; pNum++)
            {
                understandingByPage.TryGetValue(pNum, out var understanding);
                rawPageByNumber.TryGetValue(pNum, out var rawP);
                var printedPage = rawP?.PrintedPageNumber;
                var pageText = rawP != null
                    ? (!string.IsNullOrWhiteSpace(rawP.SearchableText) ? rawP.SearchableText : rawP.TextContent)
                    : string.Empty;

                var pageWarnings = new List<string>();

                if (understanding == null || understanding.ContentBlocks == null)
                {
                    if (req.RequireUnderstandingReady && !req.AllowLegacyTextGrounding)
                    {
                        if (stalePages.Contains(pNum) || packWarnings.Contains($"UNDERSTANDING_STALE_PAGE_{pNum}"))
                        {
                            throw new EvidenceException(
                                "UNDERSTANDING_STALE",
                                $"Trang {pNum} có dữ liệu hiểu SGK từ phiên bản cũ (stale rev). Cần phân tích lại SGK.");
                        }

                        throw new EvidenceException(
                            "EVIDENCE_UNDERSTANDING_MISSING",
                            $"Thiếu dữ liệu bóc tách hiểu SGK cho trang {pNum} ở phiên bản {currentRevision}. Không thể tạo gói ngữ liệu.");
                    }

                    understanding = !string.IsNullOrWhiteSpace(pageText)
                        ? PageUnderstandingService.ExtractStructuredText(
                            pageText,
                            pNum,
                            printedPage,
                            textbookId,
                            currentRevision)
                        : PageUnderstandingService.CreateFallbackPageUnderstanding(
                            pNum,
                            string.Empty,
                            printedPage,
                            textbookId,
                            currentRevision);
                }

                if (understanding.Warnings != null)
                {
                    foreach (var w in understanding.Warnings)
                    {
                        AddUniqueWarning(pageWarnings, w);
                        AddUniqueWarning(packWarnings, w);
                    }
                }

                var headingsList = understanding.Headings
                    .Select(h => h.Text)
                    .Where(t => !string.IsNullOrWhiteSpace(t))
                    .ToList();

                var combinedBlocks = string.Join(" ", understanding.ContentBlocks.Select(b => b.Text));
                var snippet = combinedBlocks.Length > 300 ? combinedBlocks.Substring(0, 300) : combinedBlocks;

                pages.Add(new EvidencePageItem
                {
                    PageNumber = pNum,
                    PrintedPageNumber = printedPage,
                    UnderstandingVersion = string.IsNullOrWhiteSpace(understanding.SchemaVersion) ? "v1" : understanding.SchemaVersion,
                    Headings = headingsList,
                    TextSummary = snippet,
                    Warnings = pageWarnings
                });

                foreach (var ex in understanding.Exercises)
                {
                    verifiedExercises.Add(new VerifiedExercise
                    {
                        Id = !string.IsNullOrWhiteSpace(ex.Id) ? ex.Id : $"ex_p{pNum}_{verifiedExercises.Count + 1}",
                        PageNumber = pNum,
                        Label = !string.IsNullOrWhiteSpace(ex.Label) ? ex.Label : "Bài tập",
                        Prompt = ex.Prompt ?? string.Empty,
                        SubQuestions = ex.SubQuestions ?? new List<string>(),
                        HasVisual = ex.VisualDependency,
                        VisualRefs = ex.VisualRefs ?? new List<string>()
                    });
                }

                foreach (var blk in understanding.ContentBlocks)
                {
                    if (string.IsNullOrWhiteSpace(blk.Text)) continue;
                    verifiedReadings.Add(new VerifiedReading
                    {
                        Id = !string.IsNullOrWhiteSpace(blk.Id) ? blk.Id : $"read_p{pNum}_{verifiedReadings.Count + 1}",
                        PageNumber = pNum,
                        Type = !string.IsNullOrWhiteSpace(blk.Type) ? blk.Type : "paragraph",
                        Text = blk.Text
                    });
                }

                var trimmedRaw = (pageText ?? string.Empty).Trim();
                if (trimmedRaw.Length > 0)
                {
                    var alreadyCovered = verifiedReadings.Any(r =>
                        r.PageNumber == pNum &&
                        r.Text.IndexOf(trimmedRaw, StringComparison.Ordinal) >= 0);

                    if (!alreadyCovered)
                    {
                        verifiedReadings.Add(new VerifiedReading
                        {
                            Id = $"ocr_p{pNum}",
                            PageNumber = pNum,
                            Type = "paragraph",
                            Text = trimmedRaw
                        });
                    }
                }

                foreach (var vis in understanding.VisualElements)
                {
                    if (string.IsNullOrWhiteSpace(vis.Description)) continue;
                    verifiedVisuals.Add(new VerifiedVisual
                    {
                        Id = !string.IsNullOrWhiteSpace(vis.Id) ? vis.Id : $"vis_p{pNum}_{verifiedVisuals.Count + 1}",
                        PageNumber = pNum,
                        Type = !string.IsNullOrWhiteSpace(vis.Type) ? vis.Type : "illustration",
                        Description = vis.Description,
                        PedagogicalRole = !string.IsNullOrWhiteSpace(vis.PedagogicalRole) ? vis.PedagogicalRole : "supporting_context",
                        Labels = vis.Labels ?? new List<string>(),
                        Bbox = vis.Bbox,
                        Confidence = vis.Confidence
                    });
                }
            }

            var ftsHits = new List<EvidenceFtsHit>();
            if (req.IncludeFtsHits)
            {
                var query = !string.IsNullOrWhiteSpace(req.FtsQuery) ? req.FtsQuery! : title!;
                var hits = db.SearchTextbookPagesFts(textbookId!, query, req.FtsLimit > 0 ? req.FtsLimit : 10);
                foreach (var h in hits)
                {
                    ftsHits.Add(new EvidenceFtsHit
                    {
                        PageId = h.PageId,
                        PageNumber = h.PageNumber,
                        SafeSnippet = h.SafeSnippet,
                        InLessonRange = h.PageNumber >= startPage && h.PageNumber <= endPage
                    });
                }
            }

            var visualIds = new HashSet<string>(verifiedVisuals.Select(v => v.Id), StringComparer.Ordinal);
            var hasIncompleteVisualExercise = verifiedExercises.Any(ex =>
                ex.HasVisual &&
                (ex.VisualRefs.Count == 0 || ex.VisualRefs.Any(refId => !visualIds.Contains(refId))));

            var hasVisionFailureWarning = packWarnings.Any(w =>
                w == "VISION_IMAGE_UNAVAILABLE" ||
                w == "VISION_CALL_FAILED" ||
                w == "VISION_OUTPUT_INVALID" ||
                w == "VISUAL_REF_NOT_FOUND");

            if (hasIncompleteVisualExercise || hasVisionFailureWarning)
            {
                AddUniqueWarning(packWarnings, "EVIDENCE_VISUAL_INCOMPLETE");
            }

            var pack = new LessonEvidencePack
            {
                SchemaVersion = "evidence-v1",
                EvidenceMode = EvidenceSourceMode.GroundedPages,
                LessonIdentity = new EvidenceLessonIdentity
                {
                    TextbookId = textbookId!,
                    CatalogLessonId = catalogLessonId!,
                    Subject = subject!,
                    Grade = grade,
                    Volume = volume,
                    BookSeriesId = bookSeriesId,
                    Title = title!,
                    LessonPart = lessonPart
                },
                PageRange = new EvidencePageRange
                {
                    StartPage = startPage,
                    EndPage = endPage
                },
                Pages = pages,
                VerifiedExercises = verifiedExercises,
                VerifiedReadings = verifiedReadings,
                VerifiedVisuals = verifiedVisuals,
                FtsHits = ftsHits,
                Warnings = packWarnings
            };

            pack.CorpusHash = ComputeCorpusHash(pack);

            var validation = ValidateLessonEvidencePack(pack);
            if (!validation.Success)
            {
                throw new EvidenceException("EVIDENCE_PACK_INVALID", string.Join("; ", validation.Errors));
            }

            return pack;
        }

        public static string ComputeCorpusHash(LessonEvidencePack pack)
        {
            if (pack == null) throw new ArgumentNullException(nameof(pack));
            var hashObj = new
            {
                mode = pack.EvidenceMode.ToWireString(),
                identity = pack.LessonIdentity,
                pages = pack.Pages,
                exercises = pack.VerifiedExercises,
                readings = pack.VerifiedReadings,
                visuals = pack.VerifiedVisuals
            };
            var json = JsonSerializer.Serialize(hashObj);
            return TeacherStorage.ComputeSha256Hex(Encoding.UTF8.GetBytes(json));
        }

        public static EvidencePackValidationResult ValidateLessonEvidencePack(LessonEvidencePack? pack)
        {
            var res = new EvidencePackValidationResult();
            if (pack == null)
            {
                res.Errors.Add("pack: đối tượng null");
                return res;
            }

            if (!string.Equals(pack.SchemaVersion, "evidence-v1", StringComparison.Ordinal))
            {
                res.Errors.Add("schemaVersion: phải là 'evidence-v1'");
            }

            if (string.IsNullOrWhiteSpace(pack.LessonIdentity.TextbookId))
                res.Errors.Add("lessonIdentity.textbookId: không được để trống");
            if (string.IsNullOrWhiteSpace(pack.LessonIdentity.CatalogLessonId))
                res.Errors.Add("lessonIdentity.catalogLessonId: không được để trống");
            if (string.IsNullOrWhiteSpace(pack.LessonIdentity.Subject))
                res.Errors.Add("lessonIdentity.subject: không được để trống");
            if (pack.LessonIdentity.Grade < 1 || pack.LessonIdentity.Grade > 12)
                res.Errors.Add("lessonIdentity.grade: Khối lớp phải từ 1 đến 12");
            if (string.IsNullOrWhiteSpace(pack.LessonIdentity.Title))
                res.Errors.Add("lessonIdentity.title: không được để trống");
            if (pack.PageRange.StartPage < 1 || pack.PageRange.EndPage < pack.PageRange.StartPage)
                res.Errors.Add("pageRange: Khoảng trang không hợp lệ");
            if (string.IsNullOrWhiteSpace(pack.CorpusHash))
                res.Errors.Add("corpusHash: không được để trống");

            res.Success = res.Errors.Count == 0;
            if (res.Success) res.Data = pack;
            return res;
        }

        private static LessonEvidencePack BuildManualOnlyPack(EvidencePackBuildRequest req)
        {
            var subject = !string.IsNullOrWhiteSpace(req.CanonicalSubject) ? req.CanonicalSubject! : (req.Subject ?? string.Empty);
            if (string.IsNullOrWhiteSpace(subject))
            {
                throw new EvidenceException("EVIDENCE_SUBJECT_MISSING", "Môn học (subject) là bắt buộc.");
            }

            var title = !string.IsNullOrWhiteSpace(req.Title) ? req.Title! : (req.CatalogLesson?.Title ?? string.Empty);
            if (string.IsNullOrWhiteSpace(title))
            {
                throw new EvidenceException("EVIDENCE_TITLE_MISSING", "Tên bài học (title) là bắt buộc.");
            }

            var grade = req.Grade ?? req.Textbook?.Grade ?? 3;
            if (grade < 1 || grade > 12) grade = 3;

            var readings = new List<VerifiedReading>();
            if (!string.IsNullOrWhiteSpace(req.ManualNotes))
            {
                readings.Add(new VerifiedReading
                {
                    Id = "manual_note_1",
                    PageNumber = 1,
                    Type = "instructions",
                    Text = req.ManualNotes!.Trim()
                });
            }

            var pack = new LessonEvidencePack
            {
                SchemaVersion = "evidence-v1",
                EvidenceMode = EvidenceSourceMode.ManualOnly,
                LessonIdentity = new EvidenceLessonIdentity
                {
                    TextbookId = !string.IsNullOrWhiteSpace(req.TextbookId) ? req.TextbookId! : "manual",
                    CatalogLessonId = !string.IsNullOrWhiteSpace(req.CatalogLessonId) ? req.CatalogLessonId! : "manual",
                    Subject = subject,
                    Grade = grade,
                    Volume = req.Volume,
                    BookSeriesId = req.BookSeriesId ?? string.Empty,
                    Title = title,
                    LessonPart = req.LessonPart
                },
                PageRange = new EvidencePageRange { StartPage = 1, EndPage = 1 },
                VerifiedReadings = readings,
                Warnings = new List<string> { "MANUAL_ONLY_SOURCE" }
            };

            pack.CorpusHash = ComputeCorpusHash(pack);
            return pack;
        }

        private static LessonEvidencePack BuildMissingSourcePack(EvidencePackBuildRequest req, string reasonCode)
        {
            var subject = !string.IsNullOrWhiteSpace(req.CanonicalSubject)
                ? req.CanonicalSubject!
                : (!string.IsNullOrWhiteSpace(req.Subject) ? req.Subject! : "Chung");
            var title = !string.IsNullOrWhiteSpace(req.Title)
                ? req.Title!
                : (!string.IsNullOrWhiteSpace(req.CatalogLesson?.Title) ? req.CatalogLesson!.Title : "Bài học chưa có nguồn SGK");
            var grade = req.Grade ?? req.Textbook?.Grade ?? 1;
            if (grade < 1 || grade > 12) grade = 1;

            var warnings = new List<string> { "MISSING_SOURCE" };
            AddUniqueWarning(warnings, reasonCode);

            var pack = new LessonEvidencePack
            {
                SchemaVersion = "evidence-v1",
                EvidenceMode = EvidenceSourceMode.MissingSource,
                LessonIdentity = new EvidenceLessonIdentity
                {
                    TextbookId = !string.IsNullOrWhiteSpace(req.TextbookId) ? req.TextbookId! : "missing",
                    CatalogLessonId = !string.IsNullOrWhiteSpace(req.CatalogLessonId) ? req.CatalogLessonId! : "missing",
                    Subject = subject,
                    Grade = grade,
                    Volume = req.Volume ?? req.Textbook?.Volume,
                    BookSeriesId = req.BookSeriesId ?? req.Textbook?.BookSeriesId ?? string.Empty,
                    Title = title,
                    LessonPart = req.LessonPart
                },
                PageRange = new EvidencePageRange { StartPage = 1, EndPage = 1 },
                Warnings = warnings
            };

            pack.CorpusHash = ComputeCorpusHash(pack);
            return pack;
        }

        private static void AddUniqueWarning(List<string> list, string warning)
        {
            if (string.IsNullOrWhiteSpace(warning)) return;
            if (!list.Contains(warning)) list.Add(warning);
        }
    }
}
