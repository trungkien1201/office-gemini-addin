using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Net;
using System.Text;
using System.Text.Json;
using System.Text.Json.Serialization;
using System.Text.RegularExpressions;
using AiOffice.Core.Teacher.Db;
using AiOffice.Core.Teacher.Orchestrator;
using AiOffice.Core.Teacher.Profile;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;

namespace AiOffice.Core.Teacher.WeekExport
{
    public sealed class WeekExportExpectedItem
    {
        [JsonPropertyName("scheduleItemId")]
        public string ScheduleItemId { get; set; } = string.Empty;

        [JsonPropertyName("zipEntryName")]
        public string ZipEntryName { get; set; } = string.Empty;
    }

    public sealed class WeekExportExpectedManifest
    {
        [JsonPropertyName("expectedDocxCount")]
        public int? ExpectedDocxCount { get; set; }

        [JsonPropertyName("expectedTotalItems")]
        public int? ExpectedTotalItems { get; set; }

        [JsonPropertyName("strictEntries")]
        public bool StrictEntries { get; set; }

        [JsonPropertyName("items")]
        public List<WeekExportExpectedItem> Items { get; set; } = new List<WeekExportExpectedItem>();

        [JsonPropertyName("additionalAllowedEntries")]
        public List<string> AdditionalAllowedEntries { get; set; } = new List<string>();
    }

    public sealed class WeekExportValidationResult
    {
        public bool Passed { get; set; }
        public List<string> Errors { get; set; } = new List<string>();
        public List<string> Warnings { get; set; } = new List<string>();
        public int DocxCount { get; set; }
    }

    public sealed class DocxArtifactFreshnessResult
    {
        public bool IsFresh { get; set; }
        public string? Reason { get; set; }
    }

    /// <summary>
    /// Phase 5 WeekExporterV2:
    /// - Specialist header DOCX generation (Node parity: 4700 tab stop, 14pt TNR, regular line 2)
    /// - Weekly summary DOCX (Tong_hop_tuan_XX.docx)
    /// - Inspection HTML report (Bao_cao_kiem_tra.html)
    /// - Strict ZIP QA validation (Zip Slip, forbidden entries, MANIFEST.json, OpenXML integrity)
    /// - Deterministic schedule snapshot hash and DOCX artifact freshness checks
    /// </summary>
    public static class WeekExporterV2
    {
        public const string Version = "2.0.0";
        public const string WordRendererVersion = "2.0.0";

        private static readonly JsonSerializerOptions JsonOptions = new JsonSerializerOptions
        {
            PropertyNameCaseInsensitive = true
        };

        private static readonly Regex SpecialistTeacherRegex = new Regex(
            @"(?:ĐC|đc|Cô|Thầy|GV|Đ\/c)\s+([A-ZÀ-Ỹa-zà-ỹ\s]+?)(?:\s+(?:dạy|soạn|giảng)|$|\))",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex DriveLetterRegex = new Regex(@"^[a-zA-Z]:", RegexOptions.Compiled);
        private static readonly Regex ControlCharRegex = new Regex(@"[\x00-\x1f\x7f]", RegexOptions.Compiled);

        private sealed class CanonicalSnapshotItem
        {
            [JsonPropertyName("id")]
            public string Id { get; set; } = string.Empty;

            [JsonPropertyName("date")]
            public string Date { get; set; } = string.Empty;

            [JsonPropertyName("day_of_week")]
            public string DayOfWeek { get; set; } = string.Empty;

            [JsonPropertyName("period_number")]
            public int PeriodNumber { get; set; }

            [JsonPropertyName("subject")]
            public string Subject { get; set; } = string.Empty;

            [JsonPropertyName("lesson_title")]
            public string LessonTitle { get; set; } = string.Empty;

            [JsonPropertyName("lesson_part")]
            public string LessonPart { get; set; } = string.Empty;

            [JsonPropertyName("teacher_type")]
            public string TeacherType { get; set; } = string.Empty;

            [JsonPropertyName("should_generate")]
            public bool ShouldGenerate { get; set; }

            [JsonPropertyName("matched_lesson_id")]
            public string MatchedLessonId { get; set; } = string.Empty;
        }

        private sealed class CanonicalScheduleSnapshot
        {
            [JsonPropertyName("scheduleId")]
            public string ScheduleId { get; set; } = string.Empty;

            [JsonPropertyName("weekNumber")]
            public int? WeekNumber { get; set; }

            [JsonPropertyName("grade")]
            public int? Grade { get; set; }

            [JsonPropertyName("items")]
            public List<CanonicalSnapshotItem> Items { get; set; } = new List<CanonicalSnapshotItem>();
        }

        public static byte[] CreateSpecialistHeaderDocxBytes(
            WeekRunItemRecord? item,
            TeachingProfileV2? profile,
            string? scheduleLessonTitle = null,
            string? scheduleAdjustment = null)
        {
            var rawSubject = (item?.OriginalSubject ?? string.Empty).Trim();
            var canonicalSubj = !string.IsNullOrWhiteSpace(item?.CanonicalSubject)
                ? item!.CanonicalSubject!.Trim()
                : (!string.IsNullOrWhiteSpace(rawSubject) ? rawSubject : "Môn học");
            var period = item?.SchedulePeriod ?? 1;

            var metadataAdjustment = ExtractRawAdjustmentFromMetadata(item?.MetadataJson);
            var effectiveTitle = !string.IsNullOrWhiteSpace(scheduleLessonTitle)
                ? scheduleLessonTitle!
                : (item?.LessonTitle ?? string.Empty);
            var effectiveAdjustment = !string.IsNullOrWhiteSpace(scheduleAdjustment)
                ? scheduleAdjustment!
                : (metadataAdjustment ?? string.Empty);

            var teacherName = ResolveSpecialistTeacherName(
                canonicalSubj,
                rawSubject,
                profile,
                effectiveTitle,
                effectiveAdjustment);

            using var ms = new MemoryStream();
            using (var doc = WordprocessingDocument.Create(ms, WordprocessingDocumentType.Document, true))
            {
                var mainPart = doc.AddMainDocumentPart();
                mainPart.Document = new Document();

                var stylePart = mainPart.AddNewPart<StyleDefinitionsPart>();
                stylePart.Styles = BuildDefaultTnr14Styles(lineSpacing: "276");

                var body = new Body();

                var p1Props = new ParagraphProperties(
                    new Tabs(new TabStop { Val = TabStopValues.Center, Position = 4700 }),
                    new SpacingBetweenLines { Before = "140", After = "60", Line = "276", LineRule = LineSpacingRuleValues.Auto });
                var p1 = new Paragraph(
                    p1Props,
                    CreateTnr14Run($"TIẾT {period}:", bold: true),
                    CreateTnr14TabRun(),
                    CreateTnr14Run(canonicalSubj.ToUpperInvariant(), bold: true));

                var p2Props = new ParagraphProperties(
                    new Justification { Val = JustificationValues.Center },
                    new SpacingBetweenLines { After = "120", Line = "276", LineRule = LineSpacingRuleValues.Auto });
                var p2 = new Paragraph(
                    p2Props,
                    CreateTnr14Run($"({teacherName} soạn giảng)", bold: false, italic: false));

                body.Append(p1);
                body.Append(p2);
                body.Append(CreateA4SectionProperties(top: 1134, right: 1134U, bottom: 1134, left: 1417U));

                mainPart.Document.Append(body);
                mainPart.Document.Save();
            }

            return ms.ToArray();
        }

        public static string ResolveSpecialistTeacherName(
            string? canonicalSubject,
            string? rawSubject,
            TeachingProfileV2? profile,
            string? lessonTitle = null,
            string? adjustment = null)
        {
            var teacherName = string.Empty;
            var specMap = profile?.SpecialistTeachers;

            if (specMap != null && specMap.Count > 0)
            {
                if (!string.IsNullOrWhiteSpace(canonicalSubject) &&
                    specMap.TryGetValue(canonicalSubject!.Trim(), out var directCanon) &&
                    !string.IsNullOrWhiteSpace(directCanon))
                {
                    teacherName = directCanon.Trim();
                }
                else if (!string.IsNullOrWhiteSpace(rawSubject) &&
                         specMap.TryGetValue(rawSubject!.Trim(), out var directRaw) &&
                         !string.IsNullOrWhiteSpace(directRaw))
                {
                    teacherName = directRaw.Trim();
                }
                else
                {
                    foreach (var kv in specMap)
                    {
                        if (string.IsNullOrWhiteSpace(kv.Key) || string.IsNullOrWhiteSpace(kv.Value)) continue;
                        if (TeacherUtils.MatchesSpecialistSubject(kv.Key, canonicalSubject) ||
                            TeacherUtils.MatchesSpecialistSubject(kv.Key, rawSubject))
                        {
                            teacherName = kv.Value.Trim();
                            break;
                        }
                    }
                }
            }

            if (string.IsNullOrWhiteSpace(teacherName))
            {
                var combined = $"{lessonTitle ?? string.Empty} {adjustment ?? string.Empty}".Trim();
                if (!string.IsNullOrWhiteSpace(combined))
                {
                    var m = SpecialistTeacherRegex.Match(combined);
                    if (m.Success)
                    {
                        var extracted = Regex.Replace(m.Groups[1].Value, @"\s+", " ").Trim();
                        if (!string.IsNullOrWhiteSpace(extracted))
                        {
                            teacherName = $"ĐC {extracted}";
                        }
                    }
                }
            }

            if (string.IsNullOrWhiteSpace(teacherName))
            {
                teacherName = "ĐC GVBM";
            }

            if (!teacherName.StartsWith("ĐC ", StringComparison.OrdinalIgnoreCase) &&
                !teacherName.StartsWith("Cô ", StringComparison.OrdinalIgnoreCase) &&
                !teacherName.StartsWith("Thầy ", StringComparison.OrdinalIgnoreCase))
            {
                teacherName = $"ĐC {teacherName}";
            }

            return teacherName;
        }

        public static byte[] BuildWeekSummaryDocxBytes(
            WeekRunRecord? run,
            IReadOnlyList<WeekRunItemRecord>? items,
            TeachingProfileV2? profile)
        {
            var weekNumber = run?.WeekNumber ?? 1;
            var schoolName = !string.IsNullOrWhiteSpace(profile?.SchoolName)
                ? profile!.SchoolName
                : (!string.IsNullOrWhiteSpace(profile?.School) ? profile!.School : "Trường Tiểu học");
            var teacherName = !string.IsNullOrWhiteSpace(profile?.TeacherName)
                ? profile!.TeacherName
                : (!string.IsNullOrWhiteSpace(profile?.Teacher) ? profile!.Teacher : "Giáo viên");
            var className = !string.IsNullOrWhiteSpace(profile?.ClassName) ? profile!.ClassName : "3A";
            var grade = profile?.Grade.HasValue == true
                ? profile!.Grade!.Value.ToString(CultureInfo.InvariantCulture)
                : "3";
            var schoolYear = !string.IsNullOrWhiteSpace(profile?.SchoolYear) ? profile!.SchoolYear : "2026-2027";
            var itemList = items ?? Array.Empty<WeekRunItemRecord>();

            const int printableWidthDxa = 9026; // 11906 - 1440 - 1440
            var colWidths = new[]
            {
                (int)(printableWidthDxa * 0.06),
                (int)(printableWidthDxa * 0.10),
                (int)(printableWidthDxa * 0.08),
                (int)(printableWidthDxa * 0.16),
                (int)(printableWidthDxa * 0.30),
                (int)(printableWidthDxa * 0.12),
                printableWidthDxa - (int)(printableWidthDxa * 0.06) - (int)(printableWidthDxa * 0.10) -
                (int)(printableWidthDxa * 0.08) - (int)(printableWidthDxa * 0.16) -
                (int)(printableWidthDxa * 0.30) - (int)(printableWidthDxa * 0.12)
            };

            using var ms = new MemoryStream();
            using (var doc = WordprocessingDocument.Create(ms, WordprocessingDocumentType.Document, true))
            {
                var mainPart = doc.AddMainDocumentPart();
                mainPart.Document = new Document();

                var stylePart = mainPart.AddNewPart<StyleDefinitionsPart>();
                stylePart.Styles = BuildDefaultTnr14Styles(lineSpacing: "276");

                var body = new Body();

                body.Append(new Paragraph(
                    new ParagraphProperties(
                        new Justification { Val = JustificationValues.Center },
                        new SpacingBetweenLines { After = "120", Line = "276", LineRule = LineSpacingRuleValues.Auto }),
                    CreateTnr14Run($"BẢNG TỔNG HỢP KẾ HOẠCH DẠY HỌC TUẦN {weekNumber}", bold: true)));

                body.Append(new Paragraph(
                    new ParagraphProperties(
                        new Justification { Val = JustificationValues.Center },
                        new SpacingBetweenLines { After = "60", Line = "276", LineRule = LineSpacingRuleValues.Auto }),
                    CreateTnr14Run($"{schoolName} | Lớp: {className} (Khối {grade}) | Năm học: {schoolYear}", italic: true)));

                body.Append(new Paragraph(
                    new ParagraphProperties(
                        new Justification { Val = JustificationValues.Center },
                        new SpacingBetweenLines { After = "200", Line = "276", LineRule = LineSpacingRuleValues.Auto }),
                    CreateTnr14Run($"Giáo viên chủ nhiệm / phụ trách: {teacherName}", bold: true)));

                var tblPr = new TableProperties(
                    new TableWidth { Width = "5000", Type = TableWidthUnitValues.Pct },
                    new TableBorders(
                        new TopBorder { Val = BorderValues.Single, Size = 4, Color = "CBD5E1" },
                        new BottomBorder { Val = BorderValues.Single, Size = 4, Color = "CBD5E1" },
                        new LeftBorder { Val = BorderValues.Single, Size = 4, Color = "CBD5E1" },
                        new RightBorder { Val = BorderValues.Single, Size = 4, Color = "CBD5E1" },
                        new InsideHorizontalBorder { Val = BorderValues.Single, Size = 4, Color = "CBD5E1" },
                        new InsideVerticalBorder { Val = BorderValues.Single, Size = 4, Color = "CBD5E1" }),
                    new TableCellMarginDefault(
                        new TopMargin { Width = "80", Type = TableWidthUnitValues.Dxa },
                        new TableCellLeftMargin { Width = 100, Type = TableWidthValues.Dxa },
                        new BottomMargin { Width = "80", Type = TableWidthUnitValues.Dxa },
                        new TableCellRightMargin { Width = 100, Type = TableWidthValues.Dxa }));

                var grid = new TableGrid();
                foreach (var w in colWidths)
                {
                    grid.Append(new GridColumn { Width = w.ToString(CultureInfo.InvariantCulture) });
                }

                var table = new Table(tblPr, grid);

                var headers = new[] { "STT", "Thứ", "Tiết", "Môn học", "Tên bài dạy", "Phân môn / Tiết", "Trạng thái" };
                var headerRow = new TableRow(new TableRowProperties(new TableHeader()));
                for (var c = 0; c < headers.Length; c++)
                {
                    headerRow.Append(BuildSummaryCell(
                        headers[c],
                        colWidths[c],
                        JustificationValues.Center,
                        bold: true,
                        shadingHex: "E2E8F0"));
                }
                table.Append(headerRow);

                for (var i = 0; i < itemList.Count; i++)
                {
                    var it = itemList[i];
                    var stLower = (it.Status ?? string.Empty).Trim().ToLowerInvariant();
                    string statusText;
                    string statusColor;

                    if (stLower == WeekRunItemStatuses.Skipped || stLower == "skipped_specialist")
                    {
                        statusText = "Bỏ qua (GVBM)";
                        statusColor = "64748B";
                    }
                    else if (stLower == WeekRunItemStatuses.Completed || stLower == "rendered" || stLower == "qa_passed")
                    {
                        statusText = "Đã tạo giáo án";
                        statusColor = "16A34A";
                    }
                    else if (stLower == WeekRunItemStatuses.Failed)
                    {
                        statusText = "Lỗi soạn";
                        statusColor = "DC2626";
                    }
                    else if (stLower == WeekRunItemStatuses.AwaitingDecisions ||
                             stLower == "waiting_for_input" ||
                             !string.IsNullOrWhiteSpace(it.BlockedReason))
                    {
                        statusText = "Chờ bổ sung";
                        statusColor = "DC2626";
                    }
                    else
                    {
                        statusText = "Đang xử lý";
                        statusColor = "D97706";
                    }

                    var subj = !string.IsNullOrWhiteSpace(it.CanonicalSubject)
                        ? it.CanonicalSubject!
                        : (it.OriginalSubject ?? string.Empty);
                    var part = !string.IsNullOrWhiteSpace(it.LessonPart) ? it.LessonPart! : "-";

                    var row = new TableRow();
                    row.Append(BuildSummaryCell((i + 1).ToString(CultureInfo.InvariantCulture), colWidths[0], JustificationValues.Center));
                    row.Append(BuildSummaryCell(it.DayOfWeek ?? string.Empty, colWidths[1], JustificationValues.Left));
                    row.Append(BuildSummaryCell(it.SchedulePeriod?.ToString(CultureInfo.InvariantCulture) ?? string.Empty, colWidths[2], JustificationValues.Center));
                    row.Append(BuildSummaryCell(subj, colWidths[3], JustificationValues.Left, bold: true));
                    row.Append(BuildSummaryCell(it.LessonTitle ?? string.Empty, colWidths[4], JustificationValues.Left));
                    row.Append(BuildSummaryCell(part, colWidths[5], JustificationValues.Left));
                    row.Append(BuildSummaryCell(statusText, colWidths[6], JustificationValues.Left, bold: true, colorHex: statusColor));
                    table.Append(row);
                }

                body.Append(table);
                body.Append(CreateA4SectionProperties(top: 1440, right: 1440U, bottom: 1440, left: 1440U));

                mainPart.Document.Append(body);
                mainPart.Document.Save();
            }

            return ms.ToArray();
        }

        public static string BuildInspectionReportHtml(
            WeekRunRecord? run,
            IReadOnlyList<WeekRunItemRecord>? items,
            TeachingProfileV2? profile)
        {
            var itemList = items ?? Array.Empty<WeekRunItemRecord>();
            var weekNumber = WebUtility.HtmlEncode((run?.WeekNumber ?? 1).ToString(CultureInfo.InvariantCulture));
            var schoolName = WebUtility.HtmlEncode(!string.IsNullOrWhiteSpace(profile?.SchoolName)
                ? profile!.SchoolName
                : (!string.IsNullOrWhiteSpace(profile?.School) ? profile!.School : "Trường Tiểu học"));
            var teacherName = WebUtility.HtmlEncode(!string.IsNullOrWhiteSpace(profile?.TeacherName)
                ? profile!.TeacherName
                : (!string.IsNullOrWhiteSpace(profile?.Teacher) ? profile!.Teacher : "Giáo viên"));
            var className = WebUtility.HtmlEncode(!string.IsNullOrWhiteSpace(profile?.ClassName) ? profile!.ClassName : "3A");
            var grade = WebUtility.HtmlEncode(profile?.Grade.HasValue == true
                ? profile!.Grade!.Value.ToString(CultureInfo.InvariantCulture)
                : "3");

            var total = itemList.Count;
            var ready = itemList.Count(it => IsReadyStatus(it.Status));
            var skipped = itemList.Count(it => IsSkippedStatus(it.Status));
            var blocked = total - ready - skipped;

            var rowsSb = new StringBuilder();
            for (var i = 0; i < itemList.Count; i++)
            {
                var it = itemList[i];
                var stLower = (it.Status ?? string.Empty).Trim().ToLowerInvariant();
                var isSkipped = IsSkippedStatus(stLower);
                var isReady = IsReadyStatus(stLower);
                var isFailed = stLower == WeekRunItemStatuses.Failed;
                var isReview = stLower == "needs_review";

                string statusBadge;
                if (isSkipped)
                {
                    statusBadge = "<span style=\"color:#64748b;font-weight:600;\">Bỏ qua (GVBM)</span>";
                }
                else if (isReady)
                {
                    statusBadge = "<span style=\"color:#16a34a;font-weight:600;\">&#10003; Đạt kiểm tra</span>";
                }
                else if (isReview)
                {
                    statusBadge = "<span style=\"color:#d97706;font-weight:600;\">&#9888; Cần rà soát</span>";
                }
                else if (isFailed)
                {
                    statusBadge = "<span style=\"color:#dc2626;font-weight:600;\">&#10007; Lỗi soạn</span>";
                }
                else
                {
                    statusBadge = "<span style=\"color:#dc2626;font-weight:600;\">Chờ xử lý</span>";
                }

                string details;
                if (isSkipped)
                {
                    details = !string.IsNullOrWhiteSpace(it.BlockedReason)
                        ? it.BlockedReason!
                        : "Giáo viên bộ môn giảng dạy theo phân công";
                }
                else if (isFailed)
                {
                    details = !string.IsNullOrWhiteSpace(it.BlockedReason)
                        ? it.BlockedReason!
                        : "Gặp lỗi trong quá trình soạn giáo án";
                }
                else if (!isReady && !isReview)
                {
                    details = !string.IsNullOrWhiteSpace(it.BlockedReason)
                        ? it.BlockedReason!
                        : "Chờ bổ sung dữ liệu hoặc quyết định xử lý";
                }
                else
                {
                    var detailParts = new List<string>();
                    var meta = TryDeserializeMetadata(it.MetadataJson);
                    if (!string.IsNullOrWhiteSpace(meta?.GroundingMode))
                    {
                        detailParts.Add(string.Equals(meta!.GroundingMode, "textbook", StringComparison.OrdinalIgnoreCase)
                            ? "Nguồn: Đối chiếu SGK"
                            : $"Nguồn: {meta.GroundingMode}");
                    }
                    if (!string.IsNullOrWhiteSpace(meta?.QaStatus))
                    {
                        detailParts.Add($"QA: {meta!.QaStatus}");
                    }
                    if (!string.IsNullOrWhiteSpace(it.DocxArtifactId))
                    {
                        detailParts.Add("Đã dựng DOCX");
                    }
                    if (!string.IsNullOrWhiteSpace(it.BlockedReason))
                    {
                        detailParts.Add($"Ghi chú: {it.BlockedReason}");
                    }
                    details = detailParts.Count > 0
                        ? string.Join(" | ", detailParts)
                        : (!string.IsNullOrWhiteSpace(it.LessonType) ? $"Loại tiết: {it.LessonType}" : "Đã hoàn tất kiểm định V2");
                }

                var safeDay = WebUtility.HtmlEncode(it.DayOfWeek ?? string.Empty);
                var safePeriod = WebUtility.HtmlEncode(it.SchedulePeriod?.ToString(CultureInfo.InvariantCulture) ?? string.Empty);
                var safeSubj = WebUtility.HtmlEncode(!string.IsNullOrWhiteSpace(it.CanonicalSubject)
                    ? it.CanonicalSubject!
                    : (it.OriginalSubject ?? string.Empty));
                var safeTitle = WebUtility.HtmlEncode(it.LessonTitle ?? string.Empty);
                var safeDetails = WebUtility.HtmlEncode(details);

                rowsSb.AppendLine(
                    $"      <tr style=\"border-bottom: 1px solid #e2e8f0;\">" +
                    $"<td style=\"padding: 8px; text-align: center;\">{i + 1}</td>" +
                    $"<td style=\"padding: 8px;\">{safeDay}</td>" +
                    $"<td style=\"padding: 8px; text-align: center;\">{safePeriod}</td>" +
                    $"<td style=\"padding: 8px; font-weight: 600;\">{safeSubj}</td>" +
                    $"<td style=\"padding: 8px;\">{safeTitle}</td>" +
                    $"<td style=\"padding: 8px;\">{statusBadge}</td>" +
                    $"<td style=\"padding: 8px; font-size: 12px; color: #475569;\">{safeDetails}</td>" +
                    $"</tr>");
            }

            var blockedBg = blocked > 0 ? "#fee2e2" : "#f8fafc";
            var blockedFg = blocked > 0 ? "#b91c1c" : "#94a3b8";

            return $@"<!DOCTYPE html>
<html lang=""vi"">
<head>
  <meta charset=""UTF-8"">
  <title>Báo Cáo Kiểm Tra Giáo Án Tuần {weekNumber}</title>
  <style>
    body {{ font-family: -apple-system, BlinkMacSystemFont, ""Segoe UI"", Roboto, Arial, sans-serif; margin: 24px; color: #1e293b; background: #f8fafc; }}
    .card {{ background: white; border-radius: 8px; box-shadow: 0 1px 3px rgba(0,0,0,0.1); padding: 24px; margin-bottom: 20px; }}
    h1 {{ margin-top: 0; color: #0f172a; font-size: 20px; }}
    h2 {{ color: #334155; font-size: 16px; border-bottom: 2px solid #e2e8f0; padding-bottom: 6px; }}
    .kpi-grid {{ display: grid; grid-template-columns: repeat(4, 1fr); gap: 12px; margin: 16px 0; }}
    .kpi-box {{ padding: 12px; border-radius: 6px; text-align: center; }}
    .kpi-val {{ font-size: 24px; font-weight: 700; }}
    table {{ width: 100%; border-collapse: collapse; margin-top: 12px; font-size: 13px; }}
    th {{ background: #f1f5f9; padding: 10px 8px; text-align: left; font-weight: 600; color: #475569; }}
  </style>
</head>
<body>
  <div class=""card"">
    <h1>BÁO CÁO KIỂM TRA CHẤT LƯỢNG GIÁO ÁN TUẦN {weekNumber}</h1>
    <p style=""color: #64748b; font-size: 14px; margin: 0;"">{schoolName} - Lớp {className} (Khối {grade}) | Giáo viên: {teacherName}</p>
    <div class=""kpi-grid"">
      <div class=""kpi-box"" style=""background: #e0f2fe; color: #0369a1;"">
        <div>Tổng số tiết lịch</div>
        <div class=""kpi-val"">{total}</div>
      </div>
      <div class=""kpi-box"" style=""background: #dcfce7; color: #15803d;"">
        <div>Đã tạo giáo án</div>
        <div class=""kpi-val"">{ready}</div>
      </div>
      <div class=""kpi-box"" style=""background: #f1f5f9; color: #475569;"">
        <div>Bỏ qua (GVBM)</div>
        <div class=""kpi-val"">{skipped}</div>
      </div>
      <div class=""kpi-box"" style=""background: {blockedBg}; color: {blockedFg};"">
        <div>Chờ bổ sung</div>
        <div class=""kpi-val"">{blocked}</div>
      </div>
    </div>
  </div>
  <div class=""card"">
    <h2>1. Danh sách kiểm tra chất lượng từng tiết học</h2>
    <table>
      <thead>
        <tr>
          <th style=""width: 40px; text-align: center;"">STT</th>
          <th style=""width: 80px;"">Thứ</th>
          <th style=""width: 50px; text-align: center;"">Tiết</th>
          <th style=""width: 140px;"">Môn học</th>
          <th>Tên bài</th>
          <th style=""width: 140px;"">Trạng thái</th>
          <th>Chi tiết kiểm định</th>
        </tr>
      </thead>
      <tbody>
{rowsSb}      </tbody>
    </table>
  </div>
</body>
</html>";
        }

        public static WeekExportValidationResult ValidateWeekExportZip(
            byte[]? zipBytes,
            WeekExportExpectedManifest? expected = null)
        {
            var errors = new List<string>();
            var warnings = new List<string>();

            if (zipBytes == null || zipBytes.Length == 0)
            {
                errors.Add("EMPTY_OR_INVALID_ZIP_BUFFER: Buffer tệp ZIP rỗng hoặc không hợp lệ.");
                return new WeekExportValidationResult { Passed = false, Errors = errors, Warnings = warnings, DocxCount = 0 };
            }

            ZipArchive archive;
            MemoryStream zipMs;
            try
            {
                zipMs = new MemoryStream(zipBytes, writable: false);
                archive = new ZipArchive(zipMs, ZipArchiveMode.Read, leaveOpen: false);
            }
            catch (Exception ex)
            {
                errors.Add($"CORRUPT_ZIP_PACKAGE: Không thể giải nén file ZIP: {ex.Message}");
                return new WeekExportValidationResult { Passed = false, Errors = errors, Warnings = warnings, DocxCount = 0 };
            }

            using (zipMs)
            using (archive)
            {
                var seenEntries = new HashSet<string>(StringComparer.Ordinal);
                var docxEntries = new List<ZipArchiveEntry>();
                var fileEntryNames = new List<string>();
                ZipArchiveEntry? manifestEntry = null;

                foreach (var entry in archive.Entries)
                {
                    var entryName = entry.FullName ?? string.Empty;
                    var isDirectory = string.IsNullOrEmpty(entry.Name) &&
                                      (entryName.EndsWith("/", StringComparison.Ordinal) || entryName.EndsWith("\\", StringComparison.Ordinal));

                    // 1. Entry safety check (Zip Slip, leading slashes, backslashes, drive letters, control chars)
                    if (entryName.IndexOf("..", StringComparison.Ordinal) >= 0 ||
                        entryName.StartsWith("/", StringComparison.Ordinal) ||
                        entryName.StartsWith("\\", StringComparison.Ordinal) ||
                        entryName.IndexOf('\\') >= 0 ||
                        DriveLetterRegex.IsMatch(entryName) ||
                        ControlCharRegex.IsMatch(entryName))
                    {
                        errors.Add($"UNSAFE_ZIP_ENTRY: Tên tệp trong ZIP không an toàn: {entryName}");
                    }

                    if (isDirectory)
                    {
                        continue;
                    }

                    fileEntryNames.Add(entryName);

                    // 2. Duplicate check
                    if (!seenEntries.Add(entryName))
                    {
                        errors.Add($"DUPLICATE_ZIP_ENTRY: Tên tệp bị trùng lặp trong ZIP: {entryName}");
                    }

                    // 3. Forbidden files
                    var lower = entryName.ToLowerInvariant();
                    if (lower.IndexOf(".env", StringComparison.Ordinal) >= 0 ||
                        lower.IndexOf(".git", StringComparison.Ordinal) >= 0 ||
                        lower.IndexOf("id_rsa", StringComparison.Ordinal) >= 0 ||
                        lower.EndsWith(".db", StringComparison.Ordinal) ||
                        lower.IndexOf("_tmp_", StringComparison.Ordinal) >= 0)
                    {
                        errors.Add($"FORBIDDEN_FILE_IN_ZIP: Phát hiện tệp không được phép trong ZIP: {entryName}");
                    }

                    if (string.Equals(entryName, "MANIFEST.json", StringComparison.Ordinal))
                    {
                        manifestEntry = entry;
                    }
                    else if (manifestEntry == null && string.Equals(entryName, "manifest.json", StringComparison.OrdinalIgnoreCase))
                    {
                        manifestEntry = entry;
                    }

                    if (entryName.EndsWith(".docx", StringComparison.OrdinalIgnoreCase))
                    {
                        docxEntries.Add(entry);
                    }
                }

                // 4. Embedded MANIFEST.json validation
                JsonDocument? parsedManifestDoc = null;
                if (manifestEntry == null)
                {
                    errors.Add("MANIFEST_MISSING: Tệp MANIFEST.json bị thiếu trong gói ZIP.");
                }
                else
                {
                    try
                    {
                        using var es = manifestEntry.Open();
                        using var sr = new StreamReader(es, Encoding.UTF8);
                        var manifestText = sr.ReadToEnd();
                        parsedManifestDoc = JsonDocument.Parse(manifestText);
                    }
                    catch (Exception ex)
                    {
                        errors.Add($"MANIFEST_INVALID: MANIFEST.json trong ZIP không hợp lệ: {ex.Message}");
                    }
                }

                using (parsedManifestDoc)
                {
                    if (expected != null)
                    {
                        if (expected.ExpectedDocxCount.HasValue && docxEntries.Count != expected.ExpectedDocxCount.Value)
                        {
                            errors.Add($"EXPORT_COUNT_MISMATCH: Số lượng tệp Word trong ZIP ({docxEntries.Count}) không khớp với danh sách dự kiến ({expected.ExpectedDocxCount.Value}).");
                        }

                        if (expected.Items.Count > 0)
                        {
                            if (!expected.ExpectedDocxCount.HasValue && docxEntries.Count != expected.Items.Count)
                            {
                                errors.Add($"EXPORT_COUNT_MISMATCH: Số lượng tệp Word trong ZIP ({docxEntries.Count}) không khớp với danh sách dự kiến ({expected.Items.Count}).");
                            }

                            var entrySet = new HashSet<string>(fileEntryNames, StringComparer.Ordinal);
                            foreach (var expItem in expected.Items)
                            {
                                if (!string.IsNullOrWhiteSpace(expItem.ZipEntryName) && !entrySet.Contains(expItem.ZipEntryName))
                                {
                                    errors.Add($"MISSING_ZIP_ENTRY: Không tìm thấy tệp đã lên danh mục trong ZIP: {expItem.ZipEntryName}");
                                }
                            }

                            if (expected.StrictEntries)
                            {
                                var allowed = new HashSet<string>(StringComparer.Ordinal) { "MANIFEST.json", "manifest.json" };
                                foreach (var expItem in expected.Items)
                                {
                                    if (!string.IsNullOrWhiteSpace(expItem.ZipEntryName)) allowed.Add(expItem.ZipEntryName);
                                }
                                foreach (var extra in expected.AdditionalAllowedEntries)
                                {
                                    if (!string.IsNullOrWhiteSpace(extra)) allowed.Add(extra);
                                }
                                foreach (var actual in fileEntryNames)
                                {
                                    if (!allowed.Contains(actual))
                                    {
                                        errors.Add($"UNEXPECTED_ZIP_ENTRY: Tệp không mong muốn trong ZIP: {actual}");
                                    }
                                }
                            }
                        }

                        if (parsedManifestDoc != null)
                        {
                            ValidateManifestAgainstExpected(parsedManifestDoc.RootElement, expected, errors);
                        }
                    }
                }

                // 5. Verify EVERY .docx entry inside the ZIP opens cleanly with [Content_Types].xml and word/document.xml
                foreach (var docxEntry in docxEntries)
                {
                    try
                    {
                        using var es = docxEntry.Open();
                        using var ms = new MemoryStream();
                        es.CopyTo(ms);
                        var docxBytes = ms.ToArray();
                        if (!IsValidOpenXmlDocxBytes(docxBytes))
                        {
                            errors.Add($"CORRUPT_DOCX_ENTRY: Tệp {docxEntry.FullName} trong ZIP không phải là file DOCX OpenXML hợp lệ.");
                        }
                    }
                    catch (Exception ex)
                    {
                        errors.Add($"UNREADABLE_DOCX_ENTRY: Không thể đọc file {docxEntry.FullName} trong ZIP: {ex.Message}");
                    }
                }

                return new WeekExportValidationResult
                {
                    Passed = errors.Count == 0,
                    Errors = errors,
                    Warnings = warnings,
                    DocxCount = docxEntries.Count
                };
            }
        }

        private static void ValidateManifestAgainstExpected(
            JsonElement root,
            WeekExportExpectedManifest expected,
            List<string> errors)
        {
            if (root.ValueKind != JsonValueKind.Object)
            {
                errors.Add("MANIFEST_INVALID: MANIFEST.json phải là JSON object.");
                return;
            }

            if (expected.ExpectedTotalItems.HasValue &&
                root.TryGetProperty("stats", out var statsEl) &&
                statsEl.ValueKind == JsonValueKind.Object &&
                statsEl.TryGetProperty("total", out var totalEl) &&
                totalEl.TryGetInt32(out var actualTotal) &&
                actualTotal != expected.ExpectedTotalItems.Value)
            {
                errors.Add($"MANIFEST_MISMATCH: stats.total ({actualTotal}) không khớp dự kiến ({expected.ExpectedTotalItems.Value}).");
            }

            if (expected.Items.Count > 0)
            {
                JsonElement entriesArray = default;
                var hasEntriesArray = (root.TryGetProperty("items", out entriesArray) && entriesArray.ValueKind == JsonValueKind.Array) ||
                                      (root.TryGetProperty("files", out entriesArray) && entriesArray.ValueKind == JsonValueKind.Array);
                if (!hasEntriesArray)
                {
                    errors.Add("MANIFEST_MISMATCH: MANIFEST.json thiếu mảng items/files.");
                    return;
                }

                var manifestZipEntries = new HashSet<string>(StringComparer.Ordinal);
                foreach (var el in entriesArray.EnumerateArray())
                {
                    if (el.ValueKind != JsonValueKind.Object) continue;
                    string? z = null;
                    if (el.TryGetProperty("zipEntryName", out var zen) && zen.ValueKind == JsonValueKind.String) z = zen.GetString();
                    else if (el.TryGetProperty("zipEntry", out var ze) && ze.ValueKind == JsonValueKind.String) z = ze.GetString();
                    if (!string.IsNullOrWhiteSpace(z)) manifestZipEntries.Add(z!);
                }

                foreach (var exp in expected.Items)
                {
                    if (!string.IsNullOrWhiteSpace(exp.ZipEntryName) && !manifestZipEntries.Contains(exp.ZipEntryName))
                    {
                        errors.Add($"MANIFEST_MISMATCH: Mục {exp.ZipEntryName} thiếu trong MANIFEST.json.");
                    }
                }
            }
        }

        public static string ComputeScheduleSnapshotHash(
            TeachingScheduleRecord? schedule,
            IReadOnlyList<TeachingScheduleItemRecord>? items,
            int? grade = null)
        {
            var sorted = (items ?? Array.Empty<TeachingScheduleItemRecord>())
                .Where(it => it != null)
                .OrderBy(it => it.Date ?? string.Empty, StringComparer.Ordinal)
                .ThenBy(it => GetVietnameseDayOrder(it.DayOfWeek))
                .ThenBy(it => it.PeriodNumber ?? 0)
                .ThenBy(it => it.Id ?? string.Empty, StringComparer.Ordinal)
                .ToList();

            var snapshot = new CanonicalScheduleSnapshot
            {
                ScheduleId = schedule?.Id ?? string.Empty,
                WeekNumber = schedule?.WeekNumber,
                Grade = grade,
                Items = sorted.Select(it => new CanonicalSnapshotItem
                {
                    Id = it.Id ?? string.Empty,
                    Date = it.Date ?? string.Empty,
                    DayOfWeek = it.DayOfWeek ?? string.Empty,
                    PeriodNumber = it.PeriodNumber ?? 0,
                    Subject = it.Subject ?? string.Empty,
                    LessonTitle = it.LessonTitle ?? string.Empty,
                    LessonPart = it.LessonPart ?? string.Empty,
                    TeacherType = it.TeacherType ?? string.Empty,
                    ShouldGenerate = it.ShouldGenerate != 0,
                    MatchedLessonId = it.MatchedLessonId ?? string.Empty
                }).ToList()
            };

            var json = JsonSerializer.Serialize(snapshot);
            return TeacherStorage.ComputeSha256Hex(Encoding.UTF8.GetBytes(json));
        }

        public static bool IsDocxArtifactFresh(
            GeneratedLessonPlanRecord? glp,
            TeacherStorage storage,
            SubjectTemplateRecord? currentTemplate = null)
        {
            return CheckDocxArtifactFreshness(glp, storage, currentTemplate).IsFresh;
        }

        public static DocxArtifactFreshnessResult CheckDocxArtifactFreshness(
            GeneratedLessonPlanRecord? glp,
            TeacherStorage storage,
            SubjectTemplateRecord? currentTemplate = null)
        {
            if (glp == null)
            {
                return new DocxArtifactFreshnessResult { IsFresh = false, Reason = "LESSON_PLAN_NOT_FOUND" };
            }

            if (storage == null)
            {
                return new DocxArtifactFreshnessResult { IsFresh = false, Reason = "INVALID_STORAGE" };
            }

            if (string.IsNullOrWhiteSpace(glp.DocxArtifactPath) ||
                !TeacherUtils.IsPathInside(storage.Paths.LessonPlans, glp.DocxArtifactPath))
            {
                return new DocxArtifactFreshnessResult { IsFresh = false, Reason = "RENDERED_FILE_OUTSIDE_STORAGE" };
            }

            if (!File.Exists(glp.DocxArtifactPath))
            {
                return new DocxArtifactFreshnessResult { IsFresh = false, Reason = "RENDERED_FILE_MISSING" };
            }

            byte[] docxBytes;
            try
            {
                docxBytes = File.ReadAllBytes(glp.DocxArtifactPath!);
            }
            catch
            {
                return new DocxArtifactFreshnessResult { IsFresh = false, Reason = "RENDERED_FILE_UNREADABLE" };
            }

            if (!IsValidOpenXmlDocxBytes(docxBytes))
            {
                return new DocxArtifactFreshnessResult { IsFresh = false, Reason = "CORRUPT_DOCX" };
            }

            if (!string.IsNullOrWhiteSpace(glp.DocxRenderMetadataJson))
            {
                JsonDocument metaDoc;
                try
                {
                    metaDoc = JsonDocument.Parse(glp.DocxRenderMetadataJson!);
                }
                catch
                {
                    return new DocxArtifactFreshnessResult { IsFresh = false, Reason = "INVALID_RENDER_METADATA" };
                }

                using (metaDoc)
                {
                    var root = metaDoc.RootElement;
                    if (root.ValueKind != JsonValueKind.Object)
                    {
                        return new DocxArtifactFreshnessResult { IsFresh = false, Reason = "INVALID_RENDER_METADATA" };
                    }

                    if (root.TryGetProperty("rendererVersion", out var rvEl) && rvEl.ValueKind == JsonValueKind.String)
                    {
                        var rv = rvEl.GetString();
                        if (!string.Equals(rv, WordRendererVersion, StringComparison.OrdinalIgnoreCase))
                        {
                            return new DocxArtifactFreshnessResult { IsFresh = false, Reason = "RENDERER_VERSION_CHANGED" };
                        }
                    }

                    if (root.TryGetProperty("planHash", out var phEl) && phEl.ValueKind == JsonValueKind.String)
                    {
                        var recordedHash = phEl.GetString();
                        var currentPlanHash = ComputePlanHash(glp.PlanJson);
                        if (!string.Equals(recordedHash, currentPlanHash, StringComparison.OrdinalIgnoreCase))
                        {
                            return new DocxArtifactFreshnessResult { IsFresh = false, Reason = "PLAN_MODIFIED" };
                        }
                    }

                    if (root.TryGetProperty("generatedPlanId", out var gpidEl) && gpidEl.ValueKind == JsonValueKind.String)
                    {
                        if (!string.Equals(gpidEl.GetString(), glp.Id, StringComparison.OrdinalIgnoreCase))
                        {
                            return new DocxArtifactFreshnessResult { IsFresh = false, Reason = "PLAN_MODIFIED" };
                        }
                    }

                    if (currentTemplate != null)
                    {
                        var hasRecordedTplId = root.TryGetProperty("templateId", out var tidEl);
                        var recordedTplId = hasRecordedTplId && tidEl.ValueKind == JsonValueKind.String ? tidEl.GetString() : null;
                        if (hasRecordedTplId &&
                            !string.IsNullOrWhiteSpace(recordedTplId) &&
                            !string.Equals(recordedTplId, currentTemplate.Id, StringComparison.OrdinalIgnoreCase))
                        {
                            return new DocxArtifactFreshnessResult { IsFresh = false, Reason = "TEMPLATE_CHANGED" };
                        }

                        var hasTplFileHash = root.TryGetProperty("templateFileHash", out var tfhEl) && tfhEl.ValueKind == JsonValueKind.String;
                        if (hasTplFileHash &&
                            !string.IsNullOrWhiteSpace(currentTemplate.DocxPath) &&
                            File.Exists(currentTemplate.DocxPath))
                        {
                            var currentTplHash = TeacherStorage.ComputeSha256Hex(File.ReadAllBytes(currentTemplate.DocxPath));
                            if (!string.Equals(tfhEl.GetString(), currentTplHash, StringComparison.OrdinalIgnoreCase))
                            {
                                return new DocxArtifactFreshnessResult { IsFresh = false, Reason = "TEMPLATE_FILE_MODIFIED" };
                            }
                        }
                    }
                }
            }

            return new DocxArtifactFreshnessResult { IsFresh = true };
        }

        public static string ComputePlanHash(string? planJson)
        {
            var raw = string.IsNullOrWhiteSpace(planJson) ? "{}" : planJson!;
            return TeacherStorage.ComputeSha256Hex(Encoding.UTF8.GetBytes(raw));
        }

        public static bool IsValidOpenXmlDocxFile(string? docxPath)
        {
            if (string.IsNullOrWhiteSpace(docxPath) || !File.Exists(docxPath)) return false;
            try
            {
                return IsValidOpenXmlDocxBytes(File.ReadAllBytes(docxPath!));
            }
            catch
            {
                return false;
            }
        }

        public static bool IsValidOpenXmlDocxBytes(byte[]? bytes)
        {
            if (bytes == null || bytes.Length < 4 || !TeacherUtils.ValidateFileSignature(bytes, "docx"))
            {
                return false;
            }

            try
            {
                using var ms = new MemoryStream(bytes, writable: false);
                using var zip = new ZipArchive(ms, ZipArchiveMode.Read, leaveOpen: false);
                var contentTypes = zip.GetEntry("[Content_Types].xml");
                var documentXml = zip.GetEntry("word/document.xml");
                if (contentTypes == null || documentXml == null)
                {
                    return false;
                }

                using var docStream = documentXml.Open();
                using var reader = new StreamReader(docStream, Encoding.UTF8);
                var xmlHead = reader.ReadToEnd();
                return !string.IsNullOrWhiteSpace(xmlHead) && xmlHead.IndexOf("document", StringComparison.OrdinalIgnoreCase) >= 0;
            }
            catch
            {
                return false;
            }
        }

        public static int GetVietnameseDayOrder(string? dayOfWeek)
        {
            if (string.IsNullOrWhiteSpace(dayOfWeek)) return 99;
            var raw = dayOfWeek!.Trim();
            if (int.TryParse(raw, NumberStyles.Integer, CultureInfo.InvariantCulture, out var singleNum) &&
                singleNum >= 2 && singleNum <= 8)
            {
                return singleNum;
            }

            var norm = Regex.Replace(
                TeacherUtils.SlugifyVietnamese(raw).ToLowerInvariant(),
                "[^a-z0-9]",
                " ").Trim();
            if (string.IsNullOrEmpty(norm)) return 99;

            var tokens = new HashSet<string>(
                norm.Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries),
                StringComparer.Ordinal);

            if (tokens.Contains("bay") || tokens.Contains("7") || tokens.Contains("t7")) return 7;
            if (tokens.Contains("cn") || tokens.Contains("nhat") || tokens.Contains("8")) return 8;
            if (tokens.Contains("hai") || tokens.Contains("2") || tokens.Contains("t2")) return 2;
            if (tokens.Contains("ba") || tokens.Contains("3") || tokens.Contains("t3")) return 3;
            if (tokens.Contains("tu") || tokens.Contains("4") || tokens.Contains("t4")) return 4;
            if (tokens.Contains("nam") || tokens.Contains("5") || tokens.Contains("t5")) return 5;
            if (tokens.Contains("sau") || tokens.Contains("6") || tokens.Contains("t6")) return 6;

            return 99;
        }

        private static Styles BuildDefaultTnr14Styles(string lineSpacing)
        {
            var docDefaults = new DocDefaults(
                new RunPropertiesDefault(new RunProperties(
                    new RunFonts
                    {
                        Ascii = "Times New Roman",
                        HighAnsi = "Times New Roman",
                        ComplexScript = "Times New Roman",
                        EastAsia = "Times New Roman"
                    },
                    new FontSize { Val = "28" },
                    new FontSizeComplexScript { Val = "28" },
                    new Color { Val = "000000" })),
                new ParagraphPropertiesDefault(new ParagraphProperties(
                    new SpacingBetweenLines { After = "80", Line = lineSpacing, LineRule = LineSpacingRuleValues.Auto })));

            var normalStyle = new Style(
                new StyleName { Val = "Normal" },
                new PrimaryStyle(),
                new StyleRunProperties(
                    new RunFonts
                    {
                        Ascii = "Times New Roman",
                        HighAnsi = "Times New Roman",
                        ComplexScript = "Times New Roman",
                        EastAsia = "Times New Roman"
                    },
                    new FontSize { Val = "28" },
                    new FontSizeComplexScript { Val = "28" },
                    new Color { Val = "000000" }),
                new StyleParagraphProperties(
                    new SpacingBetweenLines { After = "80", Line = lineSpacing, LineRule = LineSpacingRuleValues.Auto }))
            {
                Type = StyleValues.Paragraph,
                StyleId = "Normal",
                Default = true
            };

            return new Styles(docDefaults, normalStyle);
        }

        private static Run CreateTnr14Run(string text, bool bold = false, bool italic = false, string? colorHex = null)
        {
            var rPr = new RunProperties(
                new RunFonts
                {
                    Ascii = "Times New Roman",
                    HighAnsi = "Times New Roman",
                    ComplexScript = "Times New Roman",
                    EastAsia = "Times New Roman"
                },
                new FontSize { Val = "28" },
                new FontSizeComplexScript { Val = "28" });
            if (bold) rPr.AppendChild(new Bold());
            if (italic) rPr.AppendChild(new Italic());
            if (!string.IsNullOrWhiteSpace(colorHex)) rPr.AppendChild(new Color { Val = colorHex });

            return new Run(rPr, new Text(text) { Space = SpaceProcessingModeValues.Preserve });
        }

        private static Run CreateTnr14TabRun()
        {
            var rPr = new RunProperties(
                new RunFonts
                {
                    Ascii = "Times New Roman",
                    HighAnsi = "Times New Roman",
                    ComplexScript = "Times New Roman",
                    EastAsia = "Times New Roman"
                },
                new FontSize { Val = "28" },
                new FontSizeComplexScript { Val = "28" });
            return new Run(rPr, new TabChar());
        }

        private static SectionProperties CreateA4SectionProperties(int top, uint right, int bottom, uint left)
        {
            return new SectionProperties(
                new PageSize { Width = 11906U, Height = 16838U },
                new PageMargin
                {
                    Top = top,
                    Right = right,
                    Bottom = bottom,
                    Left = left,
                    Header = 720U,
                    Footer = 720U
                });
        }

        private static TableCell BuildSummaryCell(
            string text,
            int widthDxa,
            JustificationValues align,
            bool bold = false,
            string? shadingHex = null,
            string? colorHex = null)
        {
            var tcPr = new TableCellProperties(
                new TableCellWidth { Width = widthDxa.ToString(CultureInfo.InvariantCulture), Type = TableWidthUnitValues.Dxa });
            if (!string.IsNullOrWhiteSpace(shadingHex))
            {
                tcPr.Append(new Shading { Val = ShadingPatternValues.Clear, Color = "auto", Fill = shadingHex });
            }

            var p = new Paragraph(
                new ParagraphProperties(
                    new Justification { Val = align },
                    new SpacingBetweenLines { Before = "20", After = "20", Line = "260", LineRule = LineSpacingRuleValues.Auto }),
                CreateTnr14Run(text, bold: bold, colorHex: colorHex));

            return new TableCell(tcPr, p);
        }

        private static string? ExtractRawAdjustmentFromMetadata(string? metadataJson)
        {
            if (string.IsNullOrWhiteSpace(metadataJson)) return null;
            try
            {
                var meta = JsonSerializer.Deserialize<WeekRunItemMetadata>(metadataJson!, JsonOptions);
                return meta?.RawAdjustment;
            }
            catch
            {
                return null;
            }
        }

        private static WeekRunItemMetadata? TryDeserializeMetadata(string? metadataJson)
        {
            if (string.IsNullOrWhiteSpace(metadataJson)) return null;
            try
            {
                return JsonSerializer.Deserialize<WeekRunItemMetadata>(metadataJson!, JsonOptions);
            }
            catch
            {
                return null;
            }
        }

        private static bool IsReadyStatus(string? status)
        {
            var st = (status ?? string.Empty).Trim().ToLowerInvariant();
            return st == WeekRunItemStatuses.Completed || st == "rendered" || st == "qa_passed";
        }

        private static bool IsSkippedStatus(string? status)
        {
            var st = (status ?? string.Empty).Trim().ToLowerInvariant();
            return st == WeekRunItemStatuses.Skipped || st == "skipped_specialist";
        }
    }
}
