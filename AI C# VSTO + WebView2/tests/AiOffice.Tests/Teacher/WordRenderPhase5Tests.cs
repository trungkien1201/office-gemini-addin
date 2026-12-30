using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Text.Json;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;
using AiOffice.Core.Teacher;
using AiOffice.Core.Teacher.Db;
using AiOffice.Core.Teacher.Generator;
using AiOffice.Core.Teacher.Orchestrator;
using AiOffice.Core.Teacher.Profile;
using AiOffice.Core.Teacher.Templates;
using AiOffice.Core.Teacher.WeekExport;
using AiOffice.Core.Teacher.WordRenderer;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using Microsoft.Data.Sqlite;
using Xunit;

namespace AiOffice.Tests.Teacher
{
    public sealed class WordRenderPhase5Tests : IDisposable
    {
        private readonly string _sandboxRoot;

        public WordRenderPhase5Tests()
        {
            _sandboxRoot = Path.Combine(
                Path.GetTempPath(),
                "AiOfficePhase5Test_" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(_sandboxRoot);
        }

        public void Dispose()
        {
            try { SqliteConnection.ClearAllPools(); } catch { }
            try
            {
                if (Directory.Exists(_sandboxRoot))
                {
                    Directory.Delete(_sandboxRoot, recursive: true);
                }
            }
            catch
            {
                // Best-effort cleanup on Windows.
            }
        }

        [Fact]
        public void NormalizeMathOperatorSpacing_And_NormalizeLessonContentText_MatchNodeParity()
        {
            Assert.Equal("4 + 2 = 6", TeacherUtils.NormalizeMathOperatorSpacing("4 +2 = 6"));
            Assert.Equal("8 + 2 = 10", TeacherUtils.NormalizeMathOperatorSpacing("8+2=10"));
            Assert.Equal("10 - 4 = 6", TeacherUtils.NormalizeMathOperatorSpacing("10-4=6"));

            var dots95 = new string('.', 95);
            var preservedTokens = new[]
            {
                "2026-11-23",
                "1-2",
                "25-30",
                "Bài 1: 504",
                "3,5",
                "OBJ-1",
                "+84",
                dots95
            };

            foreach (var token in preservedTokens)
            {
                Assert.Equal(token, TeacherUtils.NormalizeMathOperatorSpacing(token));
            }

            Assert.Equal(
                "Bài giải:\n4 + 2 = 6",
                TeacherUtils.NormalizeLessonContentText("  Bài giải:\n  4 +2 = 6  "));

            Assert.Equal(
                "Tính nhẩm:\n8 + 2 = 10 và 10 - 4 = 6",
                TeacherUtils.NormalizeLessonContentText("  Tính   nhẩm:\r\n\r\n  8+2=10   và   10-4=6  "));

            var preservedMultiLine = string.Join("\n", new[]
            {
                "  Ngày 2026-11-23   (tiết 1-2,   25-30 phút)  ",
                "  Bài 1: 504,   số 3,5,   mã OBJ-1,   SĐT +84  ",
                $"  {dots95}  "
            });

            Assert.Equal(
                string.Join("\n", new[]
                {
                    "Ngày 2026-11-23 (tiết 1-2, 25-30 phút)",
                    "Bài 1: 504, số 3,5, mã OBJ-1, SĐT +84",
                    dots95
                }),
                TeacherUtils.NormalizeLessonContentText(preservedMultiLine));
        }

        [Fact]
        public void OoxmlDocumentEditor_Enforces14ptTnr_CenteredHeadings_95Dots_ZeroJustified_ZeroSoftBreaks_AndTextBoxParity()
        {
            var sampleDocXml = string.Join("\n", new[]
            {
                "<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\">",
                "  <w:body>",
                "    <w:p><w:r><w:rPr/><w:t>Tiết [...].                                      TIẾNG VIỆT</w:t></w:r></w:p>",
                "    <w:p><w:r><w:t>CHỦ ĐIỂM: [Tên chủ điểm/chủ đề]</w:t></w:r></w:p>",
                "    <w:p><w:r><w:t>BÀI [...]: [Tên bài dạy] (T[...])</w:t></w:r></w:p>",
                "    <w:p><w:pPr><w:jc w:val=\"center\"/></w:pPr><w:r><w:t>KẾ HOẠCH BÀI DẠY</w:t></w:r></w:p>",
                "    <w:p><w:pPr><w:jc w:val=\"both\"/></w:pPr><w:r><w:rPr><w:sz w:val=\"24\"/><w:szCs w:val=\"24\"/></w:rPr><w:t xml:space=\"preserve\">  Bước 1:   Tính   8+2=10</w:t><w:br/><w:t xml:space=\"preserve\">  Bước 2:   4 +2 = 6</w:t><w:br w:type=\"textWrapping\"/><w:t xml:space=\"preserve\">  Bước 3:   Kiểm   tra</w:t></w:r></w:p>",
                "    <w:p><w:pPr><w:jc w:val=\"distribute\"/></w:pPr><w:r><w:t xml:space=\"preserve\">  Ghi   chú   phân   bổ</w:t></w:r></w:p>",
                "    <w:p><w:r><w:br w:type=\"page\"/></w:r></w:p>",
                "    <w:p><w:r><w:t>I. YÊU CẦU CẦN ĐẠT:</w:t></w:r></w:p>",
                "    <w:p><w:r><w:t>IV. ĐIỀU CHỈNH SAU BÀI DẠY:</w:t></w:r></w:p>",
                "    <w:p><w:r><w:t>..............................................................................................................................</w:t></w:r></w:p>",
                "    <w:p><w:r><w:t>............................................................................................................................</w:t></w:r></w:p>",
                "    <w:p><w:r><w:pict><w:txbxContent><w:p><w:pPr><w:jc w:val=\"both\"/></w:pPr><w:r><w:t xml:space=\"preserve\">  Hộp chữ:   4 +2 = 6</w:t><w:br/><w:t xml:space=\"preserve\">  Dòng 2</w:t></w:r></w:p></w:txbxContent></w:pict></w:r></w:p>",
                "    <w:tbl>",
                "      <w:tr>",
                "        <w:tc><w:p><w:pPr><w:jc w:val=\"both\"/></w:pPr><w:r><w:t>Hoạt động GV</w:t></w:r></w:p></w:tc>",
                "        <w:tc><w:p><w:pPr><w:jc w:val=\"distribute\"/></w:pPr><w:r><w:t>Hoạt động HS</w:t></w:r></w:p></w:tc>",
                "      </w:tr>",
                "      <w:tr>",
                "        <w:tc><w:p><w:pPr><w:jc w:val=\"both\"/></w:pPr><w:r><w:t>Mẫu GV</w:t></w:r></w:p></w:tc>",
                "        <w:tc><w:p><w:pPr><w:jc w:val=\"distribute\"/></w:pPr><w:r><w:t>Mẫu HS</w:t></w:r></w:p></w:tc>",
                "      </w:tr>",
                "      <w:tr>",
                "        <w:tc><w:p><w:pPr><w:jc w:val=\"right\"/></w:pPr><w:r><w:t>Ngày 23 tháng 11 năm 2026</w:t></w:r></w:p></w:tc>",
                "        <w:tc><w:p><w:pPr><w:jc w:val=\"right\"/></w:pPr><w:r><w:t>Giáo viên soạn</w:t></w:r></w:p></w:tc>",
                "      </w:tr>",
                "    </w:tbl>",
                "  </w:body>",
                "</w:document>"
            });

            var input = new LessonPlanRenderInput
            {
                Identity = new LessonPlanIdentity
                {
                    LessonTitle = "Ngày gặp lại",
                    Grade = 3,
                    Subject = "Tiếng Việt",
                    LessonPart = "1"
                },
                Schedule = new ScheduleRenderContext
                {
                    PeriodNumber = 2,
                    LessonPart = "1"
                },
                Requirements = new LessonPlanRequirements
                {
                    Competencies = new List<LessonPlanCompetency>
                    {
                        new LessonPlanCompetency { Category = "specific", Description = "Biết   tính   4 +2 = 6" }
                    }
                },
                Activities = new List<LessonPlanActivity>
                {
                    new LessonPlanActivity
                    {
                        Name = "Khởi động",
                        TeacherActions = "\n  Bài giải:\n  4 +2 = 6",
                        StudentActions = "  HS   trả lời   8+2=10"
                    }
                }
            };

            var profile = new TemplateAnalysisProfile
            {
                Mappings = new TemplateMappings
                {
                    ActivityTable = new ActivityTableMapping
                    {
                        TableIndex = 0,
                        HeaderRowIndex = 0,
                        PrototypeRowIndex = 1,
                        ActivityStartRow = 1,
                        ActivityEndRow = 1,
                        TeacherColumn = 0,
                        StudentColumn = 1
                    }
                }
            };

            var editedXml = OoxmlDocumentEditor.EditDocumentXml(sampleDocXml, input, profile);

            Assert.DoesNotMatch(@"w:val=[""'](?:both|distribute)[""']", editedXml);
            Assert.Contains("<w:tab w:val=\"center\" w:pos=\"4700\"/>", editedXml);
            Assert.Contains("<w:tab/>", editedXml);
            Assert.Contains("4 + 2 = 6", editedXml);
            Assert.Contains("8 + 2 = 10", editedXml);
            Assert.Contains("Bước 1: Tính 8 + 2 = 10", editedXml);
            Assert.Contains("Bước 2: 4 + 2 = 6", editedXml);
            Assert.Contains("Hộp chữ: 4 + 2 = 6", editedXml);
            Assert.Contains("<w:br w:type=\"page\"/>", editedXml);

            // Only page breaks allowed; zero soft breaks anywhere
            var allBrTags = Regex.Matches(editedXml, @"<w:br\b[^>]*>");
            Assert.NotEmpty(allBrTags);
            foreach (Match m in allBrTags)
            {
                Assert.Contains("w:type=\"page\"", m.Value, StringComparison.OrdinalIgnoreCase);
            }

            // Every run is 14pt Times New Roman
            var allRuns = Regex.Matches(editedXml, @"<w:r(?:\s[^>]*)?>[\s\S]*?</w:r>");
            Assert.NotEmpty(allRuns);
            foreach (Match r in allRuns)
            {
                Assert.Contains("<w:sz w:val=\"28\"/>", r.Value);
                Assert.Contains("<w:szCs w:val=\"28\"/>", r.Value);
                Assert.Contains("Times New Roman", r.Value);
            }

            // 95 dots exactly on section IV adjustments
            var dotMatches = Regex.Matches(editedXml, @"\.{20,}");
            Assert.Equal(2, dotMatches.Count);
            Assert.Equal(95, dotMatches[0].Value.Length);
            Assert.Equal(95, dotMatches[1].Value.Length);

            // Package wrapped into DOCX passes WordRenderQa.ValidateStrict
            var docxBytes = WrapXmlIntoMinimalDocx(editedXml);
            var qa = WordRenderQa.ValidateStrict(docxBytes);
            Assert.True(qa.Passed);
            Assert.Equal(0, qa.Stats.RemainingJustified);
            Assert.Equal(0, qa.Stats.RemainingSoftBreaks);
            Assert.Equal(0, qa.Stats.RemainingMultiSpaces);
            Assert.Equal(0, qa.Stats.RemainingStickyMath);
            Assert.Equal(0, qa.Stats.Non14ptSizes);
            Assert.Equal(0, qa.Stats.DotLinesOver95);
            Assert.True(qa.Stats.XmlBalanced);
        }

        [Fact]
        public void AllEightRealTemplates_RenderThroughPostProcessDocxBytes_PassWordRenderQaStrict()
        {
            var templatesDir = LocateRepoFolder(Path.Combine("output", "Mau_tung_mon_theo_KHBD_Thu_Trang"));
            var templateFiles = Directory.GetFiles(templatesDir, "*.docx")
                .Where(p => !Path.GetFileName(p).StartsWith("~$", StringComparison.Ordinal))
                .OrderBy(p => p, StringComparer.OrdinalIgnoreCase)
                .ToArray();

            Assert.Equal(8, templateFiles.Length);

            foreach (var tplPath in templateFiles)
            {
                var tplBytes = File.ReadAllBytes(tplPath);
                var profile = WordTemplateAnalyzer.AnalyzeFileProfile(tplPath);
                var subjectGuess = InferSubjectFromTemplateName(Path.GetFileName(tplPath));

                var input = new LessonPlanRenderInput
                {
                    Identity = new LessonPlanIdentity
                    {
                        Subject = subjectGuess,
                        Grade = 3,
                        LessonTitle = "Bài kiểm tra chuẩn hóa OOXML 4 +2 = 6",
                        LessonPart = "T1",
                        LessonNumber = "1"
                    },
                    Schedule = new ScheduleRenderContext
                    {
                        WeekNumber = 12,
                        DayOfWeek = "Thứ Hai",
                        PeriodNumber = 2,
                        Date = "2026-11-23",
                        LessonPart = "T1",
                        LessonNumber = "1"
                    },
                    Requirements = new LessonPlanRequirements
                    {
                        Competencies = new List<LessonPlanCompetency>
                        {
                            new LessonPlanCompetency { Category = "general", Description = "  Giao tiếp   và   hợp tác  " },
                            new LessonPlanCompetency { Category = "specific", Description = "  Biết tính 8+2=10 và 10-4=6  " }
                        },
                        Qualities = new List<string> { "  Chăm chỉ   hoàn thành nhiệm vụ ngày 2026-11-23  " }
                    },
                    Materials = new LessonPlanMaterials
                    {
                        Teacher = new List<string> { "Bảng phụ", "Phiếu bài tập số 1-2" },
                        Students = new List<string> { "Vở ghi", "Bộ đồ dùng" }
                    },
                    Activities = new List<LessonPlanActivity>
                    {
                        new LessonPlanActivity
                        {
                            ActivityNumber = 1,
                            Name = "Khởi động",
                            TeacherActions = "  Bước 1:\n  Tính 4 +2 = 6",
                            StudentActions = "  HS   thảo luận   nhóm đôi"
                        },
                        new LessonPlanActivity
                        {
                            ActivityNumber = 2,
                            Name = "Vận dụng",
                            TeacherActions = "  Hướng dẫn giải bài:\n  8+2=10",
                            StudentActions = "  HS trả lời:\n  10-4=6"
                        }
                    },
                    AdjustmentsAfterLesson = "Điều chỉnh mức độ phù hợp lớp 3A."
                };

                var renderedBytes = TemplateMappingEngine.RenderLessonPlanUsingTemplate(profile, tplBytes, input);
                var qa = WordRenderQa.ValidateStrict(renderedBytes, tplBytes);

                // For templates with placeholder student cells across all phases, also verify full plan content presence.
                if (!Path.GetFileName(tplPath).Contains("03_Tieng_Viet_TC", StringComparison.OrdinalIgnoreCase))
                {
                    qa = WordRenderQa.ValidateStrict(renderedBytes, tplBytes, input);
                }
                else
                {
                    // 03_Tieng_Viet_TC intentionally uses static text ("- HS thực hiện", "- HS chia sẻ.") in warmup/wrapup student columns.
                    // Pass Luyện tập activity to verify student placeholder replacement too.
                    var tvTcInput = new LessonPlanRenderInput
                    {
                        Identity = input.Identity,
                        Schedule = input.Schedule,
                        Requirements = input.Requirements,
                        Materials = input.Materials,
                        AdjustmentsAfterLesson = input.AdjustmentsAfterLesson,
                        Activities = new List<LessonPlanActivity>
                        {
                            new LessonPlanActivity
                            {
                                ActivityNumber = 1,
                                Name = "Luyện tập",
                                TeacherActions = "  Bước 1:\n  Tính 4 +2 = 6",
                                StudentActions = "  HS thảo luận nhóm đôi"
                            }
                        }
                    };
                    var tvTcRendered = TemplateMappingEngine.RenderLessonPlanUsingTemplate(profile, tplBytes, tvTcInput);
                    qa = WordRenderQa.ValidateStrict(tvTcRendered, tplBytes, tvTcInput);
                }

                Assert.True(qa.Passed, $"Template {Path.GetFileName(tplPath)} failed QA: {string.Join("; ", qa.Errors)}");
                Assert.Equal(0, qa.Stats.RemainingJustified);
                Assert.Equal(0, qa.Stats.RemainingSoftBreaks);
                Assert.Equal(0, qa.Stats.RemainingMultiSpaces);
                Assert.Equal(0, qa.Stats.RemainingStickyMath);
                Assert.Equal(0, qa.Stats.Non14ptSizes);
                Assert.Equal(0, qa.Stats.DotLinesOver95);
                Assert.True(qa.Stats.XmlBalanced);
                Assert.Equal(qa.Stats.OriginalPartsCount - 1, qa.Stats.UntouchedPartsVerified);
            }
        }

        [Fact]
        public void WeekExporterV2_SpecialistHeaders_SummaryDocx_And_ZipValidation_PassStrictChecks()
        {
            var profile = new TeachingProfileV2
            {
                SchoolName = "Trường Tiểu học Lê Văn Tám",
                TeacherName = "Nguyễn Thị Huệ",
                ClassName = "3A",
                Grade = 3,
                SchoolYear = "2026-2027",
                SpecialistTeachers = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
                {
                    ["Thư viện"] = "Hằng",
                    ["Âm nhạc"] = "ĐC Giang"
                }
            };

            // 1. Mapped specialist with automatic ĐC prefix + 2-line centered layout passing WordRenderQa
            var spec1 = WeekExporterV2.CreateSpecialistHeaderDocxBytes(
                new WeekRunItemRecord { OriginalSubject = "Thư viện", CanonicalSubject = "Thư viện", SchedulePeriod = 2 },
                profile);
            var qaSpec1 = WordRenderQa.ValidateStrict(spec1);
            Assert.True(qaSpec1.Passed);

            using (var ms1 = new MemoryStream(spec1))
            using (var word1 = WordprocessingDocument.Open(ms1, false))
            {
                var docXml = word1.MainDocumentPart!.Document!.OuterXml;
                Assert.Contains("TIẾT 2:", docXml);
                Assert.Contains("THƯ VIỆN", docXml);
                Assert.Contains("(ĐC Hằng soạn giảng)", docXml);
                Assert.Contains("w:val=\"center\" w:pos=\"4700\"", docXml, StringComparison.OrdinalIgnoreCase);
                Assert.DoesNotContain("<w:i />", docXml);
                Assert.DoesNotContain("<w:i/>", docXml);
            }

            // 2. Fallback regex extraction from schedule adjustment / title
            var spec2 = WeekExporterV2.CreateSpecialistHeaderDocxBytes(
                new WeekRunItemRecord { OriginalSubject = "Tiếng Anh", CanonicalSubject = "Tiếng Anh", SchedulePeriod = 5 },
                profile,
                scheduleLessonTitle: "Unit 4 (ĐC Hoài dạy)",
                scheduleAdjustment: null);
            var qaSpec2 = WordRenderQa.ValidateStrict(spec2);
            Assert.True(qaSpec2.Passed);
            using (var ms2 = new MemoryStream(spec2))
            using (var word2 = WordprocessingDocument.Open(ms2, false))
            {
                Assert.Contains("(ĐC Hoài soạn giảng)", word2.MainDocumentPart!.Document!.Body!.InnerText);
            }

            // 3. Fallback "ĐC GVBM" when completely unmapped
            var spec3 = WeekExporterV2.CreateSpecialistHeaderDocxBytes(
                new WeekRunItemRecord { OriginalSubject = "Tin học", CanonicalSubject = "Tin học", SchedulePeriod = 7 },
                profile);
            using (var ms3 = new MemoryStream(spec3))
            using (var word3 = WordprocessingDocument.Open(ms3, false))
            {
                Assert.Contains("(ĐC GVBM soạn giảng)", word3.MainDocumentPart!.Document!.Body!.InnerText);
            }

            // 4. Summary DOCX passes WordRenderQa cleanly (0 multi-spaces, 14pt, balanced XML)
            var run = new WeekRunRecord { Id = "run-1", WeekNumber = 12 };
            var items = new List<WeekRunItemRecord>
            {
                new WeekRunItemRecord
                {
                    Id = "it-1",
                    DayOfWeek = "Thứ Hai",
                    SchedulePeriod = 1,
                    CanonicalSubject = "Toán",
                    LessonTitle = "Mi-li-mét",
                    LessonPart = "T2",
                    Status = WeekRunItemStatuses.Completed
                },
                new WeekRunItemRecord
                {
                    Id = "it-2",
                    DayOfWeek = "Thứ Hai",
                    SchedulePeriod = 2,
                    CanonicalSubject = "Thư viện",
                    LessonTitle = "Đọc cặp đôi",
                    Status = WeekRunItemStatuses.Skipped
                }
            };
            var summaryBytes = WeekExporterV2.BuildWeekSummaryDocxBytes(run, items, profile);
            var qaSummary = WordRenderQa.ValidateStrict(summaryBytes);
            Assert.True(qaSummary.Passed, string.Join("; ", qaSummary.Errors));
            Assert.Equal(0, qaSummary.Stats.RemainingMultiSpaces);
            Assert.Equal(0, qaSummary.Stats.Non14ptSizes);

            // 5. ZIP validator rejects Zip Slip, forbidden .env, missing MANIFEST.json, and accepts clean export
            var goodZipPath = Path.Combine(_sandboxRoot, "good.zip");
            using (var z = ZipFile.Open(goodZipPath, ZipArchiveMode.Create))
            {
                WriteZipEntry(z, "Giao_an_Tuan_12/Tong_hop_tuan_12.docx", summaryBytes);
                WriteZipEntry(z, "MANIFEST.json", Encoding.UTF8.GetBytes("{\"stats\":{\"total\":2,\"completed\":1,\"skipped\":1},\"items\":[{\"zipEntry\":\"Giao_an_Tuan_12/Tong_hop_tuan_12.docx\"}]}"));
            }
            var goodZipRes = WeekExporterV2.ValidateWeekExportZip(File.ReadAllBytes(goodZipPath), new WeekExportExpectedManifest
            {
                ExpectedTotalItems = 2,
                ExpectedDocxCount = 1,
                StrictEntries = true,
                AdditionalAllowedEntries = { "Giao_an_Tuan_12/Tong_hop_tuan_12.docx" }
            });
            Assert.True(goodZipRes.Passed, string.Join("; ", goodZipRes.Errors));

            var evilZipPath = Path.Combine(_sandboxRoot, "evil.zip");
            using (var z = ZipFile.Open(evilZipPath, ZipArchiveMode.Create))
            {
                WriteZipEntry(z, "../escape.docx", summaryBytes);
                WriteZipEntry(z, ".env", Encoding.UTF8.GetBytes("SECRET=1"));
            }
            var evilZipRes = WeekExporterV2.ValidateWeekExportZip(File.ReadAllBytes(evilZipPath));
            Assert.False(evilZipRes.Passed);
            Assert.Contains(evilZipRes.Errors, e => e.Contains("UNSAFE_ZIP_ENTRY", StringComparison.Ordinal));
            Assert.Contains(evilZipRes.Errors, e => e.Contains("FORBIDDEN_FILE_IN_ZIP", StringComparison.Ordinal));
            Assert.Contains(evilZipRes.Errors, e => e.Contains("MANIFEST_MISSING", StringComparison.Ordinal));
        }

        [Fact]
        public async Task SandboxCopy_TeacherDb_Week12And13_PassesWordRenderQaAndZipValidation()
        {
            var localTeacherRoot = Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                "OfficeGemini",
                "Teacher");
            var liveDbPath = Path.Combine(localTeacherRoot, "db", "teacher.db");
            var liveSchedulesDir = Path.Combine(localTeacherRoot, "schedules");
            var liveTemplatesDir = Path.Combine(localTeacherRoot, "templates");

            Assert.True(File.Exists(liveDbPath), $"Expected local teacher.db at {liveDbPath}");
            var liveDbModifiedBefore = File.GetLastWriteTimeUtc(liveDbPath);
            var liveDbHashBefore = TeacherStorage.ComputeSha256Hex(ReadAllBytesShared(liveDbPath));

            // 1. Copy teacher.db (via shared-read handle in case Word/VS holds a lock) and assets strictly into isolated %TEMP% sandbox
            var sandboxStorage = new TeacherStorage(_sandboxRoot);
            CopyFileShared(liveDbPath, sandboxStorage.Paths.DbFile);
            CopyDirectoryRecursive(liveTemplatesDir, sandboxStorage.Paths.Templates);
            CopyDirectoryRecursive(liveSchedulesDir, sandboxStorage.Paths.Schedules);

            // Rebase subject_templates file paths inside the sandbox DB copy so they resolve inside _sandboxRoot
            using (var conn = new SqliteConnection(new SqliteConnectionStringBuilder { DataSource = sandboxStorage.Paths.DbFile, Pooling = false }.ToString()))
            {
                conn.Open();
                using var sel = conn.CreateCommand();
                sel.CommandText = "SELECT id, docx_path FROM subject_templates";
                var updates = new List<(string Id, string NewPath)>();
                using (var reader = sel.ExecuteReader())
                {
                    while (reader.Read())
                    {
                        var id = reader.GetString(0);
                        var oldPath = reader.IsDBNull(1) ? string.Empty : reader.GetString(1);
                        if (oldPath.StartsWith(liveTemplatesDir, StringComparison.OrdinalIgnoreCase))
                        {
                            var rel = oldPath.Substring(liveTemplatesDir.Length).TrimStart('\\', '/');
                            var rebased = Path.Combine(sandboxStorage.Paths.Templates, rel);
                            if (File.Exists(rebased))
                            {
                                updates.Add((id, rebased));
                            }
                        }
                    }
                }
                foreach (var u in updates)
                {
                    using var upd = conn.CreateCommand();
                    upd.CommandText = "UPDATE subject_templates SET docx_path = @p WHERE id = @id";
                    upd.Parameters.AddWithValue("@p", u.NewPath);
                    upd.Parameters.AddWithValue("@id", u.Id);
                    upd.ExecuteNonQuery();
                }
            }

            using var db = new TeacherDbContext(sandboxStorage.Paths.DbFile, sandboxStorage);
            var aiCalls = 0;
            var aiClient = new DelegateLessonAiClient((prompt, sys, _, _) =>
            {
                var idx = Interlocked.Increment(ref aiCalls);
                return Task.FromResult(BuildSchemaValidMockPlanJson(prompt, idx));
            });

            var orchestrator = new WeekRunOrchestrator(db, sandboxStorage, aiClient);
            var profile = db.GetTeachingProfileV2() ?? new TeachingProfileV2
            {
                Grade = 3,
                ClassName = "3A",
                TeacherName = "Giáo viên",
                DefaultBookSeriesId = "ket-noi-tri-thuc"
            };

            // Collect real Week 12 & Week 13 schedule files copied into sandbox
            var weekScheduleFiles = Directory.GetFiles(sandboxStorage.Paths.Schedules, "*.docx", SearchOption.TopDirectoryOnly)
                .Where(p => p.IndexOf("TUẦN 12", StringComparison.OrdinalIgnoreCase) >= 0 ||
                            p.IndexOf("TUẦN 13", StringComparison.OrdinalIgnoreCase) >= 0)
                .OrderBy(p => p, StringComparer.OrdinalIgnoreCase)
                .ToArray();

            Assert.NotEmpty(weekScheduleFiles);

            foreach (var schedFile in weekScheduleFiles)
            {
                var schedBytes = File.ReadAllBytes(schedFile);
                var startResult = await orchestrator.StartWeekRunAsync(new WeekRunRequest
                {
                    FileBytes = schedBytes,
                    FileName = Path.GetFileName(schedFile),
                    Profile = profile,
                    UseSavedProfileFromDb = true,
                    ForceNew = true,
                    Options = new WeekRunOptions { SkipDiskExport = false },
                    IdempotencyKey = "phase5-audit-" + Path.GetFileNameWithoutExtension(schedFile) + "-" + Guid.NewGuid().ToString("N")
                });

                var completed = startResult;
                var round = 0;
                while (string.Equals(completed.Status, WeekRunStatuses.AwaitingDecisions, StringComparison.OrdinalIgnoreCase) && round++ < 4)
                {
                    var decisions = (completed.Preflight?.BlockingIssues ?? new List<PreflightIssue>())
                        .Select(issue => new WeekRunDecisionInput
                        {
                            IssueId = issue.Id,
                            ItemId = issue.ItemId,
                            DecisionType = string.IsNullOrWhiteSpace(issue.ItemId) ? "set_grade_and_series" : "continue_without_source",
                            Action = string.IsNullOrWhiteSpace(issue.ItemId) ? "set_grade_and_series" : "continue_without_source",
                            SourceMode = string.IsNullOrWhiteSpace(issue.ItemId) ? null : "manual_only",
                            Grade = profile.Grade ?? 3,
                            BookSeriesId = string.IsNullOrWhiteSpace(profile.DefaultBookSeriesId) ? "ket-noi-tri-thuc" : profile.DefaultBookSeriesId,
                            Volume = profile.TextbookVolume > 0 ? profile.TextbookVolume : 1,
                            ApplyToAllSubjects = true,
                            ClassName = profile.ClassName ?? "3A",
                            SaveToProfile = true
                        })
                        .ToList();

                    if (decisions.Count == 0)
                    {
                        foreach (var awaitingItem in completed.Items.Where(i => string.Equals(i.Status, WeekRunItemStatuses.AwaitingDecisions, StringComparison.OrdinalIgnoreCase)))
                        {
                            decisions.Add(new WeekRunDecisionInput
                            {
                                ItemId = awaitingItem.Id,
                                Action = "continue_without_source",
                                DecisionType = "continue_without_source",
                                SourceMode = "manual_only"
                            });
                        }
                    }

                    Assert.NotEmpty(decisions);
                    completed = await orchestrator.SubmitDecisionsAsync(
                        completed.Run.Id,
                        decisions,
                        expectedRevision: completed.Revision);
                }

                Assert.Equal(WeekRunStatuses.Completed, completed.Status);
                Assert.False(string.IsNullOrWhiteSpace(completed.ExportZipPath));
                Assert.True(File.Exists(completed.ExportZipPath!));
                Assert.True(TeacherUtils.IsPathInside(sandboxStorage.Paths.WeekExports, completed.ExportZipPath!));

                // Strictly validate ZIP structure, MANIFEST.json, and all embedded DOCX entries
                var zipValidation = WeekExporterV2.ValidateWeekExportZip(File.ReadAllBytes(completed.ExportZipPath!));
                Assert.True(zipValidation.Passed, $"{Path.GetFileName(schedFile)} ZIP failed: {string.Join("; ", zipValidation.Errors)}");

                using (var zip = ZipFile.OpenRead(completed.ExportZipPath!))
                {
                    var docxEntries = zip.Entries
                        .Where(e => e.FullName.EndsWith(".docx", StringComparison.OrdinalIgnoreCase))
                        .ToList();
                    Assert.NotEmpty(docxEntries);

                    foreach (var entry in docxEntries)
                    {
                        using var es = entry.Open();
                        using var ms = new MemoryStream();
                        es.CopyTo(ms);
                        var entryBytes = ms.ToArray();

                        var qa = WordRenderQa.ValidateStrict(entryBytes);
                        Assert.True(qa.Passed, $"ZIP entry '{entry.FullName}' failed QA: {string.Join("; ", qa.Errors)}");
                        Assert.Equal(0, qa.Stats.RemainingJustified);
                        Assert.Equal(0, qa.Stats.RemainingSoftBreaks);
                        Assert.Equal(0, qa.Stats.RemainingMultiSpaces);
                        Assert.Equal(0, qa.Stats.RemainingStickyMath);
                        Assert.Equal(0, qa.Stats.Non14ptSizes);
                        Assert.Equal(0, qa.Stats.DotLinesOver95);
                        Assert.True(qa.Stats.XmlBalanced);
                    }
                }

                // Also verify every skipped specialist item generates a QA-clean 2-line specialist header DOCX
                var skippedSpecialistItems = completed.Items
                    .Where(i => string.Equals(i.Status, WeekRunItemStatuses.Skipped, StringComparison.OrdinalIgnoreCase))
                    .ToList();
                foreach (var specItem in skippedSpecialistItems)
                {
                    var specBytes = WeekExporterV2.CreateSpecialistHeaderDocxBytes(specItem, profile);
                    var specQa = WordRenderQa.ValidateStrict(specBytes);
                    Assert.True(specQa.Passed, $"Specialist header '{specItem.CanonicalSubject}' failed QA: {string.Join("; ", specQa.Errors)}");
                }
            }

            // Confirm live AppData teacher.db was NEVER touched
            Assert.Equal(liveDbModifiedBefore, File.GetLastWriteTimeUtc(liveDbPath));
            Assert.Equal(liveDbHashBefore, TeacherStorage.ComputeSha256Hex(ReadAllBytesShared(liveDbPath)));
        }

        private static byte[] ReadAllBytesShared(string path)
        {
            using var fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
            using var ms = new MemoryStream();
            fs.CopyTo(ms);
            return ms.ToArray();
        }

        private static void CopyFileShared(string sourcePath, string targetPath)
        {
            var dir = Path.GetDirectoryName(targetPath);
            if (!string.IsNullOrWhiteSpace(dir))
            {
                Directory.CreateDirectory(dir);
            }
            using var src = new FileStream(sourcePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
            using var dst = new FileStream(targetPath, FileMode.Create, FileAccess.Write, FileShare.None);
            src.CopyTo(dst);
        }

        private static byte[] WrapXmlIntoMinimalDocx(string documentXml)
        {
            using var ms = new MemoryStream();
            using (var zip = new ZipArchive(ms, ZipArchiveMode.Create, leaveOpen: true))
            {
                WriteZipEntry(zip, "[Content_Types].xml", Encoding.UTF8.GetBytes(
                    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                    "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">" +
                    "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>" +
                    "<Default Extension=\"xml\" ContentType=\"application/xml\"/>" +
                    "<Override PartName=\"/word/document.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml\"/>" +
                    "</Types>"));
                WriteZipEntry(zip, "_rels/.rels", Encoding.UTF8.GetBytes(
                    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                    "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
                    "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"word/document.xml\"/>" +
                    "</Relationships>"));
                WriteZipEntry(zip, "word/document.xml", Encoding.UTF8.GetBytes(documentXml));
            }
            return ms.ToArray();
        }

        private static void WriteZipEntry(ZipArchive zip, string entryName, byte[] data)
        {
            var entry = zip.CreateEntry(entryName, CompressionLevel.Optimal);
            using var s = entry.Open();
            s.Write(data, 0, data.Length);
        }

        private static void CopyDirectoryRecursive(string sourceDir, string targetDir)
        {
            if (!Directory.Exists(sourceDir)) return;
            Directory.CreateDirectory(targetDir);
            foreach (var file in Directory.GetFiles(sourceDir))
            {
                File.Copy(file, Path.Combine(targetDir, Path.GetFileName(file)), overwrite: true);
            }
            foreach (var sub in Directory.GetDirectories(sourceDir))
            {
                CopyDirectoryRecursive(sub, Path.Combine(targetDir, Path.GetFileName(sub)));
            }
        }

        private static string LocateRepoFolder(string relativePath)
        {
            var dir = AppContext.BaseDirectory;
            for (var i = 0; i < 8; i++)
            {
                var candidate = Path.Combine(dir, relativePath);
                if (Directory.Exists(candidate))
                {
                    return candidate;
                }
                var parent = Directory.GetParent(dir);
                if (parent == null) break;
                dir = parent.FullName;
            }
            throw new DirectoryNotFoundException($"Could not locate folder: {relativePath}");
        }

        private static string InferSubjectFromTemplateName(string fileName)
        {
            var lower = fileName.ToLowerInvariant();
            if (lower.Contains("tieng_viet_tc")) return "Tiếng Việt (Tăng cường)";
            if (lower.Contains("tieng_viet")) return "Tiếng Việt";
            if (lower.Contains("toan_tc")) return "Toán (Tăng cường)";
            if (lower.Contains("toan")) return "Toán";
            if (lower.Contains("tu_nhien")) return "Tự nhiên và Xã hội";
            if (lower.Contains("hoat_dong")) return "Hoạt động trải nghiệm";
            if (lower.Contains("cong_nghe")) return "Công nghệ";
            if (lower.Contains("dao_duc")) return "Đạo đức";
            return "Tiếng Việt";
        }

        private static string BuildSchemaValidMockPlanJson(string prompt, int callIndex)
        {
            var mSubj = Regex.Match(prompt ?? string.Empty, @"(?im)(?:Môn(?:\s+học|\s+dạy)?)\*{0,2}\s*:\s*([^\r\n|;]+)");
            var mTitle = Regex.Match(prompt ?? string.Empty, @"(?im)(?:Tên\s+bài(?:\s+học|\s+dạy)?|Bài\s+học)\*{0,2}\s*:\s*([^\r\n|;]+)");
            var subject = mSubj.Success ? mSubj.Groups[1].Value.Trim('*', ' ', '\t') : "Tiếng Việt";
            var title = mTitle.Success ? mTitle.Groups[1].Value.Trim('*', ' ', '\t') : $"Bài học số {callIndex}";
            var isPartTwo = (prompt ?? string.Empty).IndexOf("Tóm tắt các tiết trước", StringComparison.OrdinalIgnoreCase) >= 0 ||
                            Regex.IsMatch(prompt ?? string.Empty, @"(?i)(?:Phần|Tiết|LessonPart)\*{0,2}\s*[:\-]?\s*T2\b");
            var lessonPart = isPartTwo ? "T2" : "T1";
            var tag = isPartTwo ? $"phaseTwo{callIndex}" : $"phaseOne{callIndex}";

            var payload = new
            {
                subject,
                grade = 3,
                bookSeriesId = "ket-noi-tri-thuc",
                lessonTitle = title,
                lessonPart,
                objectives = new
                {
                    generalCompetencies = new[] { $"Giao tiếp hợp tác nhóm đôi cho {title} ({tag})." },
                    specificCompetencies = new[] { $"Thực hành đúng yêu cầu trọng tâm bài {title} ({tag})." },
                    qualities = new[] { $"Chăm chỉ hoàn thành nhiệm vụ học tập {tag}." },
                    differentiation = new
                    {
                        strugglingStudents = $"Gợi ý từng bước bằng thẻ từ khóa {tag}.",
                        advancedStudents = $"Mở rộng liên hệ thực tế lớp học {tag}."
                    }
                },
                materials = new
                {
                    teacher = new[] { $"Bảng phụ {tag}", "Phiếu nhiệm vụ" },
                    students = new[] { "Vở ghi", "Bảng con" }
                },
                activities = new object[]
                {
                    new
                    {
                        id = "ACT-1",
                        title = $"Khởi động chặng {callIndex}",
                        phase = "Khởi động",
                        durationMinutes = 5,
                        objective = $"Khơi gợi hứng thú bài {title}",
                        objectiveIds = new[] { "OBJ-1" },
                        organization = "Cả lớp",
                        teacherActions = $"Đưa tình huống mở đầu 4 + 2 = 6 cho lớp thảo luận ({tag}).",
                        studentActions = $"HS quan sát tranh và ghi nhanh ra bảng con ({tag}).",
                        questions = new[] { $"Ở lượt {callIndex}, em nhận xét gì về tình huống?" },
                        product = $"Câu trả lời mở đầu {tag}.",
                        assessment = $"Quan sát phản hồi cả lớp {tag}.",
                        differentiationActions = $"Hỗ trợ trực tiếp nhóm bàn đầu {tag}."
                    },
                    new
                    {
                        id = "ACT-2",
                        title = $"Khám phá kiến thức {callIndex}",
                        phase = "Hình thành kiến thức mới",
                        durationMinutes = 12,
                        objective = $"Nắm chắc kiến thức chính bài {title}",
                        objectiveIds = new[] { "OBJ-1" },
                        organization = "Nhóm đôi",
                        teacherActions = $"Tổ chức thảo luận cặp đôi tính 8 + 2 = 10 trên phiếu {tag}.",
                        studentActions = $"Các cặp trao đổi và thống nhất kết quả 10 - 4 = 6 ({tag}).",
                        questions = new[] { $"Cách thực hiện phép tính ở chặng {callIndex} như thế nào?" },
                        product = $"Phiếu học tập hoàn thiện {tag}.",
                        assessment = $"Kiểm tra chéo giữa hai cặp {tag}.",
                        differentiationActions = $"Thêm câu hỏi mở rộng cho cặp hoàn thành sớm {tag}."
                    },
                    new
                    {
                        id = "ACT-3",
                        title = $"Luyện tập thực hành {callIndex}",
                        phase = "Luyện tập",
                        durationMinutes = 10,
                        objective = $"Củng cố kỹ năng qua bài tập {callIndex}",
                        objectiveIds = new[] { "OBJ-1" },
                        organization = "Cá nhân",
                        teacherActions = $"Giao bài thực hành mẫu số {callIndex} trên phiếu cá nhân.",
                        studentActions = $"HS tự làm bài và đối chiếu kết quả với bạn bên cạnh ({tag}).",
                        questions = new[] { $"Bước nào quan trọng nhất khi làm bài {callIndex}?" },
                        product = $"Bài làm cá nhân chuẩn xác {tag}.",
                        assessment = $"Chấm chữa nhanh 3 vở ngẫu nhiên {tag}.",
                        differentiationActions = $"Hướng dẫn lại từng bước cho em còn chậm {tag}."
                    },
                    new
                    {
                        id = "ACT-4",
                        title = $"Vận dụng trải nghiệm {callIndex}",
                        phase = "Vận dụng",
                        durationMinutes = 8,
                        objective = $"Vận dụng nội dung bài {title} vào đời sống",
                        objectiveIds = new[] { "OBJ-1" },
                        organization = "Cả lớp",
                        teacherActions = $"Nêu tình huống gia đình liên quan bài {title} ({tag}).",
                        studentActions = $"HS chia sẻ cách ứng dụng ngay tại nhà ({tag}).",
                        questions = new[] { $"Em sẽ áp dụng điều gì từ bài {title} hôm nay?" },
                        product = $"Thông điệp thực hành {tag}.",
                        assessment = $"Tuyên dương tinh thần tích cực {tag}.",
                        differentiationActions = $"Khuyến khích chia sẻ thêm ví dụ sáng tạo {tag}."
                    }
                },
                postLessonAdjustment = $"Theo dõi mức độ nắm bài của lớp ở chặng {callIndex}."
            };

            return JsonSerializer.Serialize(payload);
        }
    }
}
