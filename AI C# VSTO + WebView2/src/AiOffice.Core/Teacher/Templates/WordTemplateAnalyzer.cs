using System;
using System.IO;
using System.Linq;

namespace AiOffice.Core.Teacher.Templates
{
    /// <summary>
    /// Orchestrates Word (.docx) template inspection, structural detection, semantic slot mapping,
    /// QA validation, and staleness detection. Exact C# port of wordTemplateAnalyzer.js.
    /// </summary>
    public static class WordTemplateAnalyzer
    {
        public const string Version = TemplateConstants.AnalyzerVersion;
        public const string SchemaVersion = TemplateConstants.SchemaVersion;

        public static TemplateStalenessResult IsTemplateAnalysisStale(
            WordTemplateAnalysis? existingAnalysis,
            byte[]? currentBuffer,
            bool fileMissing = false)
        {
            if (existingAnalysis?.Template == null || string.IsNullOrWhiteSpace(existingAnalysis.Template.FileHash))
            {
                return new TemplateStalenessResult { IsStale = true, Reason = "TEMPLATE_ANALYSIS_MISSING" };
            }

            return CheckStalenessCore(
                existingAnalysis.Template.FileHash,
                existingAnalysis.AnalyzerVersion,
                currentBuffer,
                fileMissing);
        }

        public static TemplateStalenessResult IsTemplateAnalysisStale(
            TemplateAnalysisProfile? existingProfile,
            byte[]? currentBuffer,
            bool fileMissing = false)
        {
            if (existingProfile == null || string.IsNullOrWhiteSpace(existingProfile.FileHash))
            {
                return new TemplateStalenessResult { IsStale = true, Reason = "TEMPLATE_ANALYSIS_MISSING" };
            }

            return CheckStalenessCore(
                existingProfile.FileHash,
                existingProfile.AnalyzerVersion,
                currentBuffer,
                fileMissing);
        }

        private static TemplateStalenessResult CheckStalenessCore(
            string existingFileHash,
            string? analysisVersion,
            byte[]? currentBuffer,
            bool fileMissing)
        {
            if (fileMissing || currentBuffer == null)
            {
                return new TemplateStalenessResult { IsStale = true, Reason = "TEMPLATE_FILE_MISSING" };
            }

            if (currentBuffer.Length == 0)
            {
                return new TemplateStalenessResult { IsStale = true, Reason = "CURRENT_BUFFER_INVALID" };
            }

            var currentHash = DocxPackageReader.ComputeBufferHash(currentBuffer);
            if (!string.Equals(existingFileHash, currentHash, StringComparison.OrdinalIgnoreCase))
            {
                return new TemplateStalenessResult
                {
                    IsStale = true,
                    Reason = "TEMPLATE_ANALYSIS_STALE",
                    ExistingFileHash = existingFileHash,
                    CurrentFileHash = currentHash
                };
            }

            if (!string.Equals(analysisVersion, Version, StringComparison.Ordinal))
            {
                return new TemplateStalenessResult
                {
                    IsStale = true,
                    Reason = "ANALYZER_VERSION_CHANGED",
                    AnalysisVersion = analysisVersion,
                    CurrentVersion = Version
                };
            }

            return new TemplateStalenessResult { IsStale = false, Reason = null };
        }

        public static WordTemplateAnalysis AnalyzeFile(string docxPath, TemplateAnalyzeOptions? options = null)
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
            var opts = options ?? new TemplateAnalyzeOptions();
            if (string.IsNullOrWhiteSpace(opts.Filename))
            {
                opts.Filename = Path.GetFileName(docxPath);
            }
            return Analyze(bytes, opts);
        }

        public static TemplateAnalysisProfile AnalyzeFileProfile(string docxPath, TemplateAnalyzeOptions? options = null)
        {
            return AnalyzeFile(docxPath, options).ToProfile();
        }

        public static TemplateAnalysisProfile AnalyzeProfile(byte[]? buffer, TemplateAnalyzeOptions? options = null)
        {
            return Analyze(buffer, options).ToProfile();
        }

        public static WordTemplateAnalysis Analyze(byte[]? buffer, TemplateAnalyzeOptions? options = null)
        {
            if (buffer == null || buffer.Length == 0)
            {
                throw new DocxPackageException("INVALID_DOCX", "Tệp Word (.docx) không hợp lệ hoặc không có dữ liệu buffer.");
            }

            var preHash = DocxPackageReader.ComputeBufferHash(buffer);

            // 1. Read package
            var pkg = DocxPackageReader.ReadPackage(buffer, options);

            // 2. Detect structure
            var structure = TemplateStructureDetector.DetectStructure(pkg);

            // 3. Map components
            var mapped = TemplateMappingEngine.MapTemplateComponents(structure, options?.ManualOverrides);

            // 4. QA validation
            var qa = TemplateAnalyzerQa.Validate(structure, mapped, mapped.LayoutMode);

            // 5. Post-analysis immutability check
            var postHash = DocxPackageReader.ComputeBufferHash(buffer);
            if (!string.Equals(preHash, postHash, StringComparison.Ordinal))
            {
                throw new DocxPackageException(
                    "BUFFER_MUTATION_ERROR",
                    "Lỗi vi phạm bất biến hệ thống: buffer tệp gốc đã bị chỉnh sửa trong quá trình phân tích.");
            }

            var templateInfo = new TemplateFileInfo
            {
                TemplateId = options?.TemplateId,
                Filename = options?.Filename,
                FileHash = pkg.FileHash,
                FileSizeBytes = pkg.FileSizeBytes
            };

            var profile = TemplateMappingEngine.BuildAnalysisProfile(structure, mapped, qa, templateInfo);

            return new WordTemplateAnalysis
            {
                SchemaVersion = SchemaVersion,
                AnalyzerVersion = Version,
                Template = templateInfo,
                Document = structure.Document,
                Headers = structure.DetailedHeaders,
                Footers = structure.DetailedFooters,
                Themes = pkg.Themes.Select(t => new NamedPartRef { Name = t.Name }).ToList(),
                Media = pkg.Media,
                Headings = structure.Headings,
                ActivitySubheadings = structure.ActivitySubheadings,
                Paragraphs = structure.Paragraphs,
                OrderedBlocks = structure.OrderedBlocks,
                Tables = structure.Tables,
                DetectedSections = structure.DetectedSections,
                DetectedTags = structure.DetectedTags,
                Placeholders = structure.Placeholders,
                LayoutMode = mapped.LayoutMode,
                HeaderMetadata = structure.HeaderMetadata,
                Typography = structure.Typography,
                ActivityTableSchema = mapped.ActivityTableSchema ?? mapped.Mappings.ActivityTable,
                Mappings = mapped.Mappings,
                Confidence = mapped.Confidence,
                ScoredTables = mapped.ScoredTables,
                Warnings = qa.Warnings,
                FatalErrors = qa.FatalErrors,
                NeedsReview = qa.NeedsReview,
                CoverageScore = qa.CoverageScore,
                FoundSections = qa.FoundSections,
                MissingSections = qa.MissingSections,
                AnalyzedAt = DateTime.UtcNow.ToString("O"),
                Profile = profile
            };
        }

        public static DocxPackageInventory InventoryDocxPackage(byte[]? buffer, DocxReadOptions? options = null)
        {
            return DocxPackageReader.InventoryPackage(buffer, options);
        }

        public static string ComputeBufferHash(byte[] buffer)
        {
            return DocxPackageReader.ComputeBufferHash(buffer);
        }
    }
}
