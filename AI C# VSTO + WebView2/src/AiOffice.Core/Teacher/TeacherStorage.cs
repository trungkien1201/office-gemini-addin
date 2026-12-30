using System;
using System.IO;
using System.Security.Cryptography;

namespace AiOffice.Core.Teacher
{
    public sealed class TeacherStoragePaths
    {
        public string Root { get; }
        public string Db { get; }
        public string DbFile { get; }
        public string Sources { get; }
        public string Pages { get; }
        public string Artifacts { get; }
        public string Templates { get; }
        public string Images { get; }
        public string Temp { get; }
        public string Textbooks { get; }
        public string Schedules { get; }
        public string LessonPlans { get; }
        public string WeekExports { get; }

        public TeacherStoragePaths(string root)
        {
            Root = Path.GetFullPath(root);
            Db = Path.Combine(Root, "db");
            DbFile = Path.Combine(Db, "teacher.db");
            Sources = Path.Combine(Root, "sources");
            Pages = Path.Combine(Root, "pages");
            Artifacts = Path.Combine(Root, "artifacts");
            Templates = Path.Combine(Root, "templates");
            Images = Path.Combine(Root, "images");
            Temp = Path.Combine(Root, "temp");
            Textbooks = Path.Combine(Root, "textbooks");
            Schedules = Path.Combine(Root, "schedules");
            LessonPlans = Path.Combine(Root, "lesson-plans");
            WeekExports = Path.Combine(Root, "week-exports");
        }
    }

    /// <summary>
    /// Manages %LOCALAPPDATA%\OfficeGemini\Teacher directory tree and safe upload/path operations.
    /// Supports custom root or OFFICE_GEMINI_TEACHER_DIR env var for sandboxed tests.
    /// </summary>
    public sealed class TeacherStorage
    {
        public const string EnvTeacherDir = "OFFICE_GEMINI_TEACHER_DIR";

        public TeacherStoragePaths Paths { get; }

        public string BaseDir => Paths.Root;

        public TeacherStorage(string? customRoot = null)
        {
            var resolved = !string.IsNullOrWhiteSpace(customRoot)
                ? customRoot!.Trim()
                : GetDefaultStorageRoot();
            Paths = new TeacherStoragePaths(resolved);
            EnsureDirectories();
        }

        public static string GetDefaultStorageRoot()
        {
            var envDir = Environment.GetEnvironmentVariable(EnvTeacherDir);
            if (!string.IsNullOrWhiteSpace(envDir))
            {
                return envDir!.Trim();
            }

            var localAppData = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
            if (!string.IsNullOrWhiteSpace(localAppData))
            {
                return Path.Combine(localAppData, "OfficeGemini", "Teacher");
            }

            var home = Environment.GetFolderPath(Environment.SpecialFolder.UserProfile);
            return Path.Combine(home, ".officegemini", "teacher");
        }

        public void EnsureDirectories()
        {
            Directory.CreateDirectory(Paths.Root);
            Directory.CreateDirectory(Paths.Db);
            Directory.CreateDirectory(Paths.Sources);
            Directory.CreateDirectory(Paths.Pages);
            Directory.CreateDirectory(Paths.Artifacts);
            Directory.CreateDirectory(Paths.Templates);
            Directory.CreateDirectory(Paths.Images);
            Directory.CreateDirectory(Paths.Temp);
            Directory.CreateDirectory(Paths.Textbooks);
            Directory.CreateDirectory(Paths.Schedules);
            Directory.CreateDirectory(Paths.LessonPlans);
            Directory.CreateDirectory(Paths.WeekExports);
        }

        public string GetTextbookPath(string? seriesSlug, int grade, string? subject, string filename)
        {
            var safeSeries = TeacherUtils.SlugifyVietnamese(string.IsNullOrWhiteSpace(seriesSlug) ? "common" : seriesSlug);
            var safeGrade = $"grade-{(grade > 0 ? grade : 1)}";
            var safeSubject = TeacherUtils.SlugifyVietnamese(string.IsNullOrWhiteSpace(subject) ? "general" : subject);
            var safeFile = TeacherUtils.SanitizeUploadFilename(filename, new[] { ".pdf" });
            var dir = Path.Combine(Paths.Textbooks, safeSeries, safeGrade, safeSubject);
            Directory.CreateDirectory(dir);
            var target = Path.GetFullPath(Path.Combine(dir, safeFile));
            if (!TeacherUtils.IsPathInside(Paths.Textbooks, target))
            {
                throw new InvalidOperationException("Phát hiện đường dẫn không an toàn (path traversal).");
            }
            return target;
        }

        public string GetTextbookPagesDir(string textbookId, bool ensureExists = true)
        {
            var safeId = System.Text.RegularExpressions.Regex.Replace(textbookId ?? string.Empty, "[^a-zA-Z0-9_-]", string.Empty);
            var dir = Path.Combine(Paths.Pages, "textbooks", safeId);
            if (ensureExists) Directory.CreateDirectory(dir);
            return dir;
        }

        public string GetTextbookPageImagePath(string textbookId, int pageNumber)
        {
            var dir = GetTextbookPagesDir(textbookId, true);
            return Path.Combine(dir, $"page_{pageNumber}.png");
        }

        public string GetSchedulePath(string filename)
        {
            var safeFile = TeacherUtils.SanitizeUploadFilename(filename, new[] { ".docx", ".pdf" });
            var target = Path.GetFullPath(Path.Combine(Paths.Schedules, safeFile));
            if (!TeacherUtils.IsPathInside(Paths.Schedules, target))
            {
                throw new InvalidOperationException("Phát hiện đường dẫn không an toàn (path traversal).");
            }
            return target;
        }

        public string SaveScheduleFile(string filename, byte[] bytes)
        {
            var target = GetSchedulePath(filename);
            File.WriteAllBytes(target, bytes);
            return target;
        }

        public string GetSubjectTemplatePath(string? subject, string filename)
        {
            var safeSub = TeacherUtils.SlugifyVietnamese(string.IsNullOrWhiteSpace(subject) ? "general" : subject);
            var safeFile = TeacherUtils.SanitizeUploadFilename(filename, new[] { ".docx" });
            var dir = Path.Combine(Paths.Templates, safeSub);
            Directory.CreateDirectory(dir);
            var target = Path.GetFullPath(Path.Combine(dir, safeFile));
            if (!TeacherUtils.IsPathInside(Paths.Templates, target))
            {
                throw new InvalidOperationException("Phát hiện đường dẫn không an toàn (path traversal).");
            }
            return target;
        }

        public string SaveSubjectTemplateFile(string? subject, string filename, byte[] bytes)
        {
            var target = GetSubjectTemplatePath(subject, filename);
            File.WriteAllBytes(target, bytes);
            return target;
        }

        public string GetGeneratedLessonPlanPath(string filename)
        {
            var safeFile = TeacherUtils.SanitizeUploadFilename(filename, new[] { ".docx", ".json" });
            return Path.Combine(Paths.LessonPlans, safeFile);
        }

        public string GetWeekExportPath(string filename)
        {
            var safeFile = TeacherUtils.SanitizeUploadFilename(filename, new[] { ".zip" });
            return Path.Combine(Paths.WeekExports, safeFile);
        }

        public static string ComputeSha256Hex(byte[] bytes)
        {
            using var sha = SHA256.Create();
            var hash = sha.ComputeHash(bytes ?? Array.Empty<byte>());
            return BitConverter.ToString(hash).Replace("-", string.Empty).ToLowerInvariant();
        }
    }
}
