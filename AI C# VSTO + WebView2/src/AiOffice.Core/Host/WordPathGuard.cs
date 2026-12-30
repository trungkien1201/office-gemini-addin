using System;
using System.Collections.Generic;
using System.IO;

namespace AiOffice.Core.Host
{
    /// <summary>
    /// Validates Word save/export/media file paths so AI tools only write or read
    /// within temp, active document folder, Documents/Desktop, or explicit workspace roots.
    /// </summary>
    public static class WordPathGuard
    {
        public static (bool IsValid, string FullPath, string? Error) ValidateSafeOutputPath(
            string? rawPath,
            string? activeDocumentDirectory,
            string? workspaceDirectory,
            params string[] allowedExtensions)
        {
            return ValidatePathCore(rawPath, activeDocumentDirectory, workspaceDirectory, mustExist: false, allowedExtensions);
        }

        public static (bool IsValid, string FullPath, string? Error) ValidateSafeInputPath(
            string? rawPath,
            string? activeDocumentDirectory,
            string? workspaceDirectory,
            params string[] allowedExtensions)
        {
            return ValidatePathCore(rawPath, activeDocumentDirectory, workspaceDirectory, mustExist: true, allowedExtensions);
        }

        public static (bool IsValid, string FullPath, string? Error) ValidateSafeOutputDirectory(
            string? rawDir,
            string? activeDocumentDirectory,
            string? workspaceDirectory)
        {
            var resolved = ResolveAndCheckRoots(
                rawDir,
                activeDocumentDirectory,
                workspaceDirectory,
                "Cần chỉ định rõ đường dẫn thư mục đích (outputDirectory), ví dụ trong thư mục tạm hoặc Documents.",
                "Đường dẫn thư mục tương đối không hợp lệ khi tài liệu chưa được lưu. Hãy truyền đường dẫn đầy đủ trong thư mục tạm hoặc Documents.",
                normalizeForDirectoryCompare: true);

            return resolved;
        }

        private static (bool IsValid, string FullPath, string? Error) ValidatePathCore(
            string? rawPath,
            string? activeDocumentDirectory,
            string? workspaceDirectory,
            bool mustExist,
            params string[] allowedExtensions)
        {
            var missingMsg = mustExist
                ? "Cần chỉ định rõ đường dẫn file nguồn hợp lệ."
                : "Cần chỉ định rõ đường dẫn file đích (outputPath), ví dụ trong thư mục tạm hoặc cùng thư mục với tài liệu đang mở.";
            var relMsg = "Đường dẫn tương đối không hợp lệ khi tài liệu chưa được lưu. Hãy truyền đường dẫn đầy đủ trong thư mục tạm hoặc Documents.";

            var resolved = ResolveAndCheckRoots(
                rawPath,
                activeDocumentDirectory,
                workspaceDirectory,
                missingMsg,
                relMsg,
                normalizeForDirectoryCompare: false,
                allowedExtensions);

            if (!resolved.IsValid)
            {
                return resolved;
            }

            if (mustExist && !File.Exists(resolved.FullPath))
            {
                return (false, string.Empty, $"Không tìm thấy file nguồn tại: {resolved.FullPath}");
            }

            return resolved;
        }

        private static (bool IsValid, string FullPath, string? Error) ResolveAndCheckRoots(
            string? rawPath,
            string? activeDocumentDirectory,
            string? workspaceDirectory,
            string missingMessage,
            string relativeBaseMissingMessage,
            bool normalizeForDirectoryCompare,
            params string[] allowedExtensions)
        {
            if (string.IsNullOrWhiteSpace(rawPath))
            {
                return (false, string.Empty, missingMessage);
            }

            var trimmed = rawPath!.Trim();
            if (trimmed.StartsWith("\\\\", StringComparison.Ordinal))
            {
                return (false, string.Empty, "Không cho phép truy cập đường dẫn mạng UNC.");
            }

            string fullPath;
            try
            {
                if (!Path.IsPathRooted(trimmed))
                {
                    var baseDir = !string.IsNullOrWhiteSpace(activeDocumentDirectory)
                        ? activeDocumentDirectory
                        : (!string.IsNullOrWhiteSpace(workspaceDirectory) ? workspaceDirectory : null);
                    if (string.IsNullOrWhiteSpace(baseDir))
                    {
                        return (false, string.Empty, relativeBaseMissingMessage);
                    }
                    fullPath = Path.GetFullPath(Path.Combine(baseDir!, trimmed));
                }
                else
                {
                    fullPath = Path.GetFullPath(trimmed);
                }
            }
            catch (Exception ex)
            {
                return (false, string.Empty, $"Đường dẫn không hợp lệ: {ex.Message}");
            }

            if (fullPath.StartsWith("\\\\", StringComparison.Ordinal))
            {
                return (false, string.Empty, "Không cho phép truy cập đường dẫn mạng UNC.");
            }

            if (allowedExtensions != null && allowedExtensions.Length > 0)
            {
                var ext = Path.GetExtension(fullPath);
                var matched = false;
                foreach (var allowed in allowedExtensions)
                {
                    if (string.Equals(ext, allowed, StringComparison.OrdinalIgnoreCase))
                    {
                        matched = true;
                        break;
                    }
                }
                if (!matched)
                {
                    return (false, string.Empty, $"Phần mở rộng file '{ext}' không hợp lệ. Chỉ chấp nhận: {string.Join(", ", allowedExtensions)}.");
                }
            }

            var comparePath = normalizeForDirectoryCompare
                ? fullPath.TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar) + Path.DirectorySeparatorChar
                : fullPath;

            if (IsUnderRestrictedSystemFolder(comparePath))
            {
                return (false, string.Empty, $"Từ chối truy cập vào thư mục hệ thống: {fullPath}");
            }

            var allowedRoots = CollectAllowedRoots(activeDocumentDirectory, workspaceDirectory);
            if (!IsUnderAnyRoot(comparePath, allowedRoots))
            {
                return (false, string.Empty, $"Đường dẫn '{fullPath}' nằm ngoài phạm vi cho phép (thư mục tạm, thư mục tài liệu hiện tại, Documents/Desktop hoặc workspace).");
            }

            return (true, fullPath, null);
        }

        private static List<string> CollectAllowedRoots(string? activeDocumentDirectory, string? workspaceDirectory)
        {
            var roots = new List<string>();
            void AddRoot(string? dir)
            {
                if (string.IsNullOrWhiteSpace(dir)) return;
                try
                {
                    var normalized = Path.GetFullPath(dir!).TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar) + Path.DirectorySeparatorChar;
                    roots.Add(normalized);
                }
                catch
                {
                    // Ignore malformed candidate
                }
            }

            AddRoot(Path.GetTempPath());
            AddRoot(activeDocumentDirectory);
            AddRoot(workspaceDirectory);
            AddRoot(Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments));
            AddRoot(Environment.GetFolderPath(Environment.SpecialFolder.DesktopDirectory));
            return roots;
        }

        private static bool IsUnderRestrictedSystemFolder(string fullPath)
        {
            foreach (var folder in new[]
            {
                Environment.SpecialFolder.Windows,
                Environment.SpecialFolder.System,
                Environment.SpecialFolder.SystemX86,
                Environment.SpecialFolder.ProgramFiles,
                Environment.SpecialFolder.ProgramFilesX86,
                Environment.SpecialFolder.CommonApplicationData
            })
            {
                var p = Environment.GetFolderPath(folder);
                if (!string.IsNullOrWhiteSpace(p))
                {
                    var root = Path.GetFullPath(p).TrimEnd(Path.DirectorySeparatorChar) + Path.DirectorySeparatorChar;
                    if (fullPath.StartsWith(root, StringComparison.OrdinalIgnoreCase))
                    {
                        return true;
                    }
                }
            }
            return false;
        }

        private static bool IsUnderAnyRoot(string fullPath, List<string> roots)
        {
            foreach (var root in roots)
            {
                if (fullPath.StartsWith(root, StringComparison.OrdinalIgnoreCase))
                {
                    return true;
                }
            }
            return false;
        }
    }
}
