using System;
using System.Collections.Generic;
using System.IO;

namespace AiOffice.Core.Bridge
{
    /// <summary>
    /// Resolves the local AiOffice.UI folder containing taskpane.html safely even when VSTO
    /// shadow-copies assemblies into %LOCALAPPDATA%\assembly\dl3\...
    /// </summary>
    public static class UiAssetLocator
    {
        public static string ResolveUiFolderPath(string? preferredPath, IEnumerable<string?> candidateBaseDirs)
        {
            if (!string.IsNullOrWhiteSpace(preferredPath))
            {
                var fullPreferred = Path.GetFullPath(preferredPath!.Trim());
                if (HasTaskPaneHtml(fullPreferred))
                {
                    return fullPreferred;
                }
            }

            var checkedDirs = new List<string>();
            var visited = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            if (candidateBaseDirs != null)
            {
                foreach (var rawBase in candidateBaseDirs)
                {
                    if (string.IsNullOrWhiteSpace(rawBase)) continue;

                    string baseDir;
                    try
                    {
                        baseDir = Path.GetFullPath(rawBase!.Trim());
                    }
                    catch
                    {
                        continue;
                    }

                    // 1. Direct "<baseDir>\AiOffice.UI\taskpane.html" or VSTO "<baseDir>\taskpane.html"
                    var directUi = Path.Combine(baseDir, "AiOffice.UI");
                    if (visited.Add(directUi))
                    {
                        checkedDirs.Add(directUi);
                        if (IsVstoUiFolder(directUi)) return directUi;
                    }

                    if (visited.Add(baseDir))
                    {
                        checkedDirs.Add(baseDir);
                        if (IsVstoUiFolder(baseDir)) return baseDir;
                    }

                    // 2. Walk up up to 6 parent directories looking for AiOffice.UI or src\AiOffice.UI
                    var cursor = Directory.GetParent(baseDir);
                    for (var depth = 0; depth < 6 && cursor != null; depth++)
                    {
                        var parentUi = Path.Combine(cursor.FullName, "AiOffice.UI");
                        if (visited.Add(parentUi))
                        {
                            checkedDirs.Add(parentUi);
                            if (IsVstoUiFolder(parentUi)) return parentUi;
                        }

                        var srcUi = Path.Combine(cursor.FullName, "src", "AiOffice.UI");
                        if (visited.Add(srcUi))
                        {
                            checkedDirs.Add(srcUi);
                            if (IsVstoUiFolder(srcUi)) return srcUi;
                        }

                        cursor = cursor.Parent;
                    }
                }
            }

            throw new DirectoryNotFoundException(
                "Không tìm thấy thư mục AiOffice.UI chứa taskpane.html. Các thư mục đã kiểm tra:\n" +
                string.Join("\n", checkedDirs));
        }

        /// <summary>
        /// Safely converts Assembly.CodeBase (or file URI) to a directory path without letting
        /// System.Uri split at literal '#' characters (e.g. "AI C# VSTO + WebView2").
        /// </summary>
        public static string? TryGetDirectoryFromCodeBase(string? codeBase)
        {
            if (string.IsNullOrWhiteSpace(codeBase)) return null;
            var raw = codeBase!.Trim();
            string localFilePath;

            if (raw.StartsWith("file:///", StringComparison.OrdinalIgnoreCase))
            {
                var rest = raw.Substring("file:///".Length);
                if (rest.IndexOf('%') >= 0)
                {
                    rest = Uri.UnescapeDataString(rest);
                }

                // Windows drive path (e.g. D:/...) vs POSIX path (/...)
                var isWindowsDrive = rest.Length >= 2 && rest[1] == ':';
                localFilePath = isWindowsDrive || Path.DirectorySeparatorChar == '\\'
                    ? rest.Replace('/', Path.DirectorySeparatorChar)
                    : "/" + rest.TrimStart('/');
            }
            else if (raw.StartsWith("file://", StringComparison.OrdinalIgnoreCase))
            {
                var rest = raw.Substring("file://".Length);
                if (rest.IndexOf('%') >= 0)
                {
                    rest = Uri.UnescapeDataString(rest);
                }
                localFilePath = @"\\" + rest.Replace('/', Path.DirectorySeparatorChar);
            }
            else if (Uri.TryCreate(raw, UriKind.Absolute, out var uri) && uri.IsFile)
            {
                localFilePath = uri.LocalPath;
            }
            else
            {
                localFilePath = raw;
            }

            try
            {
                return Path.GetDirectoryName(Path.GetFullPath(localFilePath));
            }
            catch
            {
                return Path.GetDirectoryName(localFilePath);
            }
        }

        public static bool IsVstoUiFolder(string? folderPath)
        {
            if (!HasTaskPaneHtml(folderPath)) return false;

            var normalized = folderPath!.TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);
            var dirName = Path.GetFileName(normalized);
            if (string.Equals(dirName, "AiOffice.UI", StringComparison.OrdinalIgnoreCase))
            {
                return true;
            }

            return File.Exists(Path.Combine(normalized, "vstoBridge.js"));
        }

        public static bool HasTaskPaneHtml(string? folderPath)
        {
            if (string.IsNullOrWhiteSpace(folderPath) || !Directory.Exists(folderPath))
            {
                return false;
            }
            return File.Exists(Path.Combine(folderPath!, "taskpane.html"));
        }
    }
}
